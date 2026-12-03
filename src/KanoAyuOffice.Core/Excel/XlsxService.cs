using System.Globalization;
using System.IO;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using KanoAyuOffice.Core.Common;
using KanoAyuOffice.Core.Models;
using KanoAyuOffice.Core.VBA;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using D = DocumentFormat.OpenXml.Drawing;
using XDR = DocumentFormat.OpenXml.Drawing.Spreadsheet;

namespace KanoAyuOffice.Core.Excel;

public sealed class XlsxService
{
    private sealed class SharedFormulaInfo
    {
        public int BaseRow { get; init; }
        public int BaseCol { get; init; }
        public string BaseFormula { get; init; } = string.Empty;
    }

    public SpreadsheetWorkbookModel LoadWorkbook(string filePath)
    {
        var model = new SpreadsheetWorkbookModel();
        model.Worksheets.Clear();

        if (!File.Exists(filePath))
        {
            return model;
        }

        using var doc = SpreadsheetDocument.Open(filePath, false);
        var wbPart = doc.WorkbookPart;
        if (wbPart?.Workbook == null)
        {
            return model;
        }

        var palette = OfficeThemePalette.FromThemePart(wbPart.ThemePart);
        var sstItems = ExtractSharedStrings(wbPart.SharedStringTablePart?.SharedStringTable);
        var stylesheet = wbPart.WorkbookStylesPart?.Stylesheet;

        var printAreasByIdx = new Dictionary<int, string>();
        var printAreasByName = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var definedNames = wbPart.Workbook.DefinedNames;
        if (definedNames != null)
        {
            foreach (var dn in definedNames.Elements<DefinedName>())
            {
                string? n = dn.Name?.Value;
                if (string.IsNullOrEmpty(n)) continue;

                string rawText = (dn.Text ?? string.Empty).Trim();
                if (n.Equals("_xlnm.Print_Area", StringComparison.OrdinalIgnoreCase))
                {
                    string firstArea = SplitFirstPrintArea(rawText);
                    int bangIdx = firstArea.LastIndexOf('!');
                    string rangeOnly = bangIdx >= 0 ? firstArea[(bangIdx + 1)..] : firstArea;
                    if (dn.LocalSheetId != null)
                    {
                        printAreasByIdx[(int)dn.LocalSheetId.Value] = rangeOnly;
                    }
                    else if (bangIdx > 0)
                    {
                        string targetSheet = firstArea[..bangIdx].Trim().Trim('\'').Replace("''", "'");
                        printAreasByName[targetSheet] = rangeOnly;
                    }

                    continue;
                }

                if (!n.StartsWith("_xlnm.", StringComparison.OrdinalIgnoreCase))
                {
                    model.DefinedNames[n] = rawText;
                }
            }
        }

        int sheetIdx = 0;
        var sheets = wbPart.Workbook.Descendants<Sheet>();
        foreach (var sheet in sheets)
        {
            if (sheet.Id?.Value == null) continue;
            string sheetName = sheet.Name?.Value ?? "Sheet";
            if (wbPart.GetPartById(sheet.Id.Value) is WorksheetPart wsPart)
            {
                var wsModel = ParseWorksheet(wsPart, sheetName, sstItems, stylesheet, palette);
                if (printAreasByIdx.TryGetValue(sheetIdx, out string? pa))
                {
                    wsModel.PrintArea = pa;
                }
                else if (printAreasByName.TryGetValue(sheetName, out string? paByName))
                {
                    wsModel.PrintArea = paByName;
                }

                model.Worksheets.Add(wsModel);
                sheetIdx++;
            }
        }

        if (wbPart.VbaProjectPart != null)
        {
            using var vbaStream = wbPart.VbaProjectPart.GetStream();
            using var ms = new MemoryStream();
            vbaStream.CopyTo(ms);
            model.RawVbaProjectBytes = ms.ToArray();
            model.VbaModules = VbaProjectBinaryCodec.ExtractModules(model.RawVbaProjectBytes);
        }

        if (model.Worksheets.Count == 0)
        {
            model.Worksheets.Add(new SpreadsheetWorksheetModel { Name = "Sheet1" });
        }

        return model;
    }

    public void SaveWorkbook(SpreadsheetWorkbookModel model, string filePath)
    {
        if (string.IsNullOrWhiteSpace(filePath))
        {
            return;
        }

        var docType = filePath.EndsWith(".xltx", StringComparison.OrdinalIgnoreCase)
            ? SpreadsheetDocumentType.Template
            : (filePath.EndsWith(".xlsm", StringComparison.OrdinalIgnoreCase)
                ? SpreadsheetDocumentType.MacroEnabledWorkbook
                : SpreadsheetDocumentType.Workbook);

        using var doc = SpreadsheetDocument.Create(filePath, docType);
        var wbPart = doc.AddWorkbookPart();
        wbPart.Workbook = new Workbook();

        var styleReg = new StyleRegistry();
        var sstList = new List<string>();
        var sstMap = new Dictionary<string, int>(StringComparer.Ordinal);

        var sheets = wbPart.Workbook.AppendChild(new Sheets());
        uint sheetId = 1;

        foreach (var wsModel in model.Worksheets)
        {
            var wsPart = wbPart.AddNewPart<WorksheetPart>();
            var worksheet = new Worksheet();

            if (!string.IsNullOrEmpty(wsModel.TabColorHex))
            {
                worksheet.AppendChild(new SheetProperties(new TabColor { Rgb = "FF" + wsModel.TabColorHex.Replace("#", "") }));
            }

            bool needSheetView = wsModel.FreezeRow > 0 || wsModel.FreezeColumn > 0 || !wsModel.ShowGridLines ||
                wsModel.SheetViewMode != "normal" || wsModel.ZoomScalePercent != 100;
            if (needSheetView)
            {
                var sv = new SheetView { WorkbookViewId = 0U, ShowGridLines = wsModel.ShowGridLines };
                if (wsModel.SheetViewMode.Equals("pageBreakPreview", StringComparison.OrdinalIgnoreCase))
                {
                    sv.View = SheetViewValues.PageBreakPreview;
                }
                else if (wsModel.SheetViewMode.Equals("pageLayout", StringComparison.OrdinalIgnoreCase))
                {
                    sv.View = SheetViewValues.PageLayout;
                }

                if (wsModel.ZoomScalePercent > 0 && wsModel.ZoomScalePercent != 100)
                {
                    sv.ZoomScale = (uint)wsModel.ZoomScalePercent;
                }

                if (wsModel.FreezeRow > 0 || wsModel.FreezeColumn > 0)
                {
                    sv.AppendChild(new Pane
                    {
                        HorizontalSplit = wsModel.FreezeColumn,
                        VerticalSplit = wsModel.FreezeRow,
                        TopLeftCell = FormulaEvaluator.ToCellReference(wsModel.FreezeRow + 1, wsModel.FreezeColumn + 1),
                        ActivePane = PaneValues.BottomRight,
                        State = PaneStateValues.Frozen
                    });
                }

                worksheet.AppendChild(new SheetViews(sv));
            }

            worksheet.AppendChild(new SheetFormatProperties
            {
                DefaultRowHeight = wsModel.DefaultRowHeightPt > 0 ? wsModel.DefaultRowHeightPt : 15.0,
                DefaultColumnWidth = wsModel.DefaultColumnWidth > 0 ? wsModel.DefaultColumnWidth : 8.43
            });

            var colIndices = wsModel.ColumnWidths.Keys.Concat(wsModel.HiddenColumns).Distinct().OrderBy(k => k).ToList();
            if (colIndices.Count > 0)
            {
                var cols = new Columns();
                foreach (int colIdx in colIndices)
                {
                    var col = new Column { Min = (uint)colIdx, Max = (uint)colIdx };
                    if (wsModel.ColumnWidths.TryGetValue(colIdx, out double wVal) && wVal > 0)
                    {
                        col.Width = wVal;
                        col.CustomWidth = true;
                    }
                    else
                    {
                        col.Width = 8.43;
                    }

                    if (wsModel.HiddenColumns.Contains(colIdx))
                    {
                        col.Hidden = true;
                    }

                    cols.AppendChild(col);
                }

                worksheet.AppendChild(cols);
            }

            var sheetData = new SheetData();
            WriteSheetData(wsModel, sheetData, styleReg, sstList, sstMap);
            worksheet.AppendChild(sheetData);

            if (!string.IsNullOrWhiteSpace(wsModel.AutoFilterRange))
            {
                worksheet.AppendChild(new AutoFilter { Reference = wsModel.AutoFilterRange });
            }

            if (wsModel.MergedRanges.Count > 0)
            {
                var mergeCells = new MergeCells();
                foreach (string merge in wsModel.MergedRanges)
                {
                    mergeCells.AppendChild(new MergeCell { Reference = merge });
                }

                worksheet.AppendChild(mergeCells);
            }

            if (wsModel.ConditionalFormattingRules.Count > 0)
            {
                WriteConditionalFormatting(worksheet, wsModel, styleReg);
            }

            if (wsModel.DataValidations.Count > 0)
            {
                WriteDataValidations(worksheet, wsModel);
            }

            WriteHyperlinks(wsPart, worksheet, wsModel);
            WriteComments(wsPart, wsModel);

            if (wsModel.PageScalePercent != 100 || wsModel.IsLandscape)
            {
                worksheet.AppendChild(new PageSetup
                {
                    Scale = (uint)Math.Clamp(wsModel.PageScalePercent, 10, 400),
                    Orientation = wsModel.IsLandscape ? OrientationValues.Landscape : OrientationValues.Portrait
                });
            }

            if (wsModel.ManualRowBreaks.Count > 0)
            {
                var rbs = new RowBreaks { Count = (uint)wsModel.ManualRowBreaks.Count, ManualBreakCount = (uint)wsModel.ManualRowBreaks.Count };
                foreach (int r in wsModel.ManualRowBreaks)
                {
                    rbs.AppendChild(new Break { Id = (uint)r, Max = 16383U, ManualPageBreak = true });
                }

                worksheet.AppendChild(rbs);
            }

            if (wsModel.ManualColBreaks.Count > 0)
            {
                var cbs = new ColumnBreaks { Count = (uint)wsModel.ManualColBreaks.Count, ManualBreakCount = (uint)wsModel.ManualColBreaks.Count };
                foreach (int c in wsModel.ManualColBreaks)
                {
                    cbs.AppendChild(new Break { Id = (uint)c, Max = 1048575U, ManualPageBreak = true });
                }

                worksheet.AppendChild(cbs);
            }

            wsPart.Worksheet = worksheet;

            if (wsModel.Charts.Count > 0 || wsModel.Shapes.Count > 0)
            {
                AttachDrawingsToSheet(wsPart, wsModel);
            }

            sheets.AppendChild(new Sheet
            {
                Id = wbPart.GetIdOfPart(wsPart),
                SheetId = sheetId++,
                Name = wsModel.Name
            });
        }

        if (model.DefinedNames.Count > 0 || model.Worksheets.Any(w => !string.IsNullOrWhiteSpace(w.PrintArea)))
        {
            var dns = new DefinedNames();
            foreach (var kv in model.DefinedNames)
            {
                dns.AppendChild(new DefinedName(kv.Value) { Name = kv.Key });
            }

            for (int i = 0; i < model.Worksheets.Count; i++)
            {
                SpreadsheetWorksheetModel w = model.Worksheets[i];
                if (string.IsNullOrWhiteSpace(w.PrintArea)) continue;
                string escapedName = $"'{w.Name.Replace("'", "''")}'";
                dns.AppendChild(new DefinedName($"{escapedName}!{w.PrintArea}")
                {
                    Name = "_xlnm.Print_Area",
                    LocalSheetId = (uint)i
                });
            }

            wbPart.Workbook.AppendChild(dns);
        }

        var stylesPart = wbPart.AddNewPart<WorkbookStylesPart>();
        stylesPart.Stylesheet = styleReg.BuildStylesheet();
        stylesPart.Stylesheet.Save();

        var sstPart = wbPart.AddNewPart<SharedStringTablePart>();
        sstPart.SharedStringTable = BuildSharedStringTable(sstList);
        sstPart.SharedStringTable.Save();

        if (docType == SpreadsheetDocumentType.MacroEnabledWorkbook)
        {
            byte[]? vbaBytes = model.RawVbaProjectBytes != null && model.RawVbaProjectBytes.Length > 0
                ? model.RawVbaProjectBytes
                : (model.VbaModules.Count > 0 ? VbaProjectBinaryCodec.BuildProjectBinary(model.VbaModules) : null);
            if (vbaBytes != null && vbaBytes.Length > 0)
            {
                var vbaPart = wbPart.AddNewPart<VbaProjectPart>();
                using var ms = new MemoryStream(vbaBytes);
                vbaPart.FeedData(ms);
            }
        }

        wbPart.Workbook.Save();
    }

    private static List<string> ExtractSharedStrings(SharedStringTable? sst)
    {
        var list = new List<string>();
        if (sst == null) return list;

        foreach (var item in sst.Elements<SharedStringItem>())
        {
            // PhoneticRun (<rPh>) を除外して <t> のみを正しく連結する
            if (item.Text != null)
            {
                list.Add(item.Text.Text ?? string.Empty);
                continue;
            }

            var textParts = item.Elements<Run>().SelectMany(r => r.Elements<Text>()).Select(t => t.Text);
            list.Add(string.Concat(textParts));
        }

        return list;
    }

    private SpreadsheetWorksheetModel ParseWorksheet(
        WorksheetPart wsPart,
        string sheetName,
        List<string> sstItems,
        Stylesheet? stylesheet,
        OfficeThemePalette palette)
    {
        var model = new SpreadsheetWorksheetModel { Name = sheetName };
        if (wsPart.Worksheet == null) return model;

        var sheetPr = wsPart.Worksheet.GetFirstChild<SheetProperties>();
        if (sheetPr?.TabColor != null)
        {
            model.TabColorHex = ResolveSpreadsheetColor(sheetPr.TabColor, palette);
        }

        var sheetFmtPr = wsPart.Worksheet.GetFirstChild<SheetFormatProperties>();
        if (sheetFmtPr != null)
        {
            if (sheetFmtPr.DefaultColumnWidth?.Value > 0) model.DefaultColumnWidth = sheetFmtPr.DefaultColumnWidth.Value;
            if (sheetFmtPr.DefaultRowHeight?.Value > 0) model.DefaultRowHeightPt = sheetFmtPr.DefaultRowHeight.Value;
        }

        var pageSetup = wsPart.Worksheet.GetFirstChild<PageSetup>();
        if (pageSetup != null)
        {
            if (pageSetup.Scale?.Value > 0) model.PageScalePercent = (int)pageSetup.Scale.Value;
            if (pageSetup.Orientation?.Value == OrientationValues.Landscape) model.IsLandscape = true;
        }

        var rowBreaks = wsPart.Worksheet.GetFirstChild<RowBreaks>();
        if (rowBreaks != null)
        {
            foreach (var brk in rowBreaks.Elements<Break>())
            {
                if (brk.Id?.Value > 0) model.ManualRowBreaks.Add((int)brk.Id.Value);
            }
        }

        var colBreaks = wsPart.Worksheet.GetFirstChild<ColumnBreaks>();
        if (colBreaks != null)
        {
            foreach (var brk in colBreaks.Elements<Break>())
            {
                if (brk.Id?.Value > 0) model.ManualColBreaks.Add((int)brk.Id.Value);
            }
        }

        var cols = wsPart.Worksheet.GetFirstChild<Columns>();
        if (cols != null)
        {
            foreach (var col in cols.Elements<Column>())
            {
                if (col.Min == null || col.Max == null) continue;

                bool isHidden = col.Hidden?.Value == true;
                for (uint i = col.Min.Value; i <= col.Max.Value; i++)
                {
                    if (col.Width != null)
                    {
                        model.ColumnWidths[(int)i] = col.Width.Value;
                    }

                    if (isHidden)
                    {
                        model.HiddenColumns.Add((int)i);
                    }
                }
            }
        }

        var sheetView = wsPart.Worksheet.GetFirstChild<SheetViews>()?.GetFirstChild<SheetView>();
        if (sheetView != null)
        {
            if (sheetView.ShowGridLines != null) model.ShowGridLines = sheetView.ShowGridLines.Value;
            if (sheetView.View?.Value != null)
            {
                if (sheetView.View.Value == SheetViewValues.PageBreakPreview) model.SheetViewMode = "pageBreakPreview";
                else if (sheetView.View.Value == SheetViewValues.PageLayout) model.SheetViewMode = "pageLayout";
                else model.SheetViewMode = "normal";
            }

            if (sheetView.ZoomScale != null && sheetView.ZoomScale.Value > 0)
            {
                model.ZoomScalePercent = (int)sheetView.ZoomScale.Value;
            }

            var pane = sheetView.GetFirstChild<Pane>();
            if (pane != null)
            {
                if (pane.HorizontalSplit != null) model.FreezeColumn = (int)pane.HorizontalSplit.Value;
                if (pane.VerticalSplit != null) model.FreezeRow = (int)pane.VerticalSplit.Value;
            }
        }

        var sharedFormulas = new Dictionary<uint, SharedFormulaInfo>();
        var sheetData = wsPart.Worksheet.GetFirstChild<SheetData>();
        if (sheetData != null)
        {
            foreach (var row in sheetData.Elements<Row>())
            {
                if (row.RowIndex != null)
                {
                    int rIdx = (int)row.RowIndex.Value;
                    if (row.Hidden?.Value == true)
                    {
                        model.HiddenRows.Add(rIdx);
                    }

                    if (row.Height != null && row.Height.Value > 0)
                    {
                        model.RowHeights[rIdx] = row.Height.Value;
                    }
                }

                foreach (var cell in row.Elements<Cell>())
                {
                    string? cellRef = cell.CellReference?.Value;
                    if (string.IsNullOrEmpty(cellRef)) continue;

                    var (r, c) = FormulaEvaluator.ParseCellReference(cellRef);
                    var cellModel = model.GetCell(r, c);

                    if (cell.CellFormula != null)
                    {
                        cellModel.Formula = ResolveCellFormula(cell.CellFormula, r, c, sharedFormulas);
                    }

                    cellModel.Value = ResolveCellValue(cell, sstItems);

                    if (cell.StyleIndex != null && stylesheet != null)
                    {
                        ApplyCellStyles(cellModel, cell.StyleIndex.Value, stylesheet, palette);
                    }
                }
            }
        }

        var autoFilter = wsPart.Worksheet.GetFirstChild<AutoFilter>();
        if (autoFilter?.Reference?.Value != null)
        {
            model.AutoFilterRange = autoFilter.Reference.Value;
        }

        var mergeCells = wsPart.Worksheet.GetFirstChild<MergeCells>();
        if (mergeCells != null)
        {
            foreach (var mergeCell in mergeCells.Elements<MergeCell>())
            {
                string? mRef = mergeCell.Reference?.Value;
                if (string.IsNullOrEmpty(mRef)) continue;
                model.MergedRanges.Add(mRef);
                ParseMergedRange(model, mRef);
            }
        }

        ParseDataValidations(wsPart.Worksheet, model);
        ParseConditionalFormatting(wsPart.Worksheet, model);
        ParseHyperlinks(wsPart, model);
        ParseComments(wsPart, model);
        ParseDrawings(wsPart, model, palette);

        return model;
    }

    private static string SplitFirstPrintArea(string rawText)
    {
        bool inQuotes = false;
        for (int i = 0; i < rawText.Length; i++)
        {
            if (rawText[i] == '\'') inQuotes = !inQuotes;
            else if (rawText[i] == ',' && !inQuotes) return rawText[..i].Trim();
        }

        return rawText;
    }

    private static void ParseDrawings(WorksheetPart wsPart, SpreadsheetWorksheetModel model, OfficeThemePalette palette)
    {
        DrawingsPart? dPart = wsPart.DrawingsPart;
        XDR.WorksheetDrawing? wsDrawing = dPart?.WorksheetDrawing;
        if (dPart == null || wsDrawing == null) return;

        foreach (OpenXmlElement anchor in wsDrawing.Elements())
        {
            XDR.FromMarker? from = null;
            XDR.ToMarker? to = null;

            if (anchor is XDR.TwoCellAnchor twoCell)
            {
                from = twoCell.FromMarker;
                to = twoCell.ToMarker;
            }
            else if (anchor is XDR.OneCellAnchor oneCell)
            {
                from = oneCell.FromMarker;
            }

            if (from == null) continue;

            int fromCol = int.TryParse(from.ColumnId?.Text, out int fc) ? fc + 1 : 1;
            int fromRow = int.TryParse(from.RowId?.Text, out int fr) ? fr + 1 : 1;
            long fromColOff = long.TryParse(from.ColumnOffset?.Text, out long fco) ? fco : 0;
            long fromRowOff = long.TryParse(from.RowOffset?.Text, out long fro) ? fro : 0;

            int toCol = to != null && int.TryParse(to.ColumnId?.Text, out int tc) ? tc + 1 : fromCol + 2;
            int toRow = to != null && int.TryParse(to.RowId?.Text, out int tr) ? tr + 1 : fromRow + 2;
            long toColOff = to != null && long.TryParse(to.ColumnOffset?.Text, out long tco) ? tco : 0;
            long toRowOff = to != null && long.TryParse(to.RowOffset?.Text, out long tro) ? tro : 0;

            var sp = anchor.GetFirstChild<XDR.Shape>();
            if (sp != null)
            {
                model.Shapes.Add(ParseShapeElement(sp, fromRow, fromCol, fromRowOff, fromColOff, toRow, toCol, toRowOff, toColOff, 0, 0, 1, 1, palette));
                continue;
            }

            var grp = anchor.GetFirstChild<XDR.GroupShape>();
            if (grp != null)
            {
                CollectGroupShapes(grp, fromRow, fromCol, fromRowOff, fromColOff, toRow, toCol, toRowOff, toColOff, 0, 0, 1, 1, model, palette);
                continue;
            }

            var pic = anchor.GetFirstChild<XDR.Picture>();
            string? relId = pic?.BlipFill?.Blip?.Embed?.Value;
            if (!string.IsNullOrEmpty(relId) && dPart.GetPartById(relId) is ImagePart imgPart)
            {
                using var stream = imgPart.GetStream();
                using var ms = new MemoryStream();
                stream.CopyTo(ms);
                model.Shapes.Add(new SpreadsheetShapeModel
                {
                    FromRow = fromRow,
                    FromCol = fromCol,
                    FromRowOffsetEmu = fromRowOff,
                    FromColOffsetEmu = fromColOff,
                    ToRow = toRow,
                    ToCol = toCol,
                    ToRowOffsetEmu = toRowOff,
                    ToColOffsetEmu = toColOff,
                    PresetGeometry = "image",
                    HasOutline = false,
                    ImageData = ms.ToArray()
                });
            }
        }
    }

    private static void CollectGroupShapes(
        XDR.GroupShape grp,
        int fromRow,
        int fromCol,
        long fromRowOff,
        long fromColOff,
        int toRow,
        int toCol,
        long toRowOff,
        long toColOff,
        double parentRelX,
        double parentRelY,
        double parentRelW,
        double parentRelH,
        SpreadsheetWorksheetModel model,
        OfficeThemePalette palette)
    {
        D.TransformGroup? xfrm = grp.GroupShapeProperties?.TransformGroup;
        long chX = xfrm?.ChildOffset?.X?.Value ?? 0;
        long chY = xfrm?.ChildOffset?.Y?.Value ?? 0;
        long chCx = xfrm?.ChildExtents?.Cx?.Value ?? 0;
        long chCy = xfrm?.ChildExtents?.Cy?.Value ?? 0;

        foreach (XDR.Shape childSp in grp.Elements<XDR.Shape>())
        {
            var (rx, ry, rw, rh) = ComputeNormalizedSubRect(childSp.ShapeProperties?.Transform2D, chX, chY, chCx, chCy, parentRelX, parentRelY, parentRelW, parentRelH);
            model.Shapes.Add(ParseShapeElement(childSp, fromRow, fromCol, fromRowOff, fromColOff, toRow, toCol, toRowOff, toColOff, rx, ry, rw, rh, palette));
        }

        foreach (XDR.GroupShape nested in grp.Elements<XDR.GroupShape>())
        {
            var (rx, ry, rw, rh) = ComputeNormalizedSubRect(nested.GroupShapeProperties?.TransformGroup?.Offset, nested.GroupShapeProperties?.TransformGroup?.Extents, chX, chY, chCx, chCy, parentRelX, parentRelY, parentRelW, parentRelH);
            CollectGroupShapes(nested, fromRow, fromCol, fromRowOff, fromColOff, toRow, toCol, toRowOff, toColOff, rx, ry, rw, rh, model, palette);
        }
    }

    private static (double Rx, double Ry, double Rw, double Rh) ComputeNormalizedSubRect(
        D.Transform2D? xfrm,
        long chX,
        long chY,
        long chCx,
        long chCy,
        double pRx,
        double pRy,
        double pRw,
        double pRh)
        => ComputeNormalizedSubRect(xfrm?.Offset, xfrm?.Extents, chX, chY, chCx, chCy, pRx, pRy, pRw, pRh);

    private static (double Rx, double Ry, double Rw, double Rh) ComputeNormalizedSubRect(
        D.Point2DType? off,
        D.PositiveSize2DType? ext,
        long chX,
        long chY,
        long chCx,
        long chCy,
        double pRx,
        double pRy,
        double pRw,
        double pRh)
    {
        if (chCx <= 0 || chCy <= 0 || off == null || ext == null || ext.Cx == null || ext.Cy == null)
        {
            return (pRx, pRy, pRw, pRh);
        }

        long x = off.X?.Value ?? chX;
        long y = off.Y?.Value ?? chY;
        double rx = pRx + pRw * ((x - chX) / (double)chCx);
        double ry = pRy + pRh * ((y - chY) / (double)chCy);
        double rw = pRw * (ext.Cx.Value / (double)chCx);
        double rh = pRh * (ext.Cy.Value / (double)chCy);
        return (rx, ry, Math.Max(0.01, rw), Math.Max(0.01, rh));
    }

    private static SpreadsheetShapeModel ParseShapeElement(
        XDR.Shape sp,
        int fromRow,
        int fromCol,
        long fromRowOff,
        long fromColOff,
        int toRow,
        int toCol,
        long toRowOff,
        long toColOff,
        double relX,
        double relY,
        double relW,
        double relH,
        OfficeThemePalette palette)
    {
        var spPr = sp.ShapeProperties;
        string preset = spPr?.GetFirstChild<D.PresetGeometry>()?.Preset?.Value.ToString() ?? "rect";
        bool hasFill = false;
        string fillHex = "FFFFFF";
        var solidFill = spPr?.GetFirstChild<D.SolidFill>();
        if (solidFill != null)
        {
            hasFill = true;
            fillHex = ResolveDrawingColor(solidFill, palette, "FFFFFF");
        }

        bool hasOutline = false;
        string outHex = "000000";
        double outW = 1.0;
        var outline = spPr?.GetFirstChild<D.Outline>();
        if (outline != null && outline.GetFirstChild<D.NoFill>() == null && outline.Width?.Value != 0)
        {
            var outFill = outline.GetFirstChild<D.SolidFill>();
            if (outFill != null || outline.Width != null)
            {
                hasOutline = true;
                if (outline.Width != null) outW = Math.Max(0.75, outline.Width.Value / 12700.0);
                outHex = ResolveDrawingColor(outFill, palette, "000000");
            }
        }

        string shapeText = sp.TextBody != null
            ? string.Join("\n", sp.TextBody.Elements<D.Paragraph>().Select(p => string.Concat(p.Descendants<D.Text>().Select(t => t.Text))))
            : string.Empty;

        D.TextCharacterPropertiesType? charPr =
            (D.TextCharacterPropertiesType?)sp.TextBody?.Descendants<D.RunProperties>().FirstOrDefault() ??
            sp.TextBody?.Descendants<D.DefaultRunProperties>().FirstOrDefault();

        double fontSizePt = charPr?.FontSize?.Value > 0 ? charPr.FontSize.Value / 100.0 : 11.0;
        bool isBold = charPr?.Bold?.Value == true;
        bool isItalic = charPr?.Italic?.Value == true;
        string textColor = ResolveDrawingColor(charPr?.GetFirstChild<D.SolidFill>(), palette, "000000");
        string fontFamily = charPr?.GetFirstChild<D.EastAsianFont>()?.Typeface?.Value
            ?? charPr?.GetFirstChild<D.LatinFont>()?.Typeface?.Value
            ?? "Yu Gothic UI";

        var algnVal = sp.TextBody?.Descendants<D.ParagraphProperties>().FirstOrDefault()?.Alignment?.Value;
        TextAlignmentKind txtAlign = algnVal == D.TextAlignmentTypeValues.Left ? TextAlignmentKind.Left
            : (algnVal == D.TextAlignmentTypeValues.Right ? TextAlignmentKind.Right : TextAlignmentKind.Center);

        return new SpreadsheetShapeModel
        {
            FromRow = fromRow,
            FromCol = fromCol,
            FromRowOffsetEmu = fromRowOff,
            FromColOffsetEmu = fromColOff,
            ToRow = toRow,
            ToCol = toCol,
            ToRowOffsetEmu = toRowOff,
            ToColOffsetEmu = toColOff,
            RelX = relX,
            RelY = relY,
            RelW = relW,
            RelH = relH,
            PresetGeometry = preset,
            HasFill = hasFill,
            FillColorHex = fillHex,
            HasOutline = hasOutline,
            OutlineColorHex = outHex,
            OutlineWidthPt = outW,
            Text = shapeText,
            FontSizePt = fontSizePt,
            IsBold = isBold,
            IsItalic = isItalic,
            TextColorHex = textColor,
            FontFamily = fontFamily,
            TextAlignment = txtAlign
        };
    }

    private static string ResolveDrawingColor(OpenXmlElement? fillContainer, OfficeThemePalette palette, string fallback)
    {
        if (fillContainer == null) return fallback;
        string? rgb = fillContainer.GetFirstChild<D.RgbColorModelHex>()?.Val?.Value;
        if (!string.IsNullOrEmpty(rgb)) return rgb;
        string? scheme = fillContainer.GetFirstChild<D.SchemeColor>()?.Val?.Value.ToString();
        return !string.IsNullOrEmpty(scheme) ? palette.ResolveSchemeName(scheme) : fallback;
    }

    private static string ResolveCellFormula(
        CellFormula cf,
        int row,
        int col,
        Dictionary<uint, SharedFormulaInfo> sharedFormulas)
    {
        if (cf.FormulaType?.Value == CellFormulaValues.Shared && cf.SharedIndex != null)
        {
            uint si = cf.SharedIndex.Value;
            if (!string.IsNullOrEmpty(cf.Text))
            {
                sharedFormulas[si] = new SharedFormulaInfo
                {
                    BaseRow = row,
                    BaseCol = col,
                    BaseFormula = cf.Text
                };
                return "=" + cf.Text;
            }

            if (sharedFormulas.TryGetValue(si, out var info))
            {
                string shifted = ShiftFormulaReferences(info.BaseFormula, row - info.BaseRow, col - info.BaseCol);
                return "=" + shifted;
            }
        }

        return string.IsNullOrEmpty(cf.Text) ? string.Empty : "=" + cf.Text;
    }

    private static string ShiftFormulaReferences(string formula, int rowDelta, int colDelta)
    {
        if (rowDelta == 0 && colDelta == 0) return formula;
        return Regex.Replace(formula, @"(\$?)([A-Z]{1,3})(\$?)([0-9]+)", m =>
        {
            bool colAbs = m.Groups[1].Value == "$";
            string colStr = m.Groups[2].Value;
            bool rowAbs = m.Groups[3].Value == "$";
            int rowNum = int.Parse(m.Groups[4].Value);

            var (_, baseCol) = FormulaEvaluator.ParseCellReference($"{colStr}1");
            int newCol = colAbs ? baseCol : Math.Max(1, baseCol + colDelta);
            int newRow = rowAbs ? rowNum : Math.Max(1, rowNum + rowDelta);

            string colPart = FormulaEvaluator.ToCellReference(1, newCol).TrimEnd('1');
            return $"{(colAbs ? "$" : "")}{colPart}{(rowAbs ? "$" : "")}{newRow}";
        });
    }

    private static void ApplyCellStyles(
        SpreadsheetCellModel cell,
        uint styleIndex,
        Stylesheet stylesheet,
        OfficeThemePalette palette)
    {
        var cellFormats = stylesheet.CellFormats;
        if (cellFormats == null || styleIndex >= cellFormats.ChildElements.Count) return;

        var cellFormat = (CellFormat)cellFormats.ChildElements[(int)styleIndex];

        if (cellFormat.NumberFormatId != null)
        {
            uint numFmtId = cellFormat.NumberFormatId.Value;
            var numFmt = stylesheet.NumberingFormats?.Elements<NumberingFormat>()
                .FirstOrDefault(f => f.NumberFormatId != null && f.NumberFormatId.Value == numFmtId);
            if (numFmt?.FormatCode?.Value != null)
            {
                cell.NumberFormat = numFmt.FormatCode.Value;
            }
            else
            {
                string builtin = CellFormatter.GetBuiltinFormat(numFmtId);
                if (!string.IsNullOrEmpty(builtin)) cell.NumberFormat = builtin;
            }
        }

        if (cellFormat.FontId != null && stylesheet.Fonts != null && cellFormat.FontId.Value < stylesheet.Fonts.ChildElements.Count)
        {
            var font = (Font)stylesheet.Fonts.ChildElements[(int)cellFormat.FontId.Value];
            if (font.FontName?.Val?.Value != null) cell.FontFamily = font.FontName.Val.Value;
            if (font.FontSize?.Val?.Value != null) cell.FontSizePt = font.FontSize.Val.Value;
            if (font.Bold != null && (font.Bold.Val?.Value ?? true)) cell.IsBold = true;
            if (font.Italic != null && (font.Italic.Val?.Value ?? true)) cell.IsItalic = true;
            if (font.Underline != null && font.Underline.Val?.Value != UnderlineValues.None) cell.IsUnderline = true;
            if (font.Strike != null && (font.Strike.Val?.Value ?? true)) cell.IsStrikeThrough = true;
            if (font.Color != null) cell.TextColorHex = ResolveSpreadsheetColor(font.Color, palette);
        }

        if (cellFormat.FillId != null && stylesheet.Fills != null && cellFormat.FillId.Value < stylesheet.Fills.ChildElements.Count)
        {
            var fill = (Fill)stylesheet.Fills.ChildElements[(int)cellFormat.FillId.Value];
            var patternFill = fill.PatternFill;
            if (patternFill?.PatternType?.Value == PatternValues.Solid && patternFill.ForegroundColor != null)
            {
                cell.BackgroundColorHex = ResolveSpreadsheetColor(patternFill.ForegroundColor, palette);
            }
        }

        if (cellFormat.BorderId != null && stylesheet.Borders != null && cellFormat.BorderId.Value < stylesheet.Borders.ChildElements.Count)
        {
            var border = (Border)stylesheet.Borders.ChildElements[(int)cellFormat.BorderId.Value];
            cell.Borders.Left = ParseBorderSide(border.LeftBorder, palette);
            cell.Borders.Right = ParseBorderSide(border.RightBorder, palette);
            cell.Borders.Top = ParseBorderSide(border.TopBorder, palette);
            cell.Borders.Bottom = ParseBorderSide(border.BottomBorder, palette);

            if (cell.Borders.HasAny)
            {
                cell.BorderStyle = cell.Borders.Bottom.Style != CellBorderStyleKind.None
                    ? cell.Borders.Bottom.Style.ToString()
                    : "Thin";
            }
        }

        if (cellFormat.Alignment != null)
        {
            if (cellFormat.Alignment.Horizontal?.Value != null)
            {
                var h = cellFormat.Alignment.Horizontal.Value;
                if (h == HorizontalAlignmentValues.Center || h == HorizontalAlignmentValues.CenterContinuous)
                    cell.Alignment = TextAlignmentKind.Center;
                else if (h == HorizontalAlignmentValues.Right)
                    cell.Alignment = TextAlignmentKind.Right;
                else if (h == HorizontalAlignmentValues.Justify)
                    cell.Alignment = TextAlignmentKind.Justify;
                else
                    cell.Alignment = TextAlignmentKind.Left;
            }

            if (cellFormat.Alignment.Vertical?.Value != null)
            {
                var v = cellFormat.Alignment.Vertical.Value;
                cell.VerticalAlignment = v == VerticalAlignmentValues.Top
                    ? VerticalAlignmentKind.Top
                    : (v == VerticalAlignmentValues.Bottom ? VerticalAlignmentKind.Bottom : VerticalAlignmentKind.Middle);
            }

            if (cellFormat.Alignment.WrapText?.Value == true) cell.WrapText = true;
        }
    }

    private static CellBorderSideModel ParseBorderSide(BorderPropertiesType? side, OfficeThemePalette palette)
    {
        var model = new CellBorderSideModel();
        if (side?.Style?.Value == null || side.Style.Value == BorderStyleValues.None)
        {
            return model;
        }

        var st = side.Style.Value;
        model.Style = st == BorderStyleValues.Medium ? CellBorderStyleKind.Medium
            : (st == BorderStyleValues.Thick ? CellBorderStyleKind.Thick
            : (st == BorderStyleValues.Double ? CellBorderStyleKind.Double
            : (st == BorderStyleValues.Dashed ? CellBorderStyleKind.Dashed
            : (st == BorderStyleValues.Dotted ? CellBorderStyleKind.Dotted : CellBorderStyleKind.Thin))));

        if (side.Color != null)
        {
            string clr = ResolveSpreadsheetColor(side.Color, palette);
            if (!string.IsNullOrEmpty(clr)) model.ColorHex = clr;
        }

        return model;
    }

    private static string ResolveSpreadsheetColor(ColorType color, OfficeThemePalette palette)
    {
        if (color.Rgb?.Value != null)
        {
            return OfficeThemePalette.NormalizeRgbHex(color.Rgb.Value);
        }

        if (color.Theme != null)
        {
            double tint = color.Tint?.Value ?? 0.0;
            return palette.ResolveThemeIndex(color.Theme.Value, tint);
        }

        if (color.Indexed != null)
        {
            return OfficeThemePalette.ResolveIndexedColor(color.Indexed.Value);
        }

        return string.Empty;
    }

    private static void ParseMergedRange(SpreadsheetWorksheetModel model, string reference)
    {
        var parts = reference.Split(':');
        if (parts.Length != 2) return;

        var (startR, startC) = FormulaEvaluator.ParseCellReference(parts[0]);
        var (endR, endC) = FormulaEvaluator.ParseCellReference(parts[1]);

        var originCell = model.GetCell(startR, startC);
        originCell.IsMergedOrigin = true;
        originCell.MergeDown = endR - startR;
        originCell.MergeAcross = endC - startC;

        for (int r = startR; r <= endR; r++)
        {
            for (int c = startC; c <= endC; c++)
            {
                if (r == startR && c == startC) continue;
                model.GetCell(r, c).IsMergedChild = true;
            }
        }
    }

    private static void ParseDataValidations(Worksheet ws, SpreadsheetWorksheetModel model)
    {
        var dvs = ws.GetFirstChild<DataValidations>();
        if (dvs == null) return;

        foreach (var dv in dvs.Elements<DataValidation>())
        {
            if (dv.Type?.Value != DataValidationValues.List) continue;
            string rawList = dv.Formula1?.Text?.Trim('"') ?? string.Empty;
            if (string.IsNullOrEmpty(rawList)) continue;

            string? sqref = dv.SequenceOfReferences?.InnerText;
            if (string.IsNullOrEmpty(sqref)) continue;

            var firstPart = sqref.Split(' ')[0].Split(':')[0];
            var (_, col) = FormulaEvaluator.ParseCellReference(firstPart);
            model.DataValidations.Add(new DataValidationModel
            {
                ColumnIndex = col,
                AllowedValues = rawList.Split(',').Select(x => x.Trim()).Where(x => x.Length > 0).ToList()
            });
        }
    }

    private static void ParseConditionalFormatting(Worksheet ws, SpreadsheetWorksheetModel model)
    {
        foreach (var cf in ws.Elements<ConditionalFormatting>())
        {
            int colIdx = -1;
            string? sqref = cf.SequenceOfReferences?.InnerText;
            if (!string.IsNullOrEmpty(sqref))
            {
                var firstRef = sqref.Split(' ')[0].Split(':');
                if (firstRef.Length == 2)
                {
                    var (_, c1) = FormulaEvaluator.ParseCellReference(firstRef[0]);
                    var (_, c2) = FormulaEvaluator.ParseCellReference(firstRef[1]);
                    if (c1 == c2) colIdx = c1;
                }
            }

            foreach (var rule in cf.Elements<ConditionalFormattingRule>())
            {
                if (rule.Type?.Value == ConditionalFormatValues.DataBar)
                {
                    model.ConditionalFormattingRules.Add(new ConditionalFormattingRuleModel
                    {
                        RuleKind = ConditionalFormattingRuleKind.DataBar,
                        ColumnIndex = colIdx,
                        FillColorHex = "638EC6"
                    });
                    continue;
                }

                if (rule.Type?.Value == ConditionalFormatValues.CellIs && rule.Operator?.Value != null)
                {
                    var formulas = rule.Elements<DocumentFormat.OpenXml.Spreadsheet.Formula>().ToList();
                    double.TryParse(formulas.FirstOrDefault()?.Text, NumberStyles.Any, CultureInfo.InvariantCulture, out double v1);
                    double.TryParse(formulas.Skip(1).FirstOrDefault()?.Text, NumberStyles.Any, CultureInfo.InvariantCulture, out double v2);

                    var kind = rule.Operator.Value == ConditionalFormattingOperatorValues.LessThan
                        ? ConditionalFormattingRuleKind.LessThan
                        : (rule.Operator.Value == ConditionalFormattingOperatorValues.Equal
                            ? ConditionalFormattingRuleKind.Equal
                            : (rule.Operator.Value == ConditionalFormattingOperatorValues.Between
                                ? ConditionalFormattingRuleKind.Between
                                : ConditionalFormattingRuleKind.GreaterThan));

                    model.ConditionalFormattingRules.Add(new ConditionalFormattingRuleModel
                    {
                        RuleKind = kind,
                        Value1 = v1,
                        Value2 = v2,
                        ColumnIndex = colIdx
                    });
                }
            }
        }
    }

    private static void ParseHyperlinks(WorksheetPart wsPart, SpreadsheetWorksheetModel model)
    {
        var hyperlinks = wsPart.Worksheet?.GetFirstChild<Hyperlinks>();
        if (hyperlinks == null) return;

        foreach (var hl in hyperlinks.Elements<Hyperlink>())
        {
            if (hl.Reference?.Value == null || hl.Id?.Value == null) continue;
            var rel = wsPart.HyperlinkRelationships.FirstOrDefault(r => r.Id == hl.Id.Value);
            if (rel == null) continue;
            var (r, c) = FormulaEvaluator.ParseCellReference(hl.Reference.Value);
            model.GetCell(r, c).HyperlinkUrl = rel.Uri.ToString();
        }
    }

    private static void ParseComments(WorksheetPart wsPart, SpreadsheetWorksheetModel model)
    {
        var commentPart = wsPart.WorksheetCommentsPart;
        if (commentPart?.Comments?.CommentList == null) return;

        foreach (var comment in commentPart.Comments.CommentList.Elements<Comment>())
        {
            if (comment.Reference?.Value == null) continue;
            var (r, c) = FormulaEvaluator.ParseCellReference(comment.Reference.Value);
            model.GetCell(r, c).Comment = comment.CommentText?.InnerText ?? string.Empty;
        }
    }

    private static string ResolveCellValue(Cell cell, List<string> sstItems)
    {
        string val = cell.CellValue?.Text ?? string.Empty;
        if (cell.DataType?.Value == CellValues.SharedString)
        {
            if (int.TryParse(val, out int sstIdx) && sstIdx >= 0 && sstIdx < sstItems.Count)
            {
                return sstItems[sstIdx];
            }
        }

        if (cell.DataType?.Value == CellValues.InlineString)
        {
            return cell.InlineString?.InnerText ?? val;
        }

        if (cell.DataType?.Value == CellValues.Boolean)
        {
            return val == "1" ? "TRUE" : "FALSE";
        }

        return val;
    }

    private static void WriteSheetData(
        SpreadsheetWorksheetModel wsModel,
        SheetData sheetData,
        StyleRegistry styleReg,
        List<string> sstList,
        Dictionary<string, int> sstMap)
    {
        var cellsByRow = wsModel.Cells.Values
            .GroupBy(c => c.Row)
            .ToDictionary(g => g.Key, g => g.OrderBy(c => c.Column).ToList());

        var allRows = cellsByRow.Keys.Concat(wsModel.HiddenRows).Distinct().OrderBy(r => r);
        foreach (int rowIdx in allRows)
        {
            var row = new Row { RowIndex = (uint)rowIdx };
            if (wsModel.RowHeights.TryGetValue(rowIdx, out double h))
            {
                row.Height = h;
                row.CustomHeight = true;
            }

            if (wsModel.HiddenRows.Contains(rowIdx))
            {
                row.Hidden = true;
            }

            if (cellsByRow.TryGetValue(rowIdx, out var rowCells))
            {
                foreach (var cellModel in rowCells)
                {
                    bool hasStyle = cellModel.IsBold || cellModel.IsItalic || cellModel.IsUnderline || cellModel.IsStrikeThrough ||
                        !string.IsNullOrEmpty(cellModel.TextColorHex) || !string.IsNullOrEmpty(cellModel.BackgroundColorHex) ||
                        cellModel.Borders.HasAny || !string.IsNullOrEmpty(cellModel.NumberFormat) ||
                        cellModel.Alignment != TextAlignmentKind.Left || cellModel.WrapText ||
                        (!string.IsNullOrEmpty(cellModel.FontFamily) && cellModel.FontFamily != "Calibri") ||
                        Math.Abs(cellModel.FontSizePt - 11.0) > 0.01;

                    if (string.IsNullOrEmpty(cellModel.Value) && string.IsNullOrEmpty(cellModel.Formula) && !hasStyle)
                    {
                        continue;
                    }

                    string cellRef = FormulaEvaluator.ToCellReference(cellModel.Row, cellModel.Column);
                    var cell = new Cell { CellReference = cellRef, StyleIndex = styleReg.GetOrAddStyleIndex(cellModel) };

                    if (!string.IsNullOrEmpty(cellModel.Formula))
                    {
                        string cleanFormula = cellModel.Formula.StartsWith('=') ? cellModel.Formula.Substring(1) : cellModel.Formula;
                        cell.CellFormula = new CellFormula(cleanFormula);
                    }

                    if (!string.IsNullOrEmpty(cellModel.Value))
                    {
                        if (double.TryParse(cellModel.Value, NumberStyles.Any, CultureInfo.InvariantCulture, out _))
                        {
                            cell.DataType = CellValues.Number;
                            cell.CellValue = new CellValue(cellModel.Value);
                        }
                        else if (cellModel.Value.Equals("TRUE", StringComparison.OrdinalIgnoreCase) ||
                                 cellModel.Value.Equals("FALSE", StringComparison.OrdinalIgnoreCase))
                        {
                            cell.DataType = CellValues.Boolean;
                            cell.CellValue = new CellValue(cellModel.Value.Equals("TRUE", StringComparison.OrdinalIgnoreCase) ? "1" : "0");
                        }
                        else
                        {
                            if (!sstMap.TryGetValue(cellModel.Value, out int sstIdx))
                            {
                                sstIdx = sstList.Count;
                                sstList.Add(cellModel.Value);
                                sstMap[cellModel.Value] = sstIdx;
                            }

                            cell.DataType = CellValues.SharedString;
                            cell.CellValue = new CellValue(sstIdx.ToString());
                        }
                    }

                    row.AppendChild(cell);
                }
            }

            if (row.HasChildren || row.Hidden?.Value == true || row.Height != null)
            {
                sheetData.AppendChild(row);
            }
        }
    }

    private static SharedStringTable BuildSharedStringTable(List<string> items)
    {
        var sst = new SharedStringTable();
        foreach (string s in items)
        {
            sst.AppendChild(new SharedStringItem(new Text(s) { Space = SpaceProcessingModeValues.Preserve }));
        }

        return sst;
    }

    private static void WriteConditionalFormatting(Worksheet worksheet, SpreadsheetWorksheetModel wsModel, StyleRegistry styleReg)
    {
        int prio = 1;
        foreach (var rule in wsModel.ConditionalFormattingRules)
        {
            string colRange = rule.ColumnIndex > 0
                ? $"{FormulaEvaluator.ToCellReference(1, rule.ColumnIndex)}:{FormulaEvaluator.ToCellReference(Math.Max(50, wsModel.MaxRow), rule.ColumnIndex)}"
                : $"A1:{FormulaEvaluator.ToCellReference(Math.Max(50, wsModel.MaxRow), Math.Max(15, wsModel.MaxColumn))}";

            var cf = new ConditionalFormatting { SequenceOfReferences = new ListValue<StringValue>(new[] { new StringValue(colRange) }) };
            if (rule.RuleKind == ConditionalFormattingRuleKind.DataBar)
            {
                cf.AppendChild(new ConditionalFormattingRule(
                    new DataBar(
                        new ConditionalFormatValueObject { Type = ConditionalFormatValueObjectValues.Min },
                        new ConditionalFormatValueObject { Type = ConditionalFormatValueObjectValues.Max },
                        new DocumentFormat.OpenXml.Spreadsheet.Color { Rgb = "FF638EC6" }))
                {
                    Type = ConditionalFormatValues.DataBar,
                    Priority = prio++
                });
            }
            else
            {
                var op = rule.RuleKind switch
                {
                    ConditionalFormattingRuleKind.LessThan => ConditionalFormattingOperatorValues.LessThan,
                    ConditionalFormattingRuleKind.Equal => ConditionalFormattingOperatorValues.Equal,
                    ConditionalFormattingRuleKind.Between => ConditionalFormattingOperatorValues.Between,
                    _ => ConditionalFormattingOperatorValues.GreaterThan
                };
                var cfRule = new ConditionalFormattingRule
                {
                    Type = ConditionalFormatValues.CellIs,
                    Operator = op,
                    Priority = prio++,
                    FormatId = styleReg.AddDxf(rule.FillColorHex, rule.TextColorHex)
                };
                cfRule.AppendChild(new DocumentFormat.OpenXml.Spreadsheet.Formula(rule.Value1.ToString(CultureInfo.InvariantCulture)));
                if (rule.RuleKind == ConditionalFormattingRuleKind.Between)
                {
                    cfRule.AppendChild(new DocumentFormat.OpenXml.Spreadsheet.Formula(rule.Value2.ToString(CultureInfo.InvariantCulture)));
                }

                cf.AppendChild(cfRule);
            }

            worksheet.AppendChild(cf);
        }
    }

    private static void WriteDataValidations(Worksheet worksheet, SpreadsheetWorksheetModel wsModel)
    {
        var dvs = new DataValidations();
        foreach (var dv in wsModel.DataValidations)
        {
            if (dv.ColumnIndex <= 0 || dv.AllowedValues.Count == 0) continue;
            string range = $"{FormulaEvaluator.ToCellReference(1, dv.ColumnIndex)}:{FormulaEvaluator.ToCellReference(1000, dv.ColumnIndex)}";
            dvs.AppendChild(new DataValidation(
                new Formula1($"\"{string.Join(",", dv.AllowedValues)}\""))
            {
                Type = DataValidationValues.List,
                AllowBlank = true,
                SequenceOfReferences = new ListValue<StringValue>(new[] { new StringValue(range) })
            });
        }

        if (dvs.HasChildren)
        {
            dvs.Count = (uint)dvs.ChildElements.Count;
            worksheet.AppendChild(dvs);
        }
    }

    private static void WriteHyperlinks(WorksheetPart wsPart, Worksheet worksheet, SpreadsheetWorksheetModel wsModel)
    {
        var links = wsModel.Cells.Values.Where(c => !string.IsNullOrEmpty(c.HyperlinkUrl)).ToList();
        if (links.Count == 0) return;

        var hlElem = new Hyperlinks();
        foreach (var c in links)
        {
            if (Uri.TryCreate(c.HyperlinkUrl, UriKind.Absolute, out var uri))
            {
                var rel = wsPart.AddHyperlinkRelationship(uri, true);
                hlElem.AppendChild(new Hyperlink { Reference = FormulaEvaluator.ToCellReference(c.Row, c.Column), Id = rel.Id });
            }
        }

        if (hlElem.HasChildren) worksheet.AppendChild(hlElem);
    }

    private static void WriteComments(WorksheetPart wsPart, SpreadsheetWorksheetModel wsModel)
    {
        var commentCells = wsModel.Cells.Values.Where(c => !string.IsNullOrEmpty(c.Comment)).ToList();
        if (commentCells.Count == 0) return;

        var cPart = wsPart.AddNewPart<WorksheetCommentsPart>();
        var list = new CommentList();
        foreach (var c in commentCells)
        {
            list.AppendChild(new Comment(new CommentText(new Run(new Text(c.Comment))))
            {
                Reference = FormulaEvaluator.ToCellReference(c.Row, c.Column),
                AuthorId = 0U
            });
        }

        cPart.Comments = new Comments(new Authors(new Author("KanoAyuOffice")), list);
    }

    private static void AttachDrawingsToSheet(WorksheetPart wsPart, SpreadsheetWorksheetModel wsModel)
    {
        var drawingsPart = wsPart.AddNewPart<DrawingsPart>();
        var wsDrawing = new XDR.WorksheetDrawing();
        drawingsPart.WorksheetDrawing = wsDrawing;

        uint objId = 1;
        foreach (var chartModel in wsModel.Charts)
        {
            var chartPart = drawingsPart.AddNewPart<ChartPart>();
            BuildChartPart(chartPart, chartModel, wsModel.Name);

            var twoCellAnchor = new XDR.TwoCellAnchor(
                new XDR.FromMarker
                {
                    ColumnId = new XDR.ColumnId(chartModel.PositionColumn.ToString()),
                    ColumnOffset = new XDR.ColumnOffset("0"),
                    RowId = new XDR.RowId(chartModel.PositionRow.ToString()),
                    RowOffset = new XDR.RowOffset("0")
                },
                new XDR.ToMarker
                {
                    ColumnId = new XDR.ColumnId((chartModel.PositionColumn + 6).ToString()),
                    ColumnOffset = new XDR.ColumnOffset("0"),
                    RowId = new XDR.RowId((chartModel.PositionRow + 15).ToString()),
                    RowOffset = new XDR.RowOffset("0")
                },
                new XDR.GraphicFrame(
                    new XDR.NonVisualGraphicFrameProperties(
                        new XDR.NonVisualDrawingProperties { Id = objId++, Name = chartModel.Title },
                        new XDR.NonVisualGraphicFrameDrawingProperties()
                    ),
                    new XDR.Transform(new D.Offset { X = 0L, Y = 0L }, new D.Extents { Cx = 0L, Cy = 0L }),
                    new D.Graphic(
                        new D.GraphicData(
                            new C.ChartReference { Id = drawingsPart.GetIdOfPart(chartPart) }
                        ) { Uri = "http://schemas.openxmlformats.org/drawingml/2006/chart" }
                    )
                ),
                new XDR.ClientData()
            );

            wsDrawing.AppendChild(twoCellAnchor);
        }

        foreach (SpreadsheetShapeModel shp in wsModel.Shapes)
        {
            var fromMarker = new XDR.FromMarker
            {
                ColumnId = new XDR.ColumnId(Math.Max(0, shp.FromCol - 1).ToString()),
                ColumnOffset = new XDR.ColumnOffset(shp.FromColOffsetEmu.ToString()),
                RowId = new XDR.RowId(Math.Max(0, shp.FromRow - 1).ToString()),
                RowOffset = new XDR.RowOffset(shp.FromRowOffsetEmu.ToString())
            };
            var toMarker = new XDR.ToMarker
            {
                ColumnId = new XDR.ColumnId(Math.Max(0, shp.ToCol - 1).ToString()),
                ColumnOffset = new XDR.ColumnOffset(shp.ToColOffsetEmu.ToString()),
                RowId = new XDR.RowId(Math.Max(0, shp.ToRow - 1).ToString()),
                RowOffset = new XDR.RowOffset(shp.ToRowOffsetEmu.ToString())
            };

            if (shp.ImageData != null && shp.ImageData.Length > 0)
            {
                var imgPart = drawingsPart.AddImagePart(ImagePartType.Png);
                using (var ms = new MemoryStream(shp.ImageData)) imgPart.FeedData(ms);
                string relId = drawingsPart.GetIdOfPart(imgPart);
                var pic = new XDR.Picture(
                    new XDR.NonVisualPictureProperties(
                        new XDR.NonVisualDrawingProperties { Id = objId++, Name = $"Image {objId}" },
                        new XDR.NonVisualPictureDrawingProperties()),
                    new XDR.BlipFill(new D.Blip { Embed = relId }, new D.Stretch(new D.FillRectangle())),
                    new XDR.ShapeProperties(new D.PresetGeometry(new D.AdjustValueList()) { Preset = D.ShapeTypeValues.Rectangle }));
                wsDrawing.AppendChild(new XDR.TwoCellAnchor(fromMarker, toMarker, pic, new XDR.ClientData()));
                continue;
            }

            var spPr = new XDR.ShapeProperties(new D.PresetGeometry(new D.AdjustValueList())
            {
                Preset = shp.PresetGeometry.Equals("roundRect", StringComparison.OrdinalIgnoreCase)
                    ? D.ShapeTypeValues.RoundRectangle
                    : (shp.PresetGeometry.Equals("ellipse", StringComparison.OrdinalIgnoreCase) ? D.ShapeTypeValues.Ellipse : D.ShapeTypeValues.Rectangle)
            });

            if (shp.HasFill) spPr.AppendChild(new D.SolidFill(new D.RgbColorModelHex { Val = shp.FillColorHex.Replace("#", "") }));
            else spPr.AppendChild(new D.NoFill());

            if (shp.HasOutline)
            {
                spPr.AppendChild(new D.Outline(new D.SolidFill(new D.RgbColorModelHex { Val = shp.OutlineColorHex.Replace("#", "") }))
                {
                    Width = (int)(shp.OutlineWidthPt * 12700)
                });
            }
            else
            {
                spPr.AppendChild(new D.Outline(new D.NoFill()) { Width = 0 });
            }

            var shape = new XDR.Shape(
                new XDR.NonVisualShapeProperties(
                    new XDR.NonVisualDrawingProperties { Id = objId++, Name = $"Shape {objId}" },
                    new XDR.NonVisualShapeDrawingProperties()),
                spPr);

            if (!string.IsNullOrEmpty(shp.Text))
            {
                var rPr = new D.RunProperties(new D.SolidFill(new D.RgbColorModelHex { Val = shp.TextColorHex.Replace("#", "") }))
                {
                    FontSize = (int)Math.Round(shp.FontSizePt * 100),
                    Bold = shp.IsBold,
                    Italic = shp.IsItalic
                };
                if (!string.IsNullOrWhiteSpace(shp.FontFamily))
                {
                    rPr.AppendChild(new D.LatinFont { Typeface = shp.FontFamily });
                    rPr.AppendChild(new D.EastAsianFont { Typeface = shp.FontFamily });
                }

                var pPr = new D.ParagraphProperties
                {
                    Alignment = shp.TextAlignment switch
                    {
                        TextAlignmentKind.Left => D.TextAlignmentTypeValues.Left,
                        TextAlignmentKind.Right => D.TextAlignmentTypeValues.Right,
                        _ => D.TextAlignmentTypeValues.Center
                    }
                };
                shape.AppendChild(new XDR.TextBody(
                    new D.BodyProperties(),
                    new D.ListStyle(),
                    new D.Paragraph(pPr, new D.Run(rPr, new D.Text(shp.Text)))));
            }

            wsDrawing.AppendChild(new XDR.TwoCellAnchor(fromMarker, toMarker, shape, new XDR.ClientData()));
        }

        wsPart.Worksheet?.AppendChild(new Drawing { Id = wsPart.GetIdOfPart(drawingsPart) });
    }

    private static void BuildChartPart(ChartPart chartPart, SpreadsheetChartModel model, string sheetName)
    {
        var chartSpace = new C.ChartSpace();
        var chart = chartSpace.AppendChild(new C.Chart());
        var plotArea = chart.AppendChild(new C.PlotArea(new C.Layout()));

        string catRef = $"{sheetName}!{FormulaEvaluator.ToCellReference(model.StartRow, model.CategoryColumn)}:{FormulaEvaluator.ToCellReference(model.EndRow, model.CategoryColumn)}";
        string valRef = $"{sheetName}!{FormulaEvaluator.ToCellReference(model.StartRow, model.ValueColumn)}:{FormulaEvaluator.ToCellReference(model.EndRow, model.ValueColumn)}";

        var catAxisData = new C.CategoryAxisData(new C.StringReference(new C.Formula(catRef)));
        var valuesData = new C.Values(new C.NumberReference(new C.Formula(valRef)));

        if (model.ChartKind == OfficeChartKind.Pie)
        {
            var pieChart = plotArea.AppendChild(new C.PieChart(new C.VaryColors { Val = true }));
            pieChart.AppendChild(new C.PieChartSeries(
                new C.Index { Val = 0U },
                new C.Order { Val = 0U },
                new C.SeriesText(new C.NumericValue(model.Title)),
                catAxisData,
                valuesData));
        }
        else if (model.ChartKind == OfficeChartKind.Line || model.ChartKind == OfficeChartKind.Area)
        {
            var lineChart = plotArea.AppendChild(new C.LineChart(
                new C.Grouping { Val = C.GroupingValues.Standard },
                new C.VaryColors { Val = false }));
            lineChart.AppendChild(new C.LineChartSeries(
                new C.Index { Val = 0U },
                new C.Order { Val = 0U },
                new C.SeriesText(new C.NumericValue(model.Title)),
                catAxisData,
                valuesData));
            plotArea.AppendChild(new C.CategoryAxis(new C.AxisId { Val = 48271100U }));
            plotArea.AppendChild(new C.ValueAxis(new C.AxisId { Val = 48273000U }));
        }
        else
        {
            var barDir = model.ChartKind == OfficeChartKind.Bar ? C.BarDirectionValues.Bar : C.BarDirectionValues.Column;
            var barChart = plotArea.AppendChild(new C.BarChart(
                new C.BarDirection { Val = barDir },
                new C.BarGrouping { Val = C.BarGroupingValues.Clustered },
                new C.VaryColors { Val = false }));
            barChart.AppendChild(new C.BarChartSeries(
                new C.Index { Val = 0U },
                new C.Order { Val = 0U },
                new C.SeriesText(new C.NumericValue(model.Title)),
                catAxisData,
                valuesData));
            plotArea.AppendChild(new C.CategoryAxis(new C.AxisId { Val = 48271100U }));
            plotArea.AppendChild(new C.ValueAxis(new C.AxisId { Val = 48273000U }));
        }

        chart.AppendChild(new C.PlotVisibleOnly { Val = true });
        chartPart.ChartSpace = chartSpace;
    }

    private sealed class StyleRegistry
    {
        private readonly List<Font> _fonts = new();
        private readonly Dictionary<string, uint> _fontKeys = new();

        private readonly List<Fill> _fills = new();
        private readonly Dictionary<string, uint> _fillKeys = new();

        private readonly List<Border> _borders = new();
        private readonly Dictionary<string, uint> _borderKeys = new();

        private readonly List<NumberingFormat> _numFmts = new();
        private readonly Dictionary<string, uint> _numFmtKeys = new();
        private uint _nextCustomNumFmtId = 164;

        private readonly List<CellFormat> _cellFormats = new();
        private readonly Dictionary<string, uint> _cellFormatKeys = new();

        private readonly List<DifferentialFormat> _dxfs = new();

        public StyleRegistry()
        {
            _fonts.Add(new Font(new FontSize { Val = 11D }, new DocumentFormat.OpenXml.Spreadsheet.Color { Theme = 1U }, new FontName { Val = "Calibri" }));
            _fontKeys["Calibri|11|0|0|0|0|"] = 0U;

            _fills.Add(new Fill(new PatternFill { PatternType = PatternValues.None }));
            _fills.Add(new Fill(new PatternFill { PatternType = PatternValues.Gray125 }));
            _fillKeys["NONE"] = 0U;

            _borders.Add(new Border(new LeftBorder(), new RightBorder(), new TopBorder(), new BottomBorder(), new DiagonalBorder()));
            _borderKeys["NONE"] = 0U;

            _cellFormats.Add(new CellFormat { FontId = 0U, FillId = 0U, BorderId = 0U });
            _cellFormatKeys["DEFAULT"] = 0U;
        }

        public uint GetOrAddStyleIndex(SpreadsheetCellModel cell)
        {
            uint fontId = GetOrAddFont(cell);
            uint fillId = GetOrAddFill(cell.BackgroundColorHex);
            uint borderId = GetOrAddBorder(cell);
            uint numFmtId = GetOrAddNumFmt(cell.NumberFormat);
            string alignKey = $"{cell.Alignment}|{cell.VerticalAlignment}|{cell.WrapText}";

            string cfKey = $"{fontId}|{fillId}|{borderId}|{numFmtId}|{alignKey}";
            if (_cellFormatKeys.TryGetValue(cfKey, out uint idx)) return idx;

            var cf = new CellFormat
            {
                FontId = fontId,
                FillId = fillId,
                BorderId = borderId,
                NumberFormatId = numFmtId,
                ApplyFont = fontId > 0,
                ApplyFill = fillId > 0,
                ApplyBorder = borderId > 0,
                ApplyNumberFormat = numFmtId > 0
            };

            if (cell.Alignment != TextAlignmentKind.Left || cell.VerticalAlignment != VerticalAlignmentKind.Middle || cell.WrapText)
            {
                cf.ApplyAlignment = true;
                cf.Alignment = new Alignment
                {
                    Horizontal = cell.Alignment switch
                    {
                        TextAlignmentKind.Center => HorizontalAlignmentValues.Center,
                        TextAlignmentKind.Right => HorizontalAlignmentValues.Right,
                        TextAlignmentKind.Justify => HorizontalAlignmentValues.Justify,
                        _ => HorizontalAlignmentValues.Left
                    },
                    Vertical = cell.VerticalAlignment switch
                    {
                        VerticalAlignmentKind.Top => VerticalAlignmentValues.Top,
                        VerticalAlignmentKind.Bottom => VerticalAlignmentValues.Bottom,
                        _ => VerticalAlignmentValues.Center
                    },
                    WrapText = cell.WrapText
                };
            }

            idx = (uint)_cellFormats.Count;
            _cellFormats.Add(cf);
            _cellFormatKeys[cfKey] = idx;
            return idx;
        }

        public uint AddDxf(string fillHex, string textHex)
        {
            uint idx = (uint)_dxfs.Count;
            var dxf = new DifferentialFormat();
            if (!string.IsNullOrEmpty(textHex))
            {
                dxf.AppendChild(new Font(new DocumentFormat.OpenXml.Spreadsheet.Color { Rgb = "FF" + textHex.Replace("#", "") }));
            }

            if (!string.IsNullOrEmpty(fillHex))
            {
                dxf.AppendChild(new Fill(new PatternFill(new BackgroundColor { Rgb = "FF" + fillHex.Replace("#", "") }) { PatternType = PatternValues.Solid }));
            }

            _dxfs.Add(dxf);
            return idx;
        }

        private uint GetOrAddFont(SpreadsheetCellModel cell)
        {
            string family = string.IsNullOrEmpty(cell.FontFamily) ? "Calibri" : cell.FontFamily;
            double sz = cell.FontSizePt > 0 ? cell.FontSizePt : 11.0;
            string clr = OfficeThemePalette.NormalizeRgbHex(cell.TextColorHex);
            string key = $"{family}|{sz}|{(cell.IsBold ? 1 : 0)}|{(cell.IsItalic ? 1 : 0)}|{(cell.IsUnderline ? 1 : 0)}|{(cell.IsStrikeThrough ? 1 : 0)}|{clr}";

            if (_fontKeys.TryGetValue(key, out uint idx)) return idx;

            var f = new Font();
            if (cell.IsBold) f.AppendChild(new Bold());
            if (cell.IsItalic) f.AppendChild(new Italic());
            if (cell.IsUnderline) f.AppendChild(new Underline());
            if (cell.IsStrikeThrough) f.AppendChild(new Strike());
            f.AppendChild(new FontSize { Val = sz });
            if (!string.IsNullOrEmpty(clr)) f.AppendChild(new DocumentFormat.OpenXml.Spreadsheet.Color { Rgb = "FF" + clr });
            f.AppendChild(new FontName { Val = family });

            idx = (uint)_fonts.Count;
            _fonts.Add(f);
            _fontKeys[key] = idx;
            return idx;
        }

        private uint GetOrAddFill(string bgHex)
        {
            string clean = OfficeThemePalette.NormalizeRgbHex(bgHex);
            if (string.IsNullOrEmpty(clean) || clean == "FFFFFF") return 0U;
            if (_fillKeys.TryGetValue(clean, out uint idx)) return idx;

            var fill = new Fill(new PatternFill(
                new ForegroundColor { Rgb = "FF" + clean },
                new BackgroundColor { Indexed = 64U }) { PatternType = PatternValues.Solid });

            idx = (uint)_fills.Count;
            _fills.Add(fill);
            _fillKeys[clean] = idx;
            return idx;
        }

        private uint GetOrAddBorder(SpreadsheetCellModel cell)
        {
            if (!cell.Borders.HasAny && string.IsNullOrEmpty(cell.BorderStyle)) return 0U;

            var b = cell.Borders;
            if (!b.HasAny && !string.IsNullOrEmpty(cell.BorderStyle))
            {
                var defSide = new CellBorderSideModel { Style = CellBorderStyleKind.Thin, ColorHex = "000000" };
                b = new CellBordersModel { Left = defSide, Right = defSide, Top = defSide, Bottom = defSide };
            }

            string key = $"{b.Left.Style}:{b.Left.ColorHex}|{b.Right.Style}:{b.Right.ColorHex}|{b.Top.Style}:{b.Top.ColorHex}|{b.Bottom.Style}:{b.Bottom.ColorHex}";
            if (_borderKeys.TryGetValue(key, out uint idx)) return idx;

            var border = new Border(
                CreateBorderSide<LeftBorder>(b.Left),
                CreateBorderSide<RightBorder>(b.Right),
                CreateBorderSide<TopBorder>(b.Top),
                CreateBorderSide<BottomBorder>(b.Bottom),
                new DiagonalBorder());

            idx = (uint)_borders.Count;
            _borders.Add(border);
            _borderKeys[key] = idx;
            return idx;
        }

        private static T CreateBorderSide<T>(CellBorderSideModel side) where T : BorderPropertiesType, new()
        {
            var elem = new T();
            if (side.Style == CellBorderStyleKind.None) return elem;

            elem.Style = side.Style switch
            {
                CellBorderStyleKind.Medium => BorderStyleValues.Medium,
                CellBorderStyleKind.Thick => BorderStyleValues.Thick,
                CellBorderStyleKind.Double => BorderStyleValues.Double,
                CellBorderStyleKind.Dashed => BorderStyleValues.Dashed,
                CellBorderStyleKind.Dotted => BorderStyleValues.Dotted,
                _ => BorderStyleValues.Thin
            };

            string clr = OfficeThemePalette.NormalizeRgbHex(side.ColorHex);
            if (!string.IsNullOrEmpty(clr))
            {
                elem.AppendChild(new DocumentFormat.OpenXml.Spreadsheet.Color { Rgb = "FF" + clr });
            }

            return elem;
        }

        private uint GetOrAddNumFmt(string fmt)
        {
            if (string.IsNullOrWhiteSpace(fmt) || fmt.Equals("General", StringComparison.OrdinalIgnoreCase)) return 0U;
            if (_numFmtKeys.TryGetValue(fmt, out uint idx)) return idx;

            idx = _nextCustomNumFmtId++;
            _numFmts.Add(new NumberingFormat { NumberFormatId = idx, FormatCode = fmt });
            _numFmtKeys[fmt] = idx;
            return idx;
        }

        public Stylesheet BuildStylesheet()
        {
            var ss = new Stylesheet();
            if (_numFmts.Count > 0)
            {
                var nfs = new NumberingFormats { Count = (uint)_numFmts.Count };
                foreach (var nf in _numFmts) nfs.AppendChild(nf);
                ss.AppendChild(nfs);
            }

            var fonts = new Fonts { Count = (uint)_fonts.Count };
            foreach (var f in _fonts) fonts.AppendChild(f);
            ss.AppendChild(fonts);

            var fills = new Fills { Count = (uint)_fills.Count };
            foreach (var f in _fills) fills.AppendChild(f);
            ss.AppendChild(fills);

            var borders = new Borders { Count = (uint)_borders.Count };
            foreach (var b in _borders) borders.AppendChild(b);
            ss.AppendChild(borders);

            ss.AppendChild(new CellStyleFormats(new CellFormat { FontId = 0U, FillId = 0U, BorderId = 0U }) { Count = 1U });

            var cfs = new CellFormats { Count = (uint)_cellFormats.Count };
            foreach (var cf in _cellFormats) cfs.AppendChild(cf);
            ss.AppendChild(cfs);

            ss.AppendChild(new CellStyles(new CellStyle { Name = "Normal", FormatId = 0U, BuiltinId = 0U }) { Count = 1U });

            if (_dxfs.Count > 0)
            {
                var dxfs = new DifferentialFormats { Count = (uint)_dxfs.Count };
                foreach (var d in _dxfs) dxfs.AppendChild(d);
                ss.AppendChild(dxfs);
            }

            return ss;
        }
    }
}

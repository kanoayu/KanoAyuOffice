using System.Globalization;
using System.IO;
using KanoAyuOffice.Core.Common;
using KanoAyuOffice.Core.Models;
using KanoAyuOffice.Core.VBA;
using NPOI.HSSF.Record.Crypto;
using NPOI.HSSF.UserModel;
using NPOI.HSSF.Util;
using NPOI.SS.UserModel;
using NPOI.SS.Util;

namespace KanoAyuOffice.Core.Excel;

public sealed class XlsBinaryService
{
    public SpreadsheetWorkbookModel LoadWorkbook(string filePath, string? password = null)
    {
        var model = new SpreadsheetWorkbookModel();
        model.Worksheets.Clear();

        if (!File.Exists(filePath))
        {
            return model;
        }

        byte[] rawBytes = File.ReadAllBytes(filePath);
        if (Ole2CompoundFile.IsOle2Header(rawBytes))
        {
            model.RawVbaProjectBytes = rawBytes;
            model.VbaModules = VbaProjectBinaryCodec.ExtractModules(rawBytes);
        }

        bool isEnc = OfficeCryptoService.IsEncryptedPackage(rawBytes);
        if (isEnc && string.IsNullOrEmpty(password))
        {
            throw new OfficePasswordException(PasswordErrorKind.PasswordRequired, "このブックはパスワードで保護されています。");
        }

        HSSFWorkbook hssf;
        Biff8EncryptionKey.CurrentUserPassword = string.IsNullOrEmpty(password) ? null : password;
        try
        {
            using var ms = new MemoryStream(rawBytes);
            hssf = new HSSFWorkbook(ms);
        }
        catch (Exception ex) when (ex.GetType().Name.Contains("Encrypted", StringComparison.OrdinalIgnoreCase) || isEnc)
        {
            PasswordErrorKind kind = string.IsNullOrEmpty(password)
                ? PasswordErrorKind.PasswordRequired
                : PasswordErrorKind.InvalidPassword;
            string msg = kind == PasswordErrorKind.PasswordRequired
                ? "このブックはパスワードで保護されています。"
                : "パスワードが正しくありません。";
            throw new OfficePasswordException(kind, msg);
        }
        finally
        {
            Biff8EncryptionKey.CurrentUserPassword = null;
        }

        if (isEnc && !string.IsNullOrEmpty(password))
        {
            model.DocumentPassword = password;
        }

        var evaluator = new HSSFFormulaEvaluator(hssf);

        for (int i = 0; i < hssf.NumberOfSheets; i++)
        {
            var sheet = hssf.GetSheetAt(i);
            var wsModel = ConvertSheetFromHssf(hssf, sheet, evaluator);
            model.Worksheets.Add(wsModel);
        }

        for (int i = 0; i < hssf.NumberOfNames; i++)
        {
            var name = hssf.GetNameAt(i);
            if (!string.IsNullOrEmpty(name.NameName) && !string.IsNullOrEmpty(name.RefersToFormula))
            {
                model.DefinedNames[name.NameName] = name.RefersToFormula;
            }
        }

        if (model.Worksheets.Count == 0)
        {
            model.Worksheets.Add(new SpreadsheetWorksheetModel { Name = "Sheet1" });
        }

        return model;
    }

    public void SaveWorkbook(SpreadsheetWorkbookModel model, string filePath)
    {
        var hssf = new HSSFWorkbook();
        var styleCache = new Dictionary<string, ICellStyle>();

        foreach (var wsModel in model.Worksheets)
        {
            var sheet = hssf.CreateSheet(wsModel.Name);
            sheet.DisplayGridlines = wsModel.ShowGridLines;

            foreach (var kv in wsModel.ColumnWidths)
            {
                if (kv.Key >= 1 && kv.Key <= 255)
                {
                    sheet.SetColumnWidth(kv.Key - 1, (int)Math.Min(255 * 256, kv.Value * 256));
                }
            }

            if (wsModel.FreezeRow > 0 || wsModel.FreezeColumn > 0)
            {
                sheet.CreateFreezePane(wsModel.FreezeColumn, wsModel.FreezeRow);
            }

            var grouped = wsModel.Cells.Values.GroupBy(c => c.Row).OrderBy(g => g.Key);
            foreach (var rowGrp in grouped)
            {
                var row = sheet.CreateRow(rowGrp.Key - 1);
                if (wsModel.RowHeights.TryGetValue(rowGrp.Key, out double rh))
                {
                    row.HeightInPoints = (float)rh;
                }

                foreach (var cm in rowGrp.OrderBy(c => c.Column))
                {
                    var cell = row.CreateCell(cm.Column - 1);
                    if (!string.IsNullOrEmpty(cm.Formula))
                    {
                        string f = cm.Formula.StartsWith('=') ? cm.Formula.Substring(1) : cm.Formula;
                        try
                        {
                            cell.SetCellFormula(f);
                        }
                        catch
                        {
                            cell.SetCellValue(cm.Value);
                        }
                    }
                    else if (double.TryParse(cm.Value, NumberStyles.Any, CultureInfo.InvariantCulture, out double num))
                    {
                        cell.SetCellValue(num);
                    }
                    else if (cm.Value.Equals("TRUE", StringComparison.OrdinalIgnoreCase))
                    {
                        cell.SetCellValue(true);
                    }
                    else if (cm.Value.Equals("FALSE", StringComparison.OrdinalIgnoreCase))
                    {
                        cell.SetCellValue(false);
                    }
                    else
                    {
                        cell.SetCellValue(cm.Value);
                    }

                    cell.CellStyle = GetOrCreateHssfStyle(hssf, cm, styleCache);
                }
            }

            foreach (string merge in wsModel.MergedRanges)
            {
                var parts = merge.Split(':');
                if (parts.Length == 2)
                {
                    var (r1, c1) = FormulaEvaluator.ParseCellReference(parts[0]);
                    var (r2, c2) = FormulaEvaluator.ParseCellReference(parts[1]);
                    sheet.AddMergedRegion(new CellRangeAddress(r1 - 1, r2 - 1, c1 - 1, c2 - 1));
                }
            }

            if (!string.IsNullOrWhiteSpace(wsModel.AutoFilterRange))
            {
                var parts = wsModel.AutoFilterRange.Split(':');
                if (parts.Length == 2)
                {
                    var (r1, c1) = FormulaEvaluator.ParseCellReference(parts[0]);
                    var (r2, c2) = FormulaEvaluator.ParseCellReference(parts[1]);
                    sheet.SetAutoFilter(new CellRangeAddress(r1 - 1, r2 - 1, c1 - 1, c2 - 1));
                }
            }
        }

        if (!string.IsNullOrEmpty(model.DocumentPassword))
        {
            hssf.WriteProtectWorkbook(model.DocumentPassword, "KanoAyuOffice");
            Biff8EncryptionKey.CurrentUserPassword = model.DocumentPassword;
        }

        try
        {
            using var fs = File.Create(filePath);
            hssf.Write(fs);
        }
        finally
        {
            Biff8EncryptionKey.CurrentUserPassword = null;
        }
    }

    private static SpreadsheetWorksheetModel ConvertSheetFromHssf(HSSFWorkbook wb, ISheet sheet, HSSFFormulaEvaluator evaluator)
    {
        var ws = new SpreadsheetWorksheetModel
        {
            Name = sheet.SheetName ?? "Sheet",
            ShowGridLines = sheet.DisplayGridlines
        };

        var pane = sheet.PaneInformation;
        if (pane != null && pane.IsFreezePane())
        {
            ws.FreezeColumn = pane.VerticalSplitLeftColumn;
            ws.FreezeRow = pane.HorizontalSplitTopRow;
        }

        for (int c = 0; c <= 50; c++)
        {
            if (sheet.IsColumnHidden(c))
            {
                ws.HiddenColumns.Add(c + 1);
            }

            double w = sheet.GetColumnWidth(c);
            if (w > 0 && Math.Abs(w - sheet.DefaultColumnWidth * 256.0) > 1.0)
            {
                ws.ColumnWidths[c + 1] = w / 256.0;
            }
        }

        for (int r = sheet.FirstRowNum; r <= sheet.LastRowNum; r++)
        {
            var row = sheet.GetRow(r);
            if (row == null) continue;

            if (row.ZeroHeight)
            {
                ws.HiddenRows.Add(r + 1);
            }

            if (row.Height > 0 && row.Height != sheet.DefaultRowHeight)
            {
                ws.RowHeights[r + 1] = row.HeightInPoints;
            }

            for (int c = row.FirstCellNum; c < row.LastCellNum; c++)
            {
                if (c < 0) continue;
                var cell = row.GetCell(c);
                if (cell == null) continue;

                var cm = ws.GetCell(r + 1, c + 1);
                if (cell.CellType == CellType.Formula)
                {
                    cm.Formula = "=" + cell.CellFormula;
                    cm.Value = ReadEvaluatedHssfCell(cell, evaluator);
                }
                else
                {
                    cm.Value = ReadPlainHssfCell(cell);
                }

                if (cell.CellComment != null)
                {
                    cm.Comment = cell.CellComment.String?.String ?? string.Empty;
                }

                if (cell.Hyperlink != null)
                {
                    cm.HyperlinkUrl = cell.Hyperlink.Address ?? string.Empty;
                }

                ApplyHssfStyle(wb, cell.CellStyle, cm);
            }
        }

        for (int m = 0; m < sheet.NumMergedRegions; m++)
        {
            var reg = sheet.GetMergedRegion(m);
            if (reg == null) continue;
            string r1 = FormulaEvaluator.ToCellReference(reg.FirstRow + 1, reg.FirstColumn + 1);
            string r2 = FormulaEvaluator.ToCellReference(reg.LastRow + 1, reg.LastColumn + 1);
            ws.MergedRanges.Add($"{r1}:{r2}");

            var origin = ws.GetCell(reg.FirstRow + 1, reg.FirstColumn + 1);
            origin.IsMergedOrigin = true;
            origin.MergeDown = reg.LastRow - reg.FirstRow;
            origin.MergeAcross = reg.LastColumn - reg.FirstColumn;

            for (int rr = reg.FirstRow; rr <= reg.LastRow; rr++)
            {
                for (int cc = reg.FirstColumn; cc <= reg.LastColumn; cc++)
                {
                    if (rr == reg.FirstRow && cc == reg.FirstColumn) continue;
                    ws.GetCell(rr + 1, cc + 1).IsMergedChild = true;
                }
            }
        }

        return ws;
    }

    private static string ReadEvaluatedHssfCell(ICell cell, HSSFFormulaEvaluator evaluator)
    {
        try
        {
            var ev = evaluator.Evaluate(cell);
            return ev.CellType switch
            {
                CellType.Numeric => ev.NumberValue.ToString(CultureInfo.InvariantCulture),
                CellType.Boolean => ev.BooleanValue ? "TRUE" : "FALSE",
                CellType.String => ev.StringValue ?? string.Empty,
                CellType.Error => "#VALUE!",
                _ => string.Empty
            };
        }
        catch
        {
            return cell.CellType == CellType.Formula ? ReadCachedHssfValue(cell) : string.Empty;
        }
    }

    private static string ReadCachedHssfValue(ICell cell)
    {
        return cell.CachedFormulaResultType switch
        {
            CellType.Numeric => cell.NumericCellValue.ToString(CultureInfo.InvariantCulture),
            CellType.Boolean => cell.BooleanCellValue ? "TRUE" : "FALSE",
            CellType.String => cell.StringCellValue ?? string.Empty,
            _ => string.Empty
        };
    }

    private static string ReadPlainHssfCell(ICell cell)
    {
        return cell.CellType switch
        {
            CellType.Numeric => cell.NumericCellValue.ToString(CultureInfo.InvariantCulture),
            CellType.Boolean => cell.BooleanCellValue ? "TRUE" : "FALSE",
            CellType.String => cell.StringCellValue ?? string.Empty,
            CellType.Error => "#VALUE!",
            _ => string.Empty
        };
    }

    private static void ApplyHssfStyle(HSSFWorkbook wb, ICellStyle? style, SpreadsheetCellModel cm)
    {
        if (style == null) return;

        string? fmt = style.GetDataFormatString();
        if (!string.IsNullOrEmpty(fmt) && !fmt.Equals("General", StringComparison.OrdinalIgnoreCase))
        {
            cm.NumberFormat = fmt;
        }

        var font = style.GetFont(wb);
        if (font != null)
        {
            if (!string.IsNullOrEmpty(font.FontName)) cm.FontFamily = font.FontName;
            if (font.FontHeightInPoints > 0) cm.FontSizePt = font.FontHeightInPoints;
            cm.IsBold = font.IsBold;
            cm.IsItalic = font.IsItalic;
            cm.IsUnderline = font.Underline != FontUnderlineType.None;
            cm.IsStrikeThrough = font.IsStrikeout;

            if (font is HSSFFont hf)
            {
                var hColor = hf.GetHSSFColor(wb);
                string hex = HssfColorToHex(hColor);
                if (!string.IsNullOrEmpty(hex) && hex != "000000") cm.TextColorHex = hex;
            }
        }

        if (style.FillPattern == FillPattern.SolidForeground && style.FillForegroundColorColor is HSSFColor fg)
        {
            string hex = HssfColorToHex(fg);
            if (!string.IsNullOrEmpty(hex) && hex != "FFFFFF") cm.BackgroundColorHex = hex;
        }

        cm.Alignment = style.Alignment switch
        {
            HorizontalAlignment.Center => TextAlignmentKind.Center,
            HorizontalAlignment.Right => TextAlignmentKind.Right,
            HorizontalAlignment.Justify => TextAlignmentKind.Justify,
            _ => TextAlignmentKind.Left
        };

        cm.VerticalAlignment = style.VerticalAlignment switch
        {
            NPOI.SS.UserModel.VerticalAlignment.Top => VerticalAlignmentKind.Top,
            NPOI.SS.UserModel.VerticalAlignment.Bottom => VerticalAlignmentKind.Bottom,
            _ => VerticalAlignmentKind.Middle
        };

        cm.WrapText = style.WrapText;

        cm.Borders.Left.Style = MapNpoiBorder(style.BorderLeft);
        cm.Borders.Right.Style = MapNpoiBorder(style.BorderRight);
        cm.Borders.Top.Style = MapNpoiBorder(style.BorderTop);
        cm.Borders.Bottom.Style = MapNpoiBorder(style.BorderBottom);
        if (cm.Borders.HasAny) cm.BorderStyle = "Thin";
    }

    private static CellBorderStyleKind MapNpoiBorder(NPOI.SS.UserModel.BorderStyle bs)
    {
        return bs switch
        {
            NPOI.SS.UserModel.BorderStyle.None => CellBorderStyleKind.None,
            NPOI.SS.UserModel.BorderStyle.Medium => CellBorderStyleKind.Medium,
            NPOI.SS.UserModel.BorderStyle.Thick => CellBorderStyleKind.Thick,
            NPOI.SS.UserModel.BorderStyle.Double => CellBorderStyleKind.Double,
            NPOI.SS.UserModel.BorderStyle.Dashed => CellBorderStyleKind.Dashed,
            NPOI.SS.UserModel.BorderStyle.Dotted => CellBorderStyleKind.Dotted,
            _ => CellBorderStyleKind.Thin
        };
    }

    private static string HssfColorToHex(HSSFColor? color)
    {
        if (color == null) return string.Empty;
        byte[]? rgb = color.RGB;
        if (rgb == null || rgb.Length < 3) return string.Empty;
        return $"{rgb[0]:X2}{rgb[1]:X2}{rgb[2]:X2}";
    }

    private static ICellStyle GetOrCreateHssfStyle(HSSFWorkbook wb, SpreadsheetCellModel cm, Dictionary<string, ICellStyle> cache)
    {
        string key = $"{cm.FontFamily}|{cm.FontSizePt}|{cm.IsBold}|{cm.IsItalic}|{cm.TextColorHex}|{cm.BackgroundColorHex}|{cm.NumberFormat}|{cm.Alignment}|{cm.WrapText}|{cm.Borders.Bottom.Style}";
        if (cache.TryGetValue(key, out var existing)) return existing;

        var st = wb.CreateCellStyle();
        var font = wb.CreateFont();
        font.FontName = string.IsNullOrEmpty(cm.FontFamily) ? "Calibri" : cm.FontFamily;
        font.FontHeightInPoints = cm.FontSizePt > 0 ? cm.FontSizePt : 11;
        font.IsBold = cm.IsBold;
        font.IsItalic = cm.IsItalic;
        if (cm.IsUnderline) font.Underline = FontUnderlineType.Single;
        font.IsStrikeout = cm.IsStrikeThrough;
        st.SetFont(font);

        if (!string.IsNullOrEmpty(cm.NumberFormat))
        {
            st.DataFormat = wb.CreateDataFormat().GetFormat(cm.NumberFormat);
        }

        if (!string.IsNullOrEmpty(cm.BackgroundColorHex))
        {
            st.FillPattern = FillPattern.SolidForeground;
            st.FillForegroundColor = IndexedColors.LightYellow.Index;
        }

        st.Alignment = cm.Alignment switch
        {
            TextAlignmentKind.Center => HorizontalAlignment.Center,
            TextAlignmentKind.Right => HorizontalAlignment.Right,
            TextAlignmentKind.Justify => HorizontalAlignment.Justify,
            _ => HorizontalAlignment.Left
        };
        st.WrapText = cm.WrapText;

        if (cm.Borders.HasAny || !string.IsNullOrEmpty(cm.BorderStyle))
        {
            st.BorderBottom = NPOI.SS.UserModel.BorderStyle.Thin;
            st.BorderTop = NPOI.SS.UserModel.BorderStyle.Thin;
            st.BorderLeft = NPOI.SS.UserModel.BorderStyle.Thin;
            st.BorderRight = NPOI.SS.UserModel.BorderStyle.Thin;
        }

        cache[key] = st;
        return st;
    }
}

using System.IO;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using KanoAyuOffice.Core.Common;
using KanoAyuOffice.Core.Excel;
using KanoAyuOffice.Core.Models;
using KanoAyuOffice.Core.VBA;
using A = DocumentFormat.OpenXml.Drawing;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using PIC = DocumentFormat.OpenXml.Drawing.Pictures;

namespace KanoAyuOffice.Core.Word;

public sealed class DocxService
{
    private sealed class ResolvedStyle
    {
        public string? BasedOn { get; set; }
        public string? FontFamily { get; set; }
        public double? FontSizePt { get; set; }
        public bool? Bold { get; set; }
        public bool? Italic { get; set; }
        public string? ColorHex { get; set; }
        public TextAlignmentKind? Alignment { get; set; }
        public double? SpacingBeforePt { get; set; }
        public double? SpacingAfterPt { get; set; }
        public double? LineSpacingMultiplier { get; set; }
        public double? IndentLeftPt { get; set; }
        public double? IndentRightPt { get; set; }
        public double? IndentFirstLinePt { get; set; }
        public double? IndentHangingPt { get; set; }
    }

    public WordDocumentModel LoadDocument(string filePath)
    {
        var model = new WordDocumentModel();
        if (!File.Exists(filePath))
        {
            return model;
        }

        using var doc = WordprocessingDocument.Open(filePath, false);
        var mainPart = doc.MainDocumentPart;
        if (mainPart?.Document?.Body == null)
        {
            return model;
        }

        model.Title = Path.GetFileNameWithoutExtension(filePath);
        var palette = OfficeThemePalette.FromThemePart(mainPart.ThemePart);
        var stylesMap = BuildStylesMap(mainPart.StyleDefinitionsPart?.Styles, palette);
        var defaultStyle = BuildDocDefaults(mainPart.StyleDefinitionsPart?.Styles, palette);
        var numberingCounters = new Dictionary<int, int>();

        var body = mainPart.Document.Body;
        ParseSectionProperties(body.Elements<SectionProperties>().LastOrDefault(), mainPart, model);

        foreach (var element in body.Elements())
        {
            if (element is Paragraph p)
            {
                var styleId = p.ParagraphProperties?.ParagraphStyleId?.Val?.Value;
                if (styleId != null && styleId.StartsWith("WordArt_", StringComparison.Ordinal))
                {
                    var waModel = ParseWordArt(p, styleId);
                    model.WordArts.Add(waModel);
                    model.Blocks.Add(waModel);
                    continue;
                }

                var drawings = new List<IWordBlockModel>();
                foreach (var run in p.Elements<Run>())
                {
                    foreach (var drawing in run.Elements<DocumentFormat.OpenXml.Wordprocessing.Drawing>())
                    {
                        var block = ParseDrawing(drawing, mainPart, palette);
                        if (block != null) drawings.Add(block);
                    }
                }

                var paraModel = ParseParagraph(p, mainPart, stylesMap, defaultStyle, palette, numberingCounters);
                if (paraModel.Runs.Count > 0 || drawings.Count == 0)
                {
                    model.Paragraphs.Add(paraModel);
                    model.Blocks.Add(paraModel);
                }

                foreach (var blk in drawings)
                {
                    if (blk is WordImageModel img) model.Images.Add(img);
                    if (blk is WordShapeModel shp) model.Shapes.Add(shp);
                    model.Blocks.Add(blk);
                }

                continue;
            }

            if (element is Table t)
            {
                var tableModel = ParseTable(t, mainPart, stylesMap, defaultStyle, palette);
                model.Tables.Add(tableModel);
                model.Blocks.Add(tableModel);
            }
        }

        if (mainPart.VbaProjectPart != null)
        {
            using var vbaStream = mainPart.VbaProjectPart.GetStream();
            using var ms = new MemoryStream();
            vbaStream.CopyTo(ms);
            model.RawVbaProjectBytes = ms.ToArray();
            model.VbaModules = VbaProjectBinaryCodec.ExtractModules(model.RawVbaProjectBytes);
        }

        return model;
    }

    public void SaveDocument(WordDocumentModel model, string filePath)
    {
        if (string.IsNullOrWhiteSpace(filePath))
        {
            return;
        }

        var docType = filePath.EndsWith(".dotx", StringComparison.OrdinalIgnoreCase)
            ? WordprocessingDocumentType.Template
            : (filePath.EndsWith(".docm", StringComparison.OrdinalIgnoreCase)
                ? WordprocessingDocumentType.MacroEnabledDocument
                : WordprocessingDocumentType.Document);

        using var doc = WordprocessingDocument.Create(filePath, docType);
        var mainPart = doc.AddMainDocumentPart();
        mainPart.Document = new Document();
        var body = mainPart.Document.AppendChild(new Body());

        EnsureStyleDefinitionsPart(mainPart);

        var blocks = new List<IWordBlockModel>(model.Blocks);
        if (blocks.Count == 0)
        {
            foreach (var p in model.Paragraphs) blocks.Add(p);
            foreach (var t in model.Tables) blocks.Add(t);
            foreach (var img in model.Images) blocks.Add(img);
            foreach (var shp in model.Shapes) blocks.Add(shp);
            foreach (var wa in model.WordArts) blocks.Add(wa);
        }
        else
        {
            foreach (var wa in model.WordArts)
            {
                if (!blocks.Contains(wa)) blocks.Add(wa);
            }
        }

        uint drawingId = 1;
        foreach (var block in blocks)
        {
            if (block is WordParagraphModel p)
            {
                body.AppendChild(CreateParagraph(p, mainPart));
            }
            else if (block is WordTableModel t)
            {
                body.AppendChild(CreateTable(t, mainPart));
            }
            else if (block is WordImageModel img)
            {
                AppendImage(mainPart, body, img, drawingId++);
            }
            else if (block is WordShapeModel shp)
            {
                AppendShape(body, shp, drawingId++);
            }
            else if (block is WordWordArtModel wa)
            {
                var pPr = new ParagraphProperties(
                    new ParagraphStyleId { Val = $"WordArt_{wa.Preset}" },
                    new Justification { Val = ConvertAlignment(wa.Alignment) }
                );
                var waPara = new Paragraph(
                    pPr,
                    new Run(
                        new RunProperties(
                            new RunFonts { Ascii = wa.FontFamily, HighAnsi = wa.FontFamily, EastAsia = wa.FontFamily },
                            new Bold(),
                            new Color { Val = wa.FillColorHex.Replace("#", "") },
                            new FontSize { Val = ((int)(wa.FontSizePt * 2)).ToString() }
                        ),
                        new Text(wa.Text) { Space = SpaceProcessingModeValues.Preserve }
                    )
                );
                body.AppendChild(waPara);
            }
        }

        var sectPr = BuildSectionProperties(model, mainPart);
        body.AppendChild(sectPr);

        if (!string.IsNullOrWhiteSpace(model.Section.PageBackgroundHex) &&
            !model.Section.PageBackgroundHex.Equals("FFFFFF", StringComparison.OrdinalIgnoreCase))
        {
            mainPart.Document.InsertAt(
                new DocumentBackground { Color = model.Section.PageBackgroundHex.TrimStart('#') },
                0);
        }

        WriteDocumentSettings(mainPart, model);

        if (docType == WordprocessingDocumentType.MacroEnabledDocument)
        {
            byte[]? vbaBytes = model.RawVbaProjectBytes != null && model.RawVbaProjectBytes.Length > 0
                ? model.RawVbaProjectBytes
                : (model.VbaModules.Count > 0 ? VbaProjectBinaryCodec.BuildProjectBinary(model.VbaModules) : null);
            if (vbaBytes != null && vbaBytes.Length > 0)
            {
                var vbaPart = mainPart.AddNewPart<VbaProjectPart>();
                using var ms = new MemoryStream(vbaBytes);
                vbaPart.FeedData(ms);
            }
        }

        mainPart.Document.Save();
    }

    private static void ParseSectionProperties(SectionProperties? sectPr, MainDocumentPart mainPart, WordDocumentModel model)
    {
        if (sectPr != null)
        {
            var pageSize = sectPr.GetFirstChild<PageSize>();
            if (pageSize != null)
            {
                if (pageSize.Width != null) model.Section.PageWidthPt = pageSize.Width.Value / 20.0;
                if (pageSize.Height != null) model.Section.PageHeightPt = pageSize.Height.Value / 20.0;
                if (pageSize.Orient != null)
                {
                    model.Section.Orient = pageSize.Orient.Value.ToString();
                    model.Section.IsLandscape = pageSize.Orient.Value == PageOrientationValues.Landscape;
                }
            }

            var margin = sectPr.GetFirstChild<PageMargin>();
            if (margin != null)
            {
                if (margin.Top != null) model.Section.MarginTopPt = margin.Top.Value / 20.0;
                if (margin.Bottom != null) model.Section.MarginBottomPt = margin.Bottom.Value / 20.0;
                if (margin.Left != null) model.Section.MarginLeftPt = (double)margin.Left.Value / 20.0;
                if (margin.Right != null) model.Section.MarginRightPt = (double)margin.Right.Value / 20.0;
            }

            var textDir = sectPr.GetFirstChild<TextDirection>();
            string? tdRaw = textDir?.Val?.InnerText;
            if (!string.IsNullOrEmpty(tdRaw) &&
                (tdRaw.StartsWith("tbRl", StringComparison.OrdinalIgnoreCase) || tdRaw.Equals("vertical", StringComparison.OrdinalIgnoreCase)))
            {
                model.Section.IsVerticalText = true;
            }

            var docGrid = sectPr.GetFirstChild<DocGrid>();
            if (docGrid?.Type?.Value == DocGridValues.SnapToChars)
            {
                model.Section.GridMode = WordGridModeKind.Genko20x20;
            }

            var cols = sectPr.GetFirstChild<Columns>();
            if (cols?.ColumnCount?.Value is short colNum && colNum > 1)
            {
                model.Section.ColumnCount = Math.Clamp((int)colNum, 1, 3);
            }

            var pgBorders = sectPr.GetFirstChild<PageBorders>();
            if (pgBorders != null && pgBorders.HasChildren)
            {
                model.Section.HasPageBorder = true;
            }
        }

        string? bgHex = mainPart.Document?.DocumentBackground?.Color?.Value;
        if (!string.IsNullOrWhiteSpace(bgHex) && !bgHex.Equals("auto", StringComparison.OrdinalIgnoreCase))
        {
            model.Section.PageBackgroundHex = bgHex.TrimStart('#');
        }

        var docVars = mainPart.DocumentSettingsPart?.Settings?.GetFirstChild<DocumentVariables>();
        if (docVars != null)
        {
            foreach (DocumentVariable dv in docVars.Elements<DocumentVariable>())
            {
                string? name = dv.Name?.Value;
                string? val = dv.Val?.Value;
                if (string.IsNullOrEmpty(name) || val == null) continue;

                if (name.Equals("kaGridMode", StringComparison.OrdinalIgnoreCase) &&
                    Enum.TryParse<WordGridModeKind>(val, ignoreCase: true, out var gm))
                {
                    model.Section.GridMode = gm;
                }
                else if (name.Equals("kaWatermark", StringComparison.OrdinalIgnoreCase))
                {
                    model.Section.WatermarkText = val;
                }
            }
        }

        if (mainPart.HeaderParts != null && mainPart.HeaderParts.Any())
        {
            var hdr = mainPart.HeaderParts.First();
            if (hdr.Header != null)
            {
                model.Section.HeaderText = string.Join(" ", hdr.Header.Descendants<Text>().Select(t => t.Text));
            }
        }

        if (mainPart.FooterParts != null && mainPart.FooterParts.Any())
        {
            var ftr = mainPart.FooterParts.First();
            if (ftr.Footer != null)
            {
                model.Section.FooterText = string.Join(" ", ftr.Footer.Descendants<Text>().Select(t => t.Text));
            }
        }
    }

    private static SectionProperties BuildSectionProperties(WordDocumentModel model, MainDocumentPart mainPart)
    {
        var sectPr = new SectionProperties();

        if (!string.IsNullOrWhiteSpace(model.Section.HeaderText))
        {
            var headerPart = mainPart.AddNewPart<HeaderPart>();
            headerPart.Header = new Header(
                new Paragraph(
                    new ParagraphProperties(new Justification { Val = JustificationValues.Left }),
                    new Run(
                        new RunProperties(new Color { Val = "666666" }, new FontSize { Val = "18" }),
                        new Text(model.Section.HeaderText) { Space = SpaceProcessingModeValues.Preserve }
                    )
                )
            );
            sectPr.AppendChild(new HeaderReference { Type = HeaderFooterValues.Default, Id = mainPart.GetIdOfPart(headerPart) });
        }

        if (!string.IsNullOrWhiteSpace(model.Section.FooterText))
        {
            var footerPart = mainPart.AddNewPart<FooterPart>();
            footerPart.Footer = new Footer(
                new Paragraph(
                    new ParagraphProperties(new Justification { Val = JustificationValues.Center }),
                    new Run(
                        new RunProperties(new Color { Val = "666666" }, new FontSize { Val = "18" }),
                        new Text(model.Section.FooterText) { Space = SpaceProcessingModeValues.Preserve }
                    )
                )
            );
            sectPr.AppendChild(new FooterReference { Type = HeaderFooterValues.Default, Id = mainPart.GetIdOfPart(footerPart) });
        }

        var pageSize = new PageSize
        {
            Width = (uint)(model.Section.PageWidthPt * 20),
            Height = (uint)(model.Section.PageHeightPt * 20)
        };
        if (!string.IsNullOrEmpty(model.Section.Orient) && Enum.TryParse<PageOrientationValues>(model.Section.Orient, true, out var orient))
        {
            pageSize.Orient = orient;
        }
        else if (model.Section.IsLandscape)
        {
            pageSize.Orient = PageOrientationValues.Landscape;
        }

        sectPr.AppendChild(pageSize);
        sectPr.AppendChild(new PageMargin
        {
            Top = (int)(model.Section.MarginTopPt * 20),
            Bottom = (int)(model.Section.MarginBottomPt * 20),
            Left = (uint)(model.Section.MarginLeftPt * 20),
            Right = (uint)(model.Section.MarginRightPt * 20)
        });

        if (model.Section.HasPageBorder)
        {
            sectPr.AppendChild(new PageBorders(
                new TopBorder { Val = BorderValues.Double, Size = 6, Color = "475569" },
                new BottomBorder { Val = BorderValues.Double, Size = 6, Color = "475569" },
                new LeftBorder { Val = BorderValues.Double, Size = 6, Color = "475569" },
                new RightBorder { Val = BorderValues.Double, Size = 6, Color = "475569" }));
        }

        if (model.Section.ColumnCount > 1)
        {
            sectPr.AppendChild(new Columns { ColumnCount = (short)Math.Clamp(model.Section.ColumnCount, 1, 3), Space = "425" });
        }

        if (model.Section.IsVerticalText)
        {
            sectPr.AppendChild(new TextDirection { Val = TextDirectionValues.TopToBottomRightToLeft });
        }

        if (model.Section.GridMode != WordGridModeKind.None)
        {
            sectPr.AppendChild(new DocGrid { Type = DocGridValues.SnapToChars, LinePitch = 360, CharacterSpace = 0 });
        }

        return sectPr;
    }

    private static void WriteDocumentSettings(MainDocumentPart mainPart, WordDocumentModel model)
    {
        bool needBg = !string.IsNullOrWhiteSpace(model.Section.PageBackgroundHex) &&
                      !model.Section.PageBackgroundHex.Equals("FFFFFF", StringComparison.OrdinalIgnoreCase);
        bool needGridVar = model.Section.GridMode != WordGridModeKind.None;
        bool needWatermark = !string.IsNullOrWhiteSpace(model.Section.WatermarkText);

        if (!needBg && !needGridVar && !needWatermark)
        {
            return;
        }

        var settingsPart = mainPart.DocumentSettingsPart ?? mainPart.AddNewPart<DocumentSettingsPart>();
        var settings = settingsPart.Settings ?? new Settings();
        settingsPart.Settings = settings;

        if (needBg)
        {
            settings.AppendChild(new DisplayBackgroundShape());
        }

        if (needGridVar || needWatermark)
        {
            var vars = new DocumentVariables();
            if (needGridVar)
            {
                vars.AppendChild(new DocumentVariable { Name = "kaGridMode", Val = model.Section.GridMode.ToString() });
            }

            if (needWatermark)
            {
                vars.AppendChild(new DocumentVariable { Name = "kaWatermark", Val = model.Section.WatermarkText });
            }

            settings.AppendChild(vars);
        }

        settings.Save();
    }

    private static Dictionary<string, ResolvedStyle> BuildStylesMap(Styles? styles, OfficeThemePalette palette)
    {
        var map = new Dictionary<string, ResolvedStyle>(StringComparer.OrdinalIgnoreCase);
        if (styles == null) return map;

        foreach (var st in styles.Elements<Style>())
        {
            string? id = st.StyleId?.Value;
            if (string.IsNullOrEmpty(id)) continue;

            var rs = new ResolvedStyle { BasedOn = st.BasedOn?.Val?.Value };
            ExtractParagraphPropsIntoStyle(st.StyleParagraphProperties, rs);
            ExtractRunPropsIntoStyle(st.StyleRunProperties, rs, palette);
            map[id] = rs;
        }

        return map;
    }

    private static ResolvedStyle BuildDocDefaults(Styles? styles, OfficeThemePalette palette)
    {
        var def = new ResolvedStyle
        {
            FontFamily = palette.MinorFont,
            FontSizePt = 10.5,
            ColorHex = "000000",
            SpacingAfterPt = 8.0,
            LineSpacingMultiplier = 1.15
        };

        var docDef = styles?.GetFirstChild<DocDefaults>();
        if (docDef == null) return def;

        var rPrDef = docDef.RunPropertiesDefault?.RunPropertiesBaseStyle;
        if (rPrDef != null)
        {
            if (rPrDef.RunFonts?.EastAsia?.Value != null) def.FontFamily = rPrDef.RunFonts.EastAsia.Value;
            else if (rPrDef.RunFonts?.Ascii?.Value != null) def.FontFamily = rPrDef.RunFonts.Ascii.Value;
            if (rPrDef.FontSize?.Val?.Value != null && double.TryParse(rPrDef.FontSize.Val.Value, out double hp)) def.FontSizePt = hp / 2.0;
        }

        var pPrDef = docDef.ParagraphPropertiesDefault?.ParagraphPropertiesBaseStyle;
        if (pPrDef?.SpacingBetweenLines != null)
        {
            if (pPrDef.SpacingBetweenLines.After != null && double.TryParse(pPrDef.SpacingBetweenLines.After.Value, out double af)) def.SpacingAfterPt = af / 20.0;
            if (pPrDef.SpacingBetweenLines.Line != null && double.TryParse(pPrDef.SpacingBetweenLines.Line.Value, out double ln)) def.LineSpacingMultiplier = ln / 240.0;
        }

        return def;
    }

    private static void ExtractParagraphPropsIntoStyle(StyleParagraphProperties? pPr, ResolvedStyle rs)
    {
        if (pPr == null) return;
        if (pPr.Justification?.Val?.Value != null) rs.Alignment = ResolveAlignment(pPr.Justification.Val.Value);
        if (pPr.SpacingBetweenLines != null)
        {
            if (pPr.SpacingBetweenLines.Before != null && double.TryParse(pPr.SpacingBetweenLines.Before.Value, out double b)) rs.SpacingBeforePt = b / 20.0;
            if (pPr.SpacingBetweenLines.After != null && double.TryParse(pPr.SpacingBetweenLines.After.Value, out double a)) rs.SpacingAfterPt = a / 20.0;
            if (pPr.SpacingBetweenLines.Line != null && double.TryParse(pPr.SpacingBetweenLines.Line.Value, out double l)) rs.LineSpacingMultiplier = l / 240.0;
        }

        if (pPr.Indentation != null)
        {
            if (pPr.Indentation.Left != null && double.TryParse(pPr.Indentation.Left.Value, out double il)) rs.IndentLeftPt = il / 20.0;
            if (pPr.Indentation.Right != null && double.TryParse(pPr.Indentation.Right.Value, out double ir)) rs.IndentRightPt = ir / 20.0;
            if (pPr.Indentation.FirstLine != null && double.TryParse(pPr.Indentation.FirstLine.Value, out double fl)) rs.IndentFirstLinePt = fl / 20.0;
            if (pPr.Indentation.Hanging != null && double.TryParse(pPr.Indentation.Hanging.Value, out double hg)) rs.IndentHangingPt = hg / 20.0;
        }
    }

    private static void ExtractRunPropsIntoStyle(StyleRunProperties? rPr, ResolvedStyle rs, OfficeThemePalette palette)
    {
        if (rPr == null) return;
        if (rPr.RunFonts?.EastAsia?.Value != null) rs.FontFamily = rPr.RunFonts.EastAsia.Value;
        else if (rPr.RunFonts?.Ascii?.Value != null) rs.FontFamily = rPr.RunFonts.Ascii.Value;
        if (rPr.FontSize?.Val?.Value != null && double.TryParse(rPr.FontSize.Val.Value, out double hp)) rs.FontSizePt = hp / 2.0;
        if (rPr.Bold != null) rs.Bold = rPr.Bold.Val?.Value ?? true;
        if (rPr.Italic != null) rs.Italic = rPr.Italic.Val?.Value ?? true;
        if (rPr.Color != null) rs.ColorHex = ResolveOpenXmlColor(rPr.Color, palette);
    }

    private static ResolvedStyle ResolveStyleChain(string? styleId, Dictionary<string, ResolvedStyle> map, ResolvedStyle def)
    {
        var chain = new List<ResolvedStyle>();
        string? cur = styleId;
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        while (!string.IsNullOrEmpty(cur) && seen.Add(cur) && map.TryGetValue(cur, out var st))
        {
            chain.Add(st);
            cur = st.BasedOn;
        }

        chain.Reverse();
        var merged = new ResolvedStyle
        {
            FontFamily = def.FontFamily,
            FontSizePt = def.FontSizePt,
            ColorHex = def.ColorHex,
            SpacingBeforePt = def.SpacingBeforePt ?? 0,
            SpacingAfterPt = def.SpacingAfterPt ?? 8.0,
            LineSpacingMultiplier = def.LineSpacingMultiplier ?? 1.15
        };

        foreach (var st in chain)
        {
            if (st.FontFamily != null) merged.FontFamily = st.FontFamily;
            if (st.FontSizePt.HasValue) merged.FontSizePt = st.FontSizePt;
            if (st.Bold.HasValue) merged.Bold = st.Bold;
            if (st.Italic.HasValue) merged.Italic = st.Italic;
            if (!string.IsNullOrEmpty(st.ColorHex)) merged.ColorHex = st.ColorHex;
            if (st.Alignment.HasValue) merged.Alignment = st.Alignment;
            if (st.SpacingBeforePt.HasValue) merged.SpacingBeforePt = st.SpacingBeforePt;
            if (st.SpacingAfterPt.HasValue) merged.SpacingAfterPt = st.SpacingAfterPt;
            if (st.LineSpacingMultiplier.HasValue) merged.LineSpacingMultiplier = st.LineSpacingMultiplier;
            if (st.IndentLeftPt.HasValue) merged.IndentLeftPt = st.IndentLeftPt;
            if (st.IndentRightPt.HasValue) merged.IndentRightPt = st.IndentRightPt;
            if (st.IndentFirstLinePt.HasValue) merged.IndentFirstLinePt = st.IndentFirstLinePt;
            if (st.IndentHangingPt.HasValue) merged.IndentHangingPt = st.IndentHangingPt;
        }

        return merged;
    }

    private static WordWordArtModel ParseWordArt(Paragraph p, string styleId)
    {
        string presetStr = styleId.Substring("WordArt_".Length);
        Enum.TryParse<WordArtPresetKind>(presetStr, out var presetKind);
        string text = string.Join("", p.Descendants<Text>().Select(t => t.Text));
        var firstRun = p.Elements<Run>().FirstOrDefault();
        string colorVal = firstRun?.RunProperties?.Color?.Val?.Value ?? "2563EB";
        string fontFamily = firstRun?.RunProperties?.RunFonts?.EastAsia?.Value
            ?? firstRun?.RunProperties?.RunFonts?.Ascii?.Value
            ?? "Yu Gothic UI";
        string? szVal = firstRun?.RunProperties?.FontSize?.Val?.Value;
        double fontPt = 32.0;
        if (szVal != null && double.TryParse(szVal, out double halfPts)) fontPt = halfPts / 2.0;

        return new WordWordArtModel
        {
            Text = text,
            Preset = presetKind,
            FontFamily = fontFamily,
            FillColorHex = colorVal,
            FontSizePt = fontPt,
            Alignment = p.ParagraphProperties?.Justification?.Val?.Value != null
                ? ResolveAlignment(p.ParagraphProperties.Justification.Val.Value)
                : TextAlignmentKind.Center
        };
    }

    private WordParagraphModel ParseParagraph(
        Paragraph p,
        MainDocumentPart mainPart,
        Dictionary<string, ResolvedStyle> stylesMap,
        ResolvedStyle defaultStyle,
        OfficeThemePalette palette,
        Dictionary<int, int> numberingCounters)
    {
        var pPr = p.ParagraphProperties;
        string? styleId = pPr?.ParagraphStyleId?.Val?.Value;
        var resolved = ResolveStyleChain(styleId, stylesMap, defaultStyle);

        var result = new WordParagraphModel
        {
            StyleId = styleId ?? string.Empty,
            Alignment = resolved.Alignment ?? TextAlignmentKind.Left,
            SpacingBeforePt = resolved.SpacingBeforePt ?? 0,
            SpacingAfterPt = resolved.SpacingAfterPt ?? 8.0,
            LineSpacingMultiplier = resolved.LineSpacingMultiplier ?? 1.15,
            IndentLeftPt = resolved.IndentLeftPt ?? 0,
            IndentRightPt = resolved.IndentRightPt ?? 0,
            IndentFirstLinePt = resolved.IndentFirstLinePt ?? 0,
            IndentHangingPt = resolved.IndentHangingPt ?? 0,
            HeadingLevel = DetectHeadingLevel(styleId)
        };

        if (pPr != null)
        {
            if (pPr.Justification?.Val?.Value != null) result.Alignment = ResolveAlignment(pPr.Justification.Val.Value);
            if (pPr.PageBreakBefore != null && (pPr.PageBreakBefore.Val == null || pPr.PageBreakBefore.Val.Value)) result.PageBreakBefore = true;

            if (pPr.Shading?.Fill?.Value != null && !pPr.Shading.Fill.Value.Equals("auto", StringComparison.OrdinalIgnoreCase))
            {
                result.ShadingColorHex = pPr.Shading.Fill.Value;
            }

            if (pPr.ParagraphBorders?.BottomBorder?.Color?.Value != null)
            {
                result.BottomBorderColorHex = pPr.ParagraphBorders.BottomBorder.Color.Value;
            }

            if (pPr.Indentation != null)
            {
                if (pPr.Indentation.Left != null && double.TryParse(pPr.Indentation.Left.Value, out double l)) result.IndentLeftPt = l / 20.0;
                if (pPr.Indentation.Right != null && double.TryParse(pPr.Indentation.Right.Value, out double r)) result.IndentRightPt = r / 20.0;
                if (pPr.Indentation.FirstLine != null && double.TryParse(pPr.Indentation.FirstLine.Value, out double fl)) result.IndentFirstLinePt = fl / 20.0;
                if (pPr.Indentation.Hanging != null && double.TryParse(pPr.Indentation.Hanging.Value, out double hg)) result.IndentHangingPt = hg / 20.0;
            }

            if (pPr.SpacingBetweenLines != null)
            {
                if (pPr.SpacingBetweenLines.Before != null && double.TryParse(pPr.SpacingBetweenLines.Before.Value, out double b)) result.SpacingBeforePt = b / 20.0;
                if (pPr.SpacingBetweenLines.After != null && double.TryParse(pPr.SpacingBetweenLines.After.Value, out double a)) result.SpacingAfterPt = a / 20.0;
                if (pPr.SpacingBetweenLines.Line != null && double.TryParse(pPr.SpacingBetweenLines.Line.Value, out double line))
                {
                    if (pPr.SpacingBetweenLines.LineRule?.Value == LineSpacingRuleValues.Exact)
                    {
                        result.LineSpacingRule = LineSpacingRuleKind.Exact;
                        result.LineSpacingMultiplier = line / 20.0;
                    }
                    else
                    {
                        result.LineSpacingMultiplier = line / 240.0;
                    }
                }
            }

            if (pPr.NumberingProperties != null)
            {
                result.IsBullet = true;
                result.ListLevel = pPr.NumberingProperties.NumberingLevelReference?.Val?.Value ?? 0;
                int numId = pPr.NumberingProperties.NumberingId?.Val?.Value ?? 1;
                result.ListMarkerText = ResolveListMarker(mainPart.NumberingDefinitionsPart?.Numbering, numId, result.ListLevel, numberingCounters);
                if (result.IndentLeftPt <= 0) result.IndentLeftPt = (result.ListLevel + 1) * 18.0;
            }
        }

        foreach (var child in p.Elements())
        {
            if (child is Run run)
            {
                AddRunsFromOpenXmlRun(run, result.Runs, resolved, palette, string.Empty);
            }
            else if (child is Hyperlink link)
            {
                string url = string.Empty;
                if (link.Id?.Value != null)
                {
                    var hRel = mainPart.HyperlinkRelationships.FirstOrDefault(r => r.Id == link.Id.Value);
                    url = hRel?.Uri?.ToString() ?? string.Empty;
                }

                foreach (var hRun in link.Elements<Run>())
                {
                    AddRunsFromOpenXmlRun(hRun, result.Runs, resolved, palette, url);
                }
            }
        }

        return result;
    }

    private static void AddRunsFromOpenXmlRun(
        Run run,
        List<WordRunModel> targetRuns,
        ResolvedStyle resolved,
        OfficeThemePalette palette,
        string hyperlinkUrl)
    {
        var rPr = run.RunProperties;
        string fontFamily = resolved.FontFamily ?? "Yu Gothic UI";
        string asciiFont = fontFamily;
        string eaFont = fontFamily;

        if (rPr?.RunFonts != null)
        {
            if (rPr.RunFonts.Ascii?.Value != null) { asciiFont = rPr.RunFonts.Ascii.Value; fontFamily = asciiFont; }
            if (rPr.RunFonts.EastAsia?.Value != null) { eaFont = rPr.RunFonts.EastAsia.Value; fontFamily = eaFont; }
        }

        double fontSize = resolved.FontSizePt ?? 10.5;
        if (rPr?.FontSize?.Val?.Value != null && double.TryParse(rPr.FontSize.Val.Value, out double szHalf))
        {
            fontSize = szHalf / 2.0;
        }

        string colorHex = !string.IsNullOrEmpty(hyperlinkUrl) ? "0563C1" : (resolved.ColorHex ?? "000000");
        if (rPr?.Color != null)
        {
            string parsedColor = ResolveOpenXmlColor(rPr.Color, palette);
            if (!string.IsNullOrEmpty(parsedColor)) colorHex = parsedColor;
        }

        bool bold = rPr?.Bold != null ? (rPr.Bold.Val?.Value ?? true) : (resolved.Bold ?? false);
        bool italic = rPr?.Italic != null ? (rPr.Italic.Val?.Value ?? true) : (resolved.Italic ?? false);
        bool strike = rPr?.Strike != null && (rPr.Strike.Val?.Value ?? true);
        var underline = !string.IsNullOrEmpty(hyperlinkUrl) ? UnderlineKind.Single : UnderlineKind.None;
        if (rPr?.Underline?.Val != null)
        {
            underline = rPr.Underline.Val.Value == UnderlineValues.None
                ? UnderlineKind.None
                : (rPr.Underline.Val.Value == UnderlineValues.Double ? UnderlineKind.Double : UnderlineKind.Single);
        }

        string highlightHex = rPr?.Highlight?.Val != null
            ? OfficeThemePalette.ResolveWordHighlightColor(rPr.Highlight.Val.Value.ToString())
            : string.Empty;

        var vScript = VerticalScriptKind.Normal;
        if (rPr?.VerticalTextAlignment?.Val != null)
        {
            if (rPr.VerticalTextAlignment.Val.Value == VerticalPositionValues.Superscript) vScript = VerticalScriptKind.Superscript;
            else if (rPr.VerticalTextAlignment.Val.Value == VerticalPositionValues.Subscript) vScript = VerticalScriptKind.Subscript;
        }

        foreach (var rc in run.Elements())
        {
            if (rc is Text txt)
            {
                targetRuns.Add(new WordRunModel
                {
                    Text = txt.Text,
                    FontFamily = fontFamily,
                    AsciiFontFamily = asciiFont,
                    EastAsiaFontFamily = eaFont,
                    FontSizePt = fontSize,
                    IsBold = bold,
                    IsItalic = italic,
                    Underline = underline,
                    IsStrikeThrough = strike,
                    TextColorHex = colorHex,
                    HighlightColorHex = highlightHex,
                    VerticalScript = vScript,
                    HyperlinkUrl = hyperlinkUrl
                });
            }
            else if (rc is TabChar)
            {
                targetRuns.Add(new WordRunModel { IsTab = true, Text = "\t", FontFamily = fontFamily, FontSizePt = fontSize });
            }
            else if (rc is Break br)
            {
                if (br.Type?.Value == BreakValues.Page)
                {
                    targetRuns.Add(new WordRunModel { IsPageBreak = true });
                }
                else
                {
                    targetRuns.Add(new WordRunModel { IsLineBreak = true, Text = "\n", FontFamily = fontFamily, FontSizePt = fontSize });
                }
            }
        }
    }

    private static string ResolveListMarker(Numbering? numbering, int numId, int level, Dictionary<int, int> counters)
    {
        string format = "bullet";
        if (numbering != null)
        {
            var numInst = numbering.Elements<NumberingInstance>().FirstOrDefault(n => n.NumberID?.Value == numId);
            int? absId = numInst?.AbstractNumId?.Val?.Value;
            if (absId.HasValue)
            {
                var abs = numbering.Elements<AbstractNum>().FirstOrDefault(a => a.AbstractNumberId?.Value == absId.Value);
                var lvl = abs?.Elements<Level>().FirstOrDefault(l => l.LevelIndex?.Value == level);
                format = lvl?.NumberingFormat?.Val?.Value.ToString().ToLowerInvariant() ?? "bullet";
            }
        }

        if (format == "bullet") return "• ";
        int key = numId * 16 + level;
        int next = counters.TryGetValue(key, out int prev) ? prev + 1 : 1;
        counters[key] = next;
        return $"{next}. ";
    }

    private static HeadingLevelKind DetectHeadingLevel(string? styleId)
    {
        if (string.IsNullOrEmpty(styleId)) return HeadingLevelKind.None;
        if (styleId.Contains("1") && styleId.Contains("Heading", StringComparison.OrdinalIgnoreCase)) return HeadingLevelKind.Heading1;
        if (styleId.Contains("2") && styleId.Contains("Heading", StringComparison.OrdinalIgnoreCase)) return HeadingLevelKind.Heading2;
        if (styleId.Contains("3") && styleId.Contains("Heading", StringComparison.OrdinalIgnoreCase)) return HeadingLevelKind.Heading3;
        return HeadingLevelKind.None;
    }

    private static string ResolveOpenXmlColor(Color color, OfficeThemePalette palette)
    {
        if (color.Val?.Value != null && !color.Val.Value.Equals("auto", StringComparison.OrdinalIgnoreCase))
        {
            return OfficeThemePalette.NormalizeRgbHex(color.Val.Value);
        }

        if (color.ThemeColor?.Value != null)
        {
            return palette.ResolveSchemeName(color.ThemeColor.Value.ToString());
        }

        return string.Empty;
    }

    private IWordBlockModel? ParseDrawing(DocumentFormat.OpenXml.Wordprocessing.Drawing drawing, MainDocumentPart mainPart, OfficeThemePalette palette)
    {
        var inline = drawing.GetFirstChild<DW.Inline>();
        var anchor = drawing.GetFirstChild<DW.Anchor>();
        var container = inline != null ? (OpenXmlElement)inline : anchor;
        if (container == null) return null;

        var graphicData = container.GetFirstChild<A.Graphic>()?.GetFirstChild<A.GraphicData>();
        if (graphicData == null) return null;

        var extents = container.GetFirstChild<DW.Extent>();
        long cx = extents?.Cx?.Value ?? 1828800L;
        long cy = extents?.Cy?.Value ?? 1828800L;

        var pic = graphicData.GetFirstChild<PIC.Picture>();
        if (pic != null)
        {
            var blip = pic.GetFirstChild<PIC.BlipFill>()?.GetFirstChild<A.Blip>();
            if (blip?.Embed?.Value != null)
            {
                var imgPart = mainPart.GetPartById(blip.Embed.Value);
                using var stream = imgPart.GetStream();
                using var ms = new MemoryStream();
                stream.CopyTo(ms);
                return new WordImageModel
                {
                    ImageData = ms.ToArray(),
                    ContentType = imgPart.ContentType,
                    WidthEmu = cx,
                    HeightEmu = cy
                };
            }
        }

        var wsp = graphicData.GetFirstChild<DocumentFormat.OpenXml.Office2010.Word.DrawingShape.WordprocessingShape>();
        if (wsp != null)
        {
            var spPr = wsp.GetFirstChild<DocumentFormat.OpenXml.Office2010.Word.DrawingShape.ShapeProperties>();
            var preset = spPr?.GetFirstChild<A.PresetGeometry>()?.Preset?.Value;
            var shapeType = ShapeTypeKind.Rectangle;
            if (preset == A.ShapeTypeValues.Ellipse) shapeType = ShapeTypeKind.Ellipse;
            else if (preset == A.ShapeTypeValues.RoundRectangle) shapeType = ShapeTypeKind.RoundedRectangle;
            else if (preset == A.ShapeTypeValues.Triangle) shapeType = ShapeTypeKind.Triangle;
            else if (preset == A.ShapeTypeValues.RightArrow) shapeType = ShapeTypeKind.RightArrow;

            string fillHex = "FFFFFF";
            var solidFill = spPr?.GetFirstChild<A.SolidFill>();
            var srgbClr = solidFill?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value;
            var schemeClr = solidFill?.GetFirstChild<A.SchemeColor>()?.Val?.Value.ToString();
            if (!string.IsNullOrEmpty(srgbClr)) fillHex = srgbClr;
            else if (!string.IsNullOrEmpty(schemeClr)) fillHex = palette.ResolveSchemeName(schemeClr);

            string outHex = "000000";
            double outW = 1.0;
            var outline = spPr?.GetFirstChild<A.Outline>();
            if (outline != null)
            {
                if (outline.Width != null) outW = outline.Width.Value / 12700.0;
                string? outClr = outline.GetFirstChild<A.SolidFill>()?.GetFirstChild<A.RgbColorModelHex>()?.Val?.Value;
                if (!string.IsNullOrEmpty(outClr)) outHex = outClr;
            }

            string text = string.Join("\n", wsp.Descendants<Text>().Select(t => t.Text));
            return new WordShapeModel
            {
                ShapeType = shapeType,
                WidthEmu = cx,
                HeightEmu = cy,
                FillColorHex = fillHex,
                OutlineColorHex = outHex,
                OutlineWidthPt = outW,
                Text = text,
                IsFloating = anchor != null
            };
        }

        return null;
    }

    private Paragraph CreateParagraph(WordParagraphModel model, MainDocumentPart mainPart)
    {
        var p = new Paragraph();
        var pPr = new ParagraphProperties();

        if (!string.IsNullOrEmpty(model.StyleId))
        {
            pPr.AppendChild(new ParagraphStyleId { Val = model.StyleId });
        }

        if (model.PageBreakBefore)
        {
            pPr.AppendChild(new PageBreakBefore());
        }

        if (!string.IsNullOrEmpty(model.ShadingColorHex))
        {
            pPr.AppendChild(new Shading { Val = ShadingPatternValues.Clear, Fill = model.ShadingColorHex.Replace("#", "") });
        }

        var spacing = new SpacingBetweenLines();
        bool hasSpacing = false;
        if (model.SpacingBeforePt > 0) { spacing.Before = ((uint)(model.SpacingBeforePt * 20)).ToString(); hasSpacing = true; }
        if (model.SpacingAfterPt >= 0) { spacing.After = ((uint)(model.SpacingAfterPt * 20)).ToString(); hasSpacing = true; }
        if (model.LineSpacingMultiplier > 0)
        {
            spacing.Line = model.LineSpacingRule == LineSpacingRuleKind.Exact
                ? ((int)(model.LineSpacingMultiplier * 20)).ToString()
                : ((int)(model.LineSpacingMultiplier * 240)).ToString();
            spacing.LineRule = model.LineSpacingRule == LineSpacingRuleKind.Exact ? LineSpacingRuleValues.Exact : LineSpacingRuleValues.Auto;
            hasSpacing = true;
        }

        if (hasSpacing) pPr.AppendChild(spacing);

        var ind = new Indentation();
        bool hasInd = false;
        if (model.IndentLeftPt > 0) { ind.Left = ((int)(model.IndentLeftPt * 20)).ToString(); hasInd = true; }
        if (model.IndentRightPt > 0) { ind.Right = ((int)(model.IndentRightPt * 20)).ToString(); hasInd = true; }
        if (model.IndentFirstLinePt > 0) { ind.FirstLine = ((int)(model.IndentFirstLinePt * 20)).ToString(); hasInd = true; }
        if (model.IndentHangingPt > 0) { ind.Hanging = ((int)(model.IndentHangingPt * 20)).ToString(); hasInd = true; }
        if (hasInd) pPr.AppendChild(ind);

        pPr.AppendChild(new Justification { Val = ConvertAlignment(model.Alignment) });
        p.AppendChild(pPr);

        if (model.IsBullet && !string.IsNullOrEmpty(model.ListMarkerText) &&
            !model.FullText.StartsWith(model.ListMarkerText, StringComparison.Ordinal))
        {
            p.AppendChild(new Run(new Text(model.ListMarkerText) { Space = SpaceProcessingModeValues.Preserve }));
        }

        foreach (var r in model.Runs)
        {
            var run = new Run();
            var rPr = new RunProperties();

            if (!string.IsNullOrEmpty(r.AsciiFontFamily) || !string.IsNullOrEmpty(r.EastAsiaFontFamily))
            {
                var fonts = new RunFonts();
                if (!string.IsNullOrEmpty(r.AsciiFontFamily)) { fonts.Ascii = r.AsciiFontFamily; fonts.HighAnsi = r.AsciiFontFamily; }
                if (!string.IsNullOrEmpty(r.EastAsiaFontFamily)) fonts.EastAsia = r.EastAsiaFontFamily;
                rPr.AppendChild(fonts);
            }
            else if (!string.IsNullOrEmpty(r.FontFamily))
            {
                rPr.AppendChild(new RunFonts { Ascii = r.FontFamily, HighAnsi = r.FontFamily, EastAsia = r.FontFamily });
            }

            if (r.IsBold) rPr.AppendChild(new Bold());
            if (r.IsItalic) rPr.AppendChild(new Italic());
            if (r.IsStrikeThrough) rPr.AppendChild(new Strike());
            if (!string.IsNullOrEmpty(r.TextColorHex)) rPr.AppendChild(new Color { Val = r.TextColorHex.Replace("#", "") });
            if (r.FontSizePt > 0) rPr.AppendChild(new FontSize { Val = ((int)(r.FontSizePt * 2)).ToString() });
            if (r.Underline != UnderlineKind.None)
            {
                rPr.AppendChild(new Underline { Val = r.Underline == UnderlineKind.Double ? UnderlineValues.Double : UnderlineValues.Single });
            }

            if (r.VerticalScript != VerticalScriptKind.Normal)
            {
                rPr.AppendChild(new VerticalTextAlignment
                {
                    Val = r.VerticalScript == VerticalScriptKind.Superscript ? VerticalPositionValues.Superscript : VerticalPositionValues.Subscript
                });
            }

            run.AppendChild(rPr);

            if (r.IsPageBreak) run.AppendChild(new Break { Type = BreakValues.Page });
            else if (r.IsLineBreak) run.AppendChild(new Break());
            else if (r.IsTab) run.AppendChild(new TabChar());
            else run.AppendChild(new Text(r.Text) { Space = SpaceProcessingModeValues.Preserve });

            if (!string.IsNullOrEmpty(r.HyperlinkUrl) && Uri.TryCreate(r.HyperlinkUrl, UriKind.Absolute, out var uri))
            {
                var hRel = mainPart.AddHyperlinkRelationship(uri, true);
                p.AppendChild(new Hyperlink(run) { Id = hRel.Id });
            }
            else
            {
                p.AppendChild(run);
            }
        }

        return p;
    }

    private WordTableModel ParseTable(
        Table table,
        MainDocumentPart mainPart,
        Dictionary<string, ResolvedStyle> stylesMap,
        ResolvedStyle defaultStyle,
        OfficeThemePalette palette)
    {
        var model = new WordTableModel();
        var grid = table.GetFirstChild<TableGrid>();
        if (grid != null)
        {
            foreach (var gc in grid.Elements<GridColumn>())
            {
                if (gc.Width != null && double.TryParse(gc.Width.Value, out double wTwips))
                {
                    model.ColumnWidthsPt.Add(wTwips / 20.0);
                }
            }
        }

        var dummyCounters = new Dictionary<int, int>();
        foreach (var row in table.Elements<TableRow>())
        {
            var rowList = new List<WordTableCellModel>();
            double rowH = 0;
            var trHeight = row.TableRowProperties?.GetFirstChild<TableRowHeight>();
            if (trHeight?.Val != null) rowH = trHeight.Val.Value / 20.0;
            model.RowHeightsPt.Add(rowH);

            foreach (var cell in row.Elements<TableCell>())
            {
                var tcPr = cell.TableCellProperties;
                int colSpan = tcPr?.GridSpan?.Val?.Value ?? 1;
                bool isMergeCont = tcPr?.VerticalMerge != null && tcPr.VerticalMerge.Val == null;

                string bgHex = "FFFFFF";
                if (tcPr?.Shading?.Fill?.Value != null && !tcPr.Shading.Fill.Value.Equals("auto", StringComparison.OrdinalIgnoreCase))
                {
                    bgHex = tcPr.Shading.Fill.Value;
                }

                double widthPt = 0;
                if (tcPr?.TableCellWidth?.Width != null && double.TryParse(tcPr.TableCellWidth.Width.Value, out double cwTwips))
                {
                    widthPt = cwTwips / 20.0;
                }

                var cellModel = new WordTableCellModel
                {
                    BackgroundColorHex = bgHex,
                    ColSpan = colSpan,
                    IsMergedContinuation = isMergeCont,
                    WidthPt = widthPt
                };

                foreach (var cp in cell.Elements<Paragraph>())
                {
                    var pm = ParseParagraph(cp, mainPart, stylesMap, defaultStyle, palette, dummyCounters);
                    cellModel.Paragraphs.Add(pm);
                }

                if (cellModel.Paragraphs.Count > 0 && cellModel.Paragraphs[0].Runs.Any(r => r.IsBold))
                {
                    cellModel.IsBold = true;
                }

                rowList.Add(cellModel);
            }

            model.Rows.Add(rowList);
        }

        model.RowCount = model.Rows.Count;
        model.ColumnCount = model.Rows.Count > 0 ? model.Rows.Max(r => r.Sum(c => Math.Max(1, c.ColSpan))) : 0;
        return model;
    }

    private Table CreateTable(WordTableModel model, MainDocumentPart mainPart)
    {
        var table = new Table();
        var tblPr = new TableProperties(
            new TableWidth { Width = "0", Type = TableWidthUnitValues.Auto },
            new TableBorders(
                new TopBorder { Val = BorderValues.Single, Size = 4, Color = "BFBFBF" },
                new BottomBorder { Val = BorderValues.Single, Size = 4, Color = "BFBFBF" },
                new LeftBorder { Val = BorderValues.Single, Size = 4, Color = "BFBFBF" },
                new RightBorder { Val = BorderValues.Single, Size = 4, Color = "BFBFBF" },
                new InsideHorizontalBorder { Val = BorderValues.Single, Size = 4, Color = "BFBFBF" },
                new InsideVerticalBorder { Val = BorderValues.Single, Size = 4, Color = "BFBFBF" }
            )
        );
        table.AppendChild(tblPr);

        if (model.ColumnWidthsPt.Count > 0)
        {
            var grid = new TableGrid();
            foreach (double w in model.ColumnWidthsPt)
            {
                grid.AppendChild(new GridColumn { Width = ((int)(w * 20)).ToString() });
            }

            table.AppendChild(grid);
        }

        foreach (var rowData in model.Rows)
        {
            var tr = new TableRow();
            foreach (var cellData in rowData)
            {
                var tc = new TableCell();
                var tcPr = new TableCellProperties();
                if (cellData.WidthPt > 0)
                {
                    tcPr.AppendChild(new TableCellWidth { Width = ((int)(cellData.WidthPt * 20)).ToString(), Type = TableWidthUnitValues.Dxa });
                }

                if (cellData.ColSpan > 1)
                {
                    tcPr.AppendChild(new GridSpan { Val = cellData.ColSpan });
                }

                if (!string.IsNullOrEmpty(cellData.BackgroundColorHex) && !cellData.BackgroundColorHex.Equals("FFFFFF", StringComparison.OrdinalIgnoreCase))
                {
                    tcPr.AppendChild(new Shading { Val = ShadingPatternValues.Clear, Fill = cellData.BackgroundColorHex.Replace("#", "") });
                }

                tc.AppendChild(tcPr);

                if (cellData.Paragraphs.Count > 0)
                {
                    foreach (var cp in cellData.Paragraphs)
                    {
                        tc.AppendChild(CreateParagraph(cp, mainPart));
                    }
                }
                else
                {
                    var p = new Paragraph(new Run(
                        new RunProperties(cellData.IsBold ? new Bold() : new Bold { Val = false }),
                        new Text(cellData.Text) { Space = SpaceProcessingModeValues.Preserve }));
                    tc.AppendChild(p);
                }

                tr.AppendChild(tc);
            }

            table.AppendChild(tr);
        }

        return table;
    }

    private static void EnsureStyleDefinitionsPart(MainDocumentPart mainPart)
    {
        if (mainPart.StyleDefinitionsPart != null) return;
        var part = mainPart.AddNewPart<StyleDefinitionsPart>();
        part.Styles = new Styles(
            new Style(
                new StyleName { Val = "Normal" },
                new PrimaryStyle(),
                new StyleParagraphProperties(new SpacingBetweenLines { After = "160", Line = "276", LineRule = LineSpacingRuleValues.Auto }),
                new StyleRunProperties(new RunFonts { Ascii = "Calibri", EastAsia = "Yu Gothic UI" }, new FontSize { Val = "22" })
            ) { Type = StyleValues.Paragraph, StyleId = "Normal", Default = true },
            new Style(
                new StyleName { Val = "heading 1" },
                new BasedOn { Val = "Normal" },
                new StyleParagraphProperties(new SpacingBetweenLines { Before = "240", After = "120" }),
                new StyleRunProperties(new Bold(), new Color { Val = "2B579A" }, new FontSize { Val = "36" })
            ) { Type = StyleValues.Paragraph, StyleId = "Heading1" },
            new Style(
                new StyleName { Val = "heading 2" },
                new BasedOn { Val = "Normal" },
                new StyleParagraphProperties(new SpacingBetweenLines { Before = "160", After = "80" }),
                new StyleRunProperties(new Bold(), new Color { Val = "2B579A" }, new FontSize { Val = "28" })
            ) { Type = StyleValues.Paragraph, StyleId = "Heading2" },
            new Style(
                new StyleName { Val = "heading 3" },
                new BasedOn { Val = "Normal" },
                new StyleParagraphProperties(new SpacingBetweenLines { Before = "80", After = "40" }),
                new StyleRunProperties(new Bold(), new Color { Val = "1F497D" }, new FontSize { Val = "24" })
            ) { Type = StyleValues.Paragraph, StyleId = "Heading3" },
            new Style(
                new StyleName { Val = "Title" },
                new BasedOn { Val = "Normal" },
                new StyleParagraphProperties(new SpacingBetweenLines { Before = "240", After = "240" }),
                new StyleRunProperties(new Bold(), new Color { Val = "1F497D" }, new FontSize { Val = "48" })
            ) { Type = StyleValues.Paragraph, StyleId = "Title" }
        );
    }

    private void AppendImage(MainDocumentPart mainPart, Body body, WordImageModel img, uint id)
    {
        if (img.ImageData == null || img.ImageData.Length == 0) return;
        string contentType = img.ContentType.Contains("jpeg") || img.ContentType.Contains("jpg") ? "image/jpeg" : "image/png";
        var imgPart = mainPart.AddImagePart(contentType);
        using (var stream = new MemoryStream(img.ImageData))
        {
            imgPart.FeedData(stream);
        }

        string relId = mainPart.GetIdOfPart(imgPart);
        body.AppendChild(new Paragraph(new Run(CreateDrawing(relId, img.WidthEmu, img.HeightEmu, id))));
    }

    private static void AppendShape(Body body, WordShapeModel shp, uint id)
    {
        var p = new Paragraph(
            new ParagraphProperties(new ParagraphBorders(new BottomBorder { Val = BorderValues.Single, Size = 6, Color = shp.OutlineColorHex.Replace("#", "") })),
            new Run(
                new RunProperties(new Color { Val = shp.TextColorHex.Replace("#", "") }, new FontSize { Val = ((int)(shp.FontSizePt * 2)).ToString() }),
                new Text(string.IsNullOrEmpty(shp.Text) ? $"[{shp.ShapeType}]" : shp.Text) { Space = SpaceProcessingModeValues.Preserve }
            )
        );
        body.AppendChild(p);
    }

    private static Drawing CreateDrawing(string relId, long cx, long cy, uint id)
    {
        return new Drawing(
            new DW.Inline(
                new DW.Extent { Cx = cx, Cy = cy },
                new DW.EffectExtent { LeftEdge = 0L, TopEdge = 0L, RightEdge = 0L, BottomEdge = 0L },
                new DW.DocProperties { Id = id, Name = $"Picture {id}" },
                new DW.NonVisualGraphicFrameDrawingProperties(new A.GraphicFrameLocks { NoChangeAspect = true }),
                new A.Graphic(
                    new A.GraphicData(
                        new PIC.Picture(
                            new PIC.NonVisualPictureProperties(
                                new PIC.NonVisualDrawingProperties { Id = id, Name = $"Image {id}" },
                                new PIC.NonVisualPictureDrawingProperties()
                            ),
                            new PIC.BlipFill(
                                new A.Blip { Embed = relId },
                                new A.Stretch(new A.FillRectangle())
                            ),
                            new PIC.ShapeProperties(
                                new A.Transform2D(
                                    new A.Offset { X = 0L, Y = 0L },
                                    new A.Extents { Cx = cx, Cy = cy }
                                ),
                                new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle }
                            )
                        )
                    ) { Uri = "http://schemas.openxmlformats.org/drawingml/2006/picture" }
                )
            )
        );
    }

    private static TextAlignmentKind ResolveAlignment(JustificationValues? val)
    {
        if (val == JustificationValues.Center) return TextAlignmentKind.Center;
        if (val == JustificationValues.Right) return TextAlignmentKind.Right;
        if (val == JustificationValues.Both) return TextAlignmentKind.Justify;
        return TextAlignmentKind.Left;
    }

    private static JustificationValues ConvertAlignment(TextAlignmentKind kind)
    {
        return kind switch
        {
            TextAlignmentKind.Center => JustificationValues.Center,
            TextAlignmentKind.Right => JustificationValues.Right,
            TextAlignmentKind.Justify => JustificationValues.Both,
            _ => JustificationValues.Left
        };
    }
}

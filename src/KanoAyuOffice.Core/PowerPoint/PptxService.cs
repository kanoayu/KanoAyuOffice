using System.IO;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using KanoAyuOffice.Core.Common;
using KanoAyuOffice.Core.Models;
using KanoAyuOffice.Core.VBA;
using A = DocumentFormat.OpenXml.Drawing;

namespace KanoAyuOffice.Core.PowerPoint;

public sealed class PptxService
{
    public PresentationModel LoadPresentation(string filePath)
    {
        var model = new PresentationModel();
        model.Slides.Clear();

        if (!File.Exists(filePath))
        {
            return model;
        }

        using var doc = PresentationDocument.Open(filePath, false);
        var presPart = doc.PresentationPart;
        if (presPart?.Presentation?.SlideIdList == null)
        {
            return model;
        }

        model.Title = Path.GetFileNameWithoutExtension(filePath);
        var sldSz = presPart.Presentation.SlideSize;
        if (sldSz?.Cx != null && sldSz.Cy != null)
        {
            model.SlideWidthPt = sldSz.Cx.Value / 12700.0;
            model.SlideHeightPt = sldSz.Cy.Value / 12700.0;
        }

        var palette = OfficeThemePalette.FromThemePart(presPart.SlideMasterParts?.FirstOrDefault()?.ThemePart);
        string defaultBgColor = "FFFFFF";
        var firstMaster = presPart.SlideMasterParts?.FirstOrDefault();
        if (firstMaster != null)
        {
            string? mBg = ExtractBackgroundColor(firstMaster.SlideMaster?.CommonSlideData?.Background, palette);
            if (!string.IsNullOrEmpty(mBg)) defaultBgColor = mBg;
        }

        foreach (var slideId in presPart.Presentation.SlideIdList.Elements<SlideId>())
        {
            string? relId = slideId.RelationshipId?.Value;
            if (string.IsNullOrEmpty(relId)) continue;

            var slidePart = (SlidePart)presPart.GetPartById(relId);
            var slideModel = ParseSlide(slidePart, palette);

            if (string.IsNullOrEmpty(slideModel.BackgroundColorHex) || slideModel.BackgroundColorHex == "FFFFFF")
            {
                string? layoutBg = ExtractBackgroundColor(slidePart.SlideLayoutPart?.SlideLayout?.CommonSlideData?.Background, palette);
                slideModel.BackgroundColorHex = !string.IsNullOrEmpty(layoutBg) ? layoutBg : defaultBgColor;
            }

            if (slidePart.NotesSlidePart?.NotesSlide != null)
            {
                string notesText = string.Join("\n", slidePart.NotesSlidePart.NotesSlide.Descendants<A.Paragraph>().Select(p => p.InnerText));
                if (!string.IsNullOrWhiteSpace(notesText))
                {
                    slideModel.Notes = notesText.Trim();
                }
            }

            model.Slides.Add(slideModel);
        }

        if (presPart.VbaProjectPart != null)
        {
            using var vbaStream = presPart.VbaProjectPart.GetStream();
            using var ms = new MemoryStream();
            vbaStream.CopyTo(ms);
            model.RawVbaProjectBytes = ms.ToArray();
            model.VbaModules = VbaProjectBinaryCodec.ExtractModules(model.RawVbaProjectBytes);
        }

        if (model.Slides.Count == 0)
        {
            model.Slides.Add(new SlideModel { Title = "スライド 1" });
        }

        return model;
    }

    public void SavePresentation(PresentationModel model, string filePath)
    {
        if (string.IsNullOrWhiteSpace(filePath))
        {
            return;
        }

        var docType = filePath.EndsWith(".potx", StringComparison.OrdinalIgnoreCase)
            ? PresentationDocumentType.Template
            : (filePath.EndsWith(".pptm", StringComparison.OrdinalIgnoreCase)
                ? PresentationDocumentType.MacroEnabledPresentation
                : PresentationDocumentType.Presentation);

        using var doc = PresentationDocument.Create(filePath, docType);
        var presPart = doc.AddPresentationPart();
        presPart.Presentation = new Presentation();

        var slideIdList = presPart.Presentation.AppendChild(new SlideIdList());
        presPart.Presentation.AppendChild(new SlideSize
        {
            Cx = (int)(model.SlideWidthPt * 12700),
            Cy = (int)(model.SlideHeightPt * 12700),
            Type = SlideSizeValues.Screen16x9
        });
        presPart.Presentation.AppendChild(new NotesSize { Cx = 6858000L, Cy = 9144000L });

        uint currentSlideId = 256;
        foreach (var slideModel in model.Slides)
        {
            var slidePart = presPart.AddNewPart<SlidePart>();
            slidePart.Slide = CreateSlideElement(slidePart, slideModel);

            if (!string.IsNullOrEmpty(slideModel.Notes))
            {
                var notesSlidePart = slidePart.AddNewPart<NotesSlidePart>();
                notesSlidePart.NotesSlide = new NotesSlide(
                    new CommonSlideData(
                        new ShapeTree(
                            new NonVisualGroupShapeProperties(
                                new NonVisualDrawingProperties { Id = 1U, Name = "" },
                                new NonVisualGroupShapeDrawingProperties(),
                                new ApplicationNonVisualDrawingProperties()
                            ),
                            new GroupShapeProperties(new A.TransformGroup()),
                            new Shape(
                                new NonVisualShapeProperties(
                                    new NonVisualDrawingProperties { Id = 2U, Name = "Notes Placeholder" },
                                    new NonVisualShapeDrawingProperties(new A.ShapeLocks { NoGrouping = true }),
                                    new ApplicationNonVisualDrawingProperties(new PlaceholderShape { Type = PlaceholderValues.Body })
                                ),
                                new ShapeProperties(),
                                new TextBody(
                                    new A.BodyProperties(),
                                    new A.ListStyle(),
                                    new A.Paragraph(new A.Run(new A.Text(slideModel.Notes)))
                                )
                            )
                        )
                    )
                );
            }

            string relId = presPart.GetIdOfPart(slidePart);
            slideIdList.AppendChild(new SlideId { Id = currentSlideId++, RelationshipId = relId });
        }

        if (docType == PresentationDocumentType.MacroEnabledPresentation)
        {
            byte[]? vbaBytes = model.RawVbaProjectBytes != null && model.RawVbaProjectBytes.Length > 0
                ? model.RawVbaProjectBytes
                : (model.VbaModules.Count > 0 ? VbaProjectBinaryCodec.BuildProjectBinary(model.VbaModules) : null);
            if (vbaBytes != null && vbaBytes.Length > 0)
            {
                var vbaPart = presPart.AddNewPart<VbaProjectPart>();
                using var ms = new MemoryStream(vbaBytes);
                vbaPart.FeedData(ms);
            }
        }

        presPart.Presentation.Save();
    }

    private static string? ExtractBackgroundColor(Background? bg, OfficeThemePalette palette)
    {
        var solid = bg?.BackgroundProperties?.GetFirstChild<A.SolidFill>();
        if (solid == null) return null;
        return ResolveDrawingFillHex(solid, palette);
    }

    private static string ResolveDrawingFillHex(A.SolidFill solidFill, OfficeThemePalette palette)
    {
        var srgb = solidFill.GetFirstChild<A.RgbColorModelHex>();
        if (srgb?.Val?.Value != null) return OfficeThemePalette.NormalizeRgbHex(srgb.Val.Value);

        var scheme = solidFill.GetFirstChild<A.SchemeColor>();
        if (scheme?.Val != null)
        {
            double lumMod = 1.0;
            double lumOff = 0.0;
            var lm = scheme.GetFirstChild<A.LuminanceModulation>()?.Val?.Value;
            var lo = scheme.GetFirstChild<A.LuminanceOffset>()?.Val?.Value;
            if (lm.HasValue) lumMod = lm.Value / 100000.0;
            if (lo.HasValue) lumOff = lo.Value / 100000.0;
            return palette.ResolveSchemeName(scheme.Val.Value.ToString(), lumMod, lumOff);
        }

        return string.Empty;
    }

    private SlideModel ParseSlide(SlidePart slidePart, OfficeThemePalette palette)
    {
        var slideModel = new SlideModel { Title = string.Empty };
        string? slideBg = ExtractBackgroundColor(slidePart.Slide?.CommonSlideData?.Background, palette);
        if (!string.IsNullOrEmpty(slideBg)) slideModel.BackgroundColorHex = slideBg;

        var trans = slidePart.Slide?.Transition;
        if (trans != null)
        {
            if (trans.GetFirstChild<FadeTransition>() != null) slideModel.Transition = SlideTransitionKind.Fade;
            else if (trans.GetFirstChild<PushTransition>() != null) slideModel.Transition = SlideTransitionKind.Push;
            else if (trans.GetFirstChild<WipeTransition>() != null) slideModel.Transition = SlideTransitionKind.Wipe;
            else if (trans.GetFirstChild<SplitTransition>() != null) slideModel.Transition = SlideTransitionKind.Split;
            else if (trans.GetFirstChild<ZoomTransition>() != null) slideModel.Transition = SlideTransitionKind.Zoom;
        }

        var shapeTree = slidePart.Slide?.CommonSlideData?.ShapeTree;
        if (shapeTree == null) return slideModel;

        ParseShapeTreeElements(shapeTree.Elements(), slidePart, palette, slideModel, 0, 0);
        if (string.IsNullOrWhiteSpace(slideModel.Title))
        {
            slideModel.Title = "スライド";
        }

        return slideModel;
    }

    private static void ParseShapeTreeElements(
        IEnumerable<OpenXmlElement> elements,
        SlidePart slidePart,
        OfficeThemePalette palette,
        SlideModel slideModel,
        double offsetX,
        double offsetY)
    {
        foreach (var element in elements)
        {
            if (element is GroupShape grp)
            {
                var xfrm = grp.GroupShapeProperties?.TransformGroup;
                double gx = offsetX + ((double)(xfrm?.Offset?.X?.Value ?? 0L) - (double)(xfrm?.ChildOffset?.X?.Value ?? 0L)) / 9525.0;
                double gy = offsetY + ((double)(xfrm?.Offset?.Y?.Value ?? 0L) - (double)(xfrm?.ChildOffset?.Y?.Value ?? 0L)) / 9525.0;
                ParseShapeTreeElements(grp.Elements(), slidePart, palette, slideModel, gx, gy);
                continue;
            }

            if (element is Picture pic)
            {
                var sm = ParsePicture(pic, slidePart, offsetX, offsetY);
                if (sm != null) slideModel.Shapes.Add(sm);
                continue;
            }

            if (element is GraphicFrame gf)
            {
                var tblShape = ParseTableGraphicFrame(gf, offsetX, offsetY);
                if (tblShape != null) slideModel.Shapes.Add(tblShape);
                continue;
            }

            if (element is Shape shape)
            {
                var sm = ParseShape(shape, slidePart, palette, offsetX, offsetY);
                if (string.IsNullOrEmpty(slideModel.Title) && !string.IsNullOrEmpty(sm.Text))
                {
                    slideModel.Title = sm.Text.Length > 20 ? sm.Text.Substring(0, 20) + "..." : sm.Text;
                }

                slideModel.Shapes.Add(sm);
            }
        }
    }

    private static SlideShapeModel? ParsePicture(Picture pic, SlidePart slidePart, double offsetX, double offsetY)
    {
        var sm = new SlideShapeModel { ShapeKind = ShapeKind.Rectangle, FillColorHex = "Transparent" };
        var blip = pic.BlipFill?.GetFirstChild<A.Blip>();
        if (blip?.Embed?.Value != null)
        {
            var imgPart = slidePart.GetPartById(blip.Embed.Value);
            using var stream = imgPart.GetStream();
            using var ms = new MemoryStream();
            stream.CopyTo(ms);
            sm.ImageData = ms.ToArray();
        }

        var xfrm = pic.ShapeProperties?.Transform2D;
        if (xfrm?.Offset != null)
        {
            sm.Left = offsetX + (double)(xfrm.Offset.X?.Value ?? 0L) / 9525.0;
            sm.Top = offsetY + (double)(xfrm.Offset.Y?.Value ?? 0L) / 9525.0;
        }

        if (xfrm?.Extents != null)
        {
            sm.Width = (double)(xfrm.Extents.Cx?.Value ?? 0L) / 9525.0;
            sm.Height = (double)(xfrm.Extents.Cy?.Value ?? 0L) / 9525.0;
        }

        return sm;
    }

    private static SlideShapeModel? ParseTableGraphicFrame(GraphicFrame gf, double offsetX, double offsetY)
    {
        var aTable = gf.Graphic?.GraphicData?.GetFirstChild<A.Table>();
        if (aTable == null) return null;

        var tblModel = new SlideTableModel();
        foreach (var row in aTable.Elements<A.TableRow>())
        {
            var rowList = new List<string>();
            foreach (var cell in row.Elements<A.TableCell>())
            {
                rowList.Add(cell.TextBody?.InnerText ?? string.Empty);
            }

            tblModel.Rows.Add(rowList);
        }

        tblModel.RowCount = tblModel.Rows.Count;
        tblModel.ColumnCount = tblModel.Rows.Count > 0 ? tblModel.Rows[0].Count : 0;

        var sm = new SlideShapeModel
        {
            ShapeKind = ShapeKind.Rectangle,
            Table = tblModel,
            FillColorHex = "FFFFFF",
            OutlineColorHex = "CBD5E1"
        };

        var xfrm = gf.Transform;
        if (xfrm?.Offset != null)
        {
            sm.Left = offsetX + (double)(xfrm.Offset.X?.Value ?? 0L) / 9525.0;
            sm.Top = offsetY + (double)(xfrm.Offset.Y?.Value ?? 0L) / 9525.0;
        }

        if (xfrm?.Extents != null)
        {
            sm.Width = (double)(xfrm.Extents.Cx?.Value ?? 3810000L) / 9525.0;
            sm.Height = (double)(xfrm.Extents.Cy?.Value ?? 1905000L) / 9525.0;
        }

        return sm;
    }

    private static SlideShapeModel ParseShape(Shape shape, SlidePart slidePart, OfficeThemePalette palette, double offsetX, double offsetY)
    {
        var sm = new SlideShapeModel();
        var preset = shape.ShapeProperties?.GetFirstChild<A.PresetGeometry>()?.Preset?.Value;
        bool isTextBoxFlag = shape.NonVisualShapeProperties?.NonVisualShapeDrawingProperties?.TextBox?.Value == true;
        var ph = shape.NonVisualShapeProperties?.ApplicationNonVisualDrawingProperties?.PlaceholderShape;

        if (isTextBoxFlag || ph != null || !preset.HasValue)
        {
            sm.ShapeKind = ShapeKind.TextBox;
            sm.FillColorHex = "Transparent";
            sm.TextColorHex = "000000";
            if (ph?.Type?.Value == PlaceholderValues.Title || ph?.Type?.Value == PlaceholderValues.CenteredTitle)
            {
                sm.FontSizePt = 36.0;
                sm.IsBold = true;
            }
            else if (ph?.Type?.Value == PlaceholderValues.SubTitle)
            {
                sm.FontSizePt = 22.0;
            }
            else if (ph != null)
            {
                sm.FontSizePt = 20.0;
            }
        }
        else
        {
            sm.ShapeKind = MapOpenXmlShapeKind(preset.Value);
        }

        var solidFillBg = shape.ShapeProperties?.GetFirstChild<A.SolidFill>();
        if (solidFillBg != null)
        {
            string bgHex = ResolveDrawingFillHex(solidFillBg, palette);
            if (!string.IsNullOrEmpty(bgHex)) sm.FillColorHex = bgHex;
        }
        else if (shape.ShapeProperties?.GetFirstChild<A.NoFill>() != null)
        {
            sm.FillColorHex = "Transparent";
        }

        var outline = shape.ShapeProperties?.GetFirstChild<A.Outline>();
        if (outline != null)
        {
            if (outline.Width != null) sm.OutlineWidthPt = outline.Width.Value / 12700.0;
            var outSolid = outline.GetFirstChild<A.SolidFill>();
            if (outSolid != null) sm.OutlineColorHex = ResolveDrawingFillHex(outSolid, palette);
        }

        var textBody = shape.TextBody;
        if (textBody != null)
        {
            var paraLines = new List<string>();
            foreach (var p in textBody.Elements<A.Paragraph>())
            {
                var sp = new SlideParagraphModel();
                var pAlign = p.ParagraphProperties?.Alignment?.Value;
                if (pAlign == A.TextAlignmentTypeValues.Center) sp.Alignment = TextAlignmentKind.Center;
                else if (pAlign == A.TextAlignmentTypeValues.Right) sp.Alignment = TextAlignmentKind.Right;
                else if (pAlign == A.TextAlignmentTypeValues.Justified) sp.Alignment = TextAlignmentKind.Justify;

                foreach (var run in p.Elements<A.Run>())
                {
                    var rPr = run.RunProperties;
                    string clr = sm.TextColorHex;
                    var rf = rPr?.GetFirstChild<A.SolidFill>();
                    if (rf != null)
                    {
                        string parsedClr = ResolveDrawingFillHex(rf, palette);
                        if (!string.IsNullOrEmpty(parsedClr)) clr = parsedClr;
                    }

                    double szPt = rPr?.FontSize != null && rPr.FontSize.Value > 0 ? rPr.FontSize.Value / 100.0 : sm.FontSizePt;
                    bool bold = rPr?.Bold?.Value ?? sm.IsBold;
                    bool italic = rPr?.Italic?.Value ?? false;
                    bool underline = rPr?.Underline?.Value != null && rPr.Underline.Value != A.TextUnderlineValues.None;

                    sp.Runs.Add(new SlideRunModel
                    {
                        Text = run.Text?.Text ?? string.Empty,
                        TextColorHex = clr,
                        FontSizePt = szPt,
                        IsBold = bold,
                        IsItalic = italic,
                        IsUnderline = underline
                    });
                }

                sm.Paragraphs.Add(sp);
                paraLines.Add(sp.FullText);
            }

            sm.Text = string.Join("\n", paraLines);
            var firstRun = sm.Paragraphs.SelectMany(p => p.Runs).FirstOrDefault();
            if (firstRun != null)
            {
                sm.TextColorHex = firstRun.TextColorHex;
                sm.FontSizePt = firstRun.FontSizePt;
                sm.IsBold = firstRun.IsBold;
                sm.IsItalic = firstRun.IsItalic;
                sm.IsUnderline = firstRun.IsUnderline;
                sm.Alignment = sm.Paragraphs[0].Alignment;
            }
        }

        var xfrm = shape.ShapeProperties?.Transform2D ?? ResolvePlaceholderTransform(slidePart, ph);
        if (xfrm != null)
        {
            if (xfrm.Rotation != null) sm.RotationDeg = xfrm.Rotation.Value / 60000.0;
            if (xfrm.Offset != null)
            {
                sm.Left = offsetX + (double)(xfrm.Offset.X?.Value ?? 0L) / 9525.0;
                sm.Top = offsetY + (double)(xfrm.Offset.Y?.Value ?? 0L) / 9525.0;
            }

            if (xfrm.Extents != null)
            {
                sm.Width = (double)(xfrm.Extents.Cx?.Value ?? 0L) / 9525.0;
                sm.Height = (double)(xfrm.Extents.Cy?.Value ?? 0L) / 9525.0;
            }
        }
        else if (ph != null)
        {
            ApplyDefaultPlaceholderBounds(sm, ph);
        }

        return sm;
    }

    private static A.Transform2D? ResolvePlaceholderTransform(SlidePart slidePart, PlaceholderShape? ph)
    {
        if (ph == null) return null;

        var layoutTree = slidePart.SlideLayoutPart?.SlideLayout?.CommonSlideData?.ShapeTree;
        var found = FindMatchingPlaceholderTransform(layoutTree, ph);
        if (found != null) return found;

        var masterTree = slidePart.SlideLayoutPart?.SlideMasterPart?.SlideMaster?.CommonSlideData?.ShapeTree;
        return FindMatchingPlaceholderTransform(masterTree, ph);
    }

    private static A.Transform2D? FindMatchingPlaceholderTransform(ShapeTree? tree, PlaceholderShape target)
    {
        if (tree == null) return null;

        foreach (Shape candidate in tree.Elements<Shape>())
        {
            var cPh = candidate.NonVisualShapeProperties?.ApplicationNonVisualDrawingProperties?.PlaceholderShape;
            if (cPh == null) continue;

            bool idxMatch = target.Index != null && cPh.Index != null && target.Index.Value == cPh.Index.Value;
            bool typeMatch = target.Type != null && cPh.Type != null && target.Type.Value == cPh.Type.Value;
            if ((idxMatch || typeMatch) && candidate.ShapeProperties?.Transform2D != null)
            {
                return candidate.ShapeProperties.Transform2D;
            }
        }

        return null;
    }

    private static void ApplyDefaultPlaceholderBounds(SlideShapeModel sm, PlaceholderShape ph)
    {
        if (ph.Type?.Value == PlaceholderValues.Title || ph.Type?.Value == PlaceholderValues.CenteredTitle)
        {
            sm.Left = 60;
            sm.Top = 40;
            sm.Width = 840;
            sm.Height = 90;
            sm.FontSizePt = Math.Max(sm.FontSizePt, 32);
            sm.IsBold = true;
            return;
        }

        sm.Left = 60;
        sm.Top = 150;
        sm.Width = 840;
        sm.Height = 320;
    }

    private Slide CreateSlideElement(SlidePart slidePart, SlideModel slideModel)
    {
        var slide = new Slide();
        var cSld = slide.AppendChild(new CommonSlideData());

        if (!string.IsNullOrEmpty(slideModel.BackgroundColorHex) &&
            !slideModel.BackgroundColorHex.Equals("FFFFFF", StringComparison.OrdinalIgnoreCase))
        {
            cSld.AppendChild(new Background(
                new BackgroundProperties(
                    new A.SolidFill(new A.RgbColorModelHex { Val = slideModel.BackgroundColorHex.Replace("#", "") }))));
        }

        var spTree = cSld.AppendChild(new ShapeTree());
        spTree.AppendChild(new NonVisualGroupShapeProperties(
            new NonVisualDrawingProperties { Id = 1U, Name = "" },
            new NonVisualGroupShapeDrawingProperties(),
            new ApplicationNonVisualDrawingProperties()));

        spTree.AppendChild(new GroupShapeProperties(
            new A.TransformGroup(
                new A.Offset { X = 0L, Y = 0L },
                new A.Extents { Cx = 0L, Cy = 0L },
                new A.ChildOffset { X = 0L, Y = 0L },
                new A.ChildExtents { Cx = 0L, Cy = 0L })));

        uint shapeId = 2;
        foreach (var shapeModel in slideModel.Shapes)
        {
            if (shapeModel.ImageData != null && shapeModel.ImageData.Length > 0)
            {
                spTree.AppendChild(CreatePictureElement(slidePart, shapeModel, shapeId++));
            }
            else if (shapeModel.Table != null)
            {
                spTree.AppendChild(CreateTableGraphicFrame(shapeModel, shapeId++));
            }
            else
            {
                spTree.AppendChild(CreateShapeElement(shapeModel, shapeId++));
            }
        }

        if (slideModel.Transition != SlideTransitionKind.None)
        {
            var trans = new Transition();
            switch (slideModel.Transition)
            {
                case SlideTransitionKind.Fade: trans.AppendChild(new FadeTransition()); break;
                case SlideTransitionKind.Push: trans.AppendChild(new PushTransition()); break;
                case SlideTransitionKind.Wipe: trans.AppendChild(new WipeTransition()); break;
                case SlideTransitionKind.Split: trans.AppendChild(new SplitTransition()); break;
                case SlideTransitionKind.Zoom: trans.AppendChild(new ZoomTransition()); break;
            }

            slide.AppendChild(trans);
        }

        return slide;
    }

    private static Picture CreatePictureElement(SlidePart slidePart, SlideShapeModel model, uint id)
    {
        var imgPart = slidePart.AddImagePart(ImagePartType.Png);
        using (var ms = new MemoryStream(model.ImageData!))
        {
            imgPart.FeedData(ms);
        }

        string relId = slidePart.GetIdOfPart(imgPart);
        return new Picture(
            new NonVisualPictureProperties(
                new NonVisualDrawingProperties { Id = id, Name = $"Picture {id}" },
                new NonVisualPictureDrawingProperties(new A.PictureLocks { NoChangeAspect = true }),
                new ApplicationNonVisualDrawingProperties()),
            new BlipFill(new A.Blip { Embed = relId }, new A.Stretch(new A.FillRectangle())),
            new ShapeProperties(
                new A.Transform2D(
                    new A.Offset { X = (long)(model.Left * 9525.0), Y = (long)(model.Top * 9525.0) },
                    new A.Extents { Cx = (long)(model.Width * 9525.0), Cy = (long)(model.Height * 9525.0) }),
                new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle }));
    }

    private static GraphicFrame CreateTableGraphicFrame(SlideShapeModel model, uint id)
    {
        var tbl = model.Table!;
        var aTable = new A.Table();
        var grid = new A.TableGrid();
        long colW = (long)(model.Width / Math.Max(1, tbl.ColumnCount) * 9525.0);
        for (int c = 0; c < tbl.ColumnCount; c++) grid.AppendChild(new A.GridColumn { Width = colW });
        aTable.AppendChild(grid);

        long rowH = (long)(model.Height / Math.Max(1, tbl.RowCount) * 9525.0);
        foreach (var row in tbl.Rows)
        {
            var tr = new A.TableRow { Height = rowH };
            foreach (string cellText in row)
            {
                tr.AppendChild(new A.TableCell(
                    new A.TextBody(new A.BodyProperties(), new A.ListStyle(), new A.Paragraph(new A.Run(new A.Text(cellText)))),
                    new A.TableCellProperties()));
            }

            aTable.AppendChild(tr);
        }

        return new GraphicFrame(
            new NonVisualGraphicFrameProperties(
                new NonVisualDrawingProperties { Id = id, Name = $"Table {id}" },
                new NonVisualGraphicFrameDrawingProperties(),
                new ApplicationNonVisualDrawingProperties()),
            new Transform(
                new A.Offset { X = (long)(model.Left * 9525.0), Y = (long)(model.Top * 9525.0) },
                new A.Extents { Cx = (long)(model.Width * 9525.0), Cy = (long)(model.Height * 9525.0) }),
            new A.Graphic(new A.GraphicData(aTable) { Uri = "http://schemas.openxmlformats.org/drawingml/2006/table" }));
    }

    private Shape CreateShapeElement(SlideShapeModel model, uint id)
    {
        var shape = new Shape();
        shape.AppendChild(new NonVisualShapeProperties(
            new NonVisualDrawingProperties { Id = id, Name = $"Shape {id}" },
            new NonVisualShapeDrawingProperties(new A.ShapeLocks { NoGrouping = true }) { TextBox = model.ShapeKind == ShapeKind.TextBox },
            new ApplicationNonVisualDrawingProperties()));

        var spPr = shape.AppendChild(new ShapeProperties(
            new A.Transform2D(
                new A.Offset { X = (long)(model.Left * 9525.0), Y = (long)(model.Top * 9525.0) },
                new A.Extents { Cx = (long)(model.Width * 9525.0), Cy = (long)(model.Height * 9525.0) })
            {
                Rotation = model.RotationDeg != 0 ? (int)(model.RotationDeg * 60000) : null
            },
            new A.PresetGeometry(new A.AdjustValueList()) { Preset = ConvertShapeType(model.ShapeKind) }));

        if (model.FillColorHex != "Transparent" && !string.IsNullOrEmpty(model.FillColorHex))
        {
            spPr.AppendChild(new A.SolidFill(new A.RgbColorModelHex { Val = model.FillColorHex.Replace("#", "") }));
        }
        else
        {
            spPr.AppendChild(new A.NoFill());
        }

        if (!string.IsNullOrEmpty(model.OutlineColorHex))
        {
            spPr.AppendChild(new A.Outline(new A.SolidFill(new A.RgbColorModelHex { Val = model.OutlineColorHex.Replace("#", "") }))
            {
                Width = (int)(model.OutlineWidthPt * 12700)
            });
        }

        var textBody = shape.AppendChild(new TextBody(new A.BodyProperties(), new A.ListStyle()));
        if (model.Paragraphs.Count > 0)
        {
            foreach (var p in model.Paragraphs)
            {
                var ap = new A.Paragraph(new A.ParagraphProperties { Alignment = ConvertAlignment(p.Alignment) });
                foreach (var r in p.Runs)
                {
                    var rPr = new A.RunProperties
                    {
                        Language = "ja-JP",
                        FontSize = (int)(r.FontSizePt * 100),
                        Bold = r.IsBold,
                        Italic = r.IsItalic
                    };
                    if (!string.IsNullOrEmpty(r.TextColorHex))
                    {
                        rPr.AppendChild(new A.SolidFill(new A.RgbColorModelHex { Val = r.TextColorHex.Replace("#", "") }));
                    }

                    ap.AppendChild(new A.Run(rPr, new A.Text(r.Text)));
                }

                textBody.AppendChild(ap);
            }
        }
        else
        {
            var rPr = new A.RunProperties
            {
                Language = "ja-JP",
                FontSize = (int)(model.FontSizePt * 100),
                Bold = model.IsBold,
                Italic = model.IsItalic,
                Underline = model.IsUnderline ? A.TextUnderlineValues.Single : null
            };
            if (!string.IsNullOrEmpty(model.TextColorHex))
            {
                rPr.AppendChild(new A.SolidFill(new A.RgbColorModelHex { Val = model.TextColorHex.Replace("#", "") }));
            }

            textBody.AppendChild(new A.Paragraph(
                new A.ParagraphProperties { Alignment = ConvertAlignment(model.Alignment) },
                new A.Run(rPr, new A.Text(model.Text ?? string.Empty))));
        }

        return shape;
    }

    private static A.TextAlignmentTypeValues ConvertAlignment(TextAlignmentKind kind)
    {
        return kind switch
        {
            TextAlignmentKind.Center => A.TextAlignmentTypeValues.Center,
            TextAlignmentKind.Right => A.TextAlignmentTypeValues.Right,
            TextAlignmentKind.Justify => A.TextAlignmentTypeValues.Justified,
            _ => A.TextAlignmentTypeValues.Left
        };
    }

    private static ShapeKind MapOpenXmlShapeKind(A.ShapeTypeValues preset)
    {
        if (preset == A.ShapeTypeValues.RoundRectangle) return ShapeKind.RoundedRectangle;
        if (preset == A.ShapeTypeValues.Ellipse) return ShapeKind.Ellipse;
        if (preset == A.ShapeTypeValues.RightArrow) return ShapeKind.RightArrow;
        if (preset == A.ShapeTypeValues.LeftArrow) return ShapeKind.LeftArrow;
        if (preset == A.ShapeTypeValues.UpArrow) return ShapeKind.UpArrow;
        if (preset == A.ShapeTypeValues.DownArrow) return ShapeKind.DownArrow;
        if (preset == A.ShapeTypeValues.Triangle) return ShapeKind.Triangle;
        if (preset == A.ShapeTypeValues.Diamond) return ShapeKind.Diamond;
        if (preset == A.ShapeTypeValues.Pentagon) return ShapeKind.Pentagon;
        if (preset == A.ShapeTypeValues.Hexagon) return ShapeKind.Hexagon;
        if (preset == A.ShapeTypeValues.Star5) return ShapeKind.Star5;
        if (preset == A.ShapeTypeValues.Line) return ShapeKind.Line;
        if (preset == A.ShapeTypeValues.WedgeRoundRectangleCallout) return ShapeKind.Callout;
        return ShapeKind.Rectangle;
    }

    private static A.ShapeTypeValues ConvertShapeType(ShapeKind kind)
    {
        return kind switch
        {
            ShapeKind.RoundedRectangle => A.ShapeTypeValues.RoundRectangle,
            ShapeKind.Ellipse => A.ShapeTypeValues.Ellipse,
            ShapeKind.RightArrow => A.ShapeTypeValues.RightArrow,
            ShapeKind.LeftArrow => A.ShapeTypeValues.LeftArrow,
            ShapeKind.UpArrow => A.ShapeTypeValues.UpArrow,
            ShapeKind.DownArrow => A.ShapeTypeValues.DownArrow,
            ShapeKind.Triangle => A.ShapeTypeValues.Triangle,
            ShapeKind.Diamond => A.ShapeTypeValues.Diamond,
            ShapeKind.Pentagon => A.ShapeTypeValues.Pentagon,
            ShapeKind.Hexagon => A.ShapeTypeValues.Hexagon,
            ShapeKind.Star5 => A.ShapeTypeValues.Star5,
            ShapeKind.Line => A.ShapeTypeValues.Line,
            ShapeKind.Callout => A.ShapeTypeValues.WedgeRoundRectangleCallout,
            _ => A.ShapeTypeValues.Rectangle
        };
    }
}

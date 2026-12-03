using System.IO;
using System.Text;
using KanoAyuOffice.Core.Common;
using KanoAyuOffice.Core.Models;

namespace KanoAyuOffice.Core.PowerPoint;

public sealed class PptBinaryService
{
    private const ushort RtDocument = 1000;
    private const ushort RtDocumentAtom = 1001;
    private const ushort RtSlide = 1006;
    private const ushort RtNotes = 1008;
    private const ushort RtPPDrawing = 1036;
    private const ushort RtTextHeaderAtom = 3999;
    private const ushort RtTextCharsAtom = 4000;
    private const ushort RtTextBytesAtom = 4008;
    private const ushort RtEscherDgContainer = 0xF002;
    private const ushort RtEscherSpgrContainer = 0xF003;
    private const ushort RtEscherSpContainer = 0xF004;
    private const ushort RtEscherSp = 0xF00A;
    private const ushort RtEscherOpt = 0xF00B;
    private const ushort RtEscherClientAnchor = 0xF010;
    private const ushort RtEscherClientTextbox = 0xF00D;

    public PresentationModel LoadPresentation(string filePath)
    {
        var model = new PresentationModel();
        model.Slides.Clear();

        if (!File.Exists(filePath))
        {
            return model;
        }

        byte[] raw = File.ReadAllBytes(filePath);
        if (!Ole2CompoundFile.IsOle2Header(raw))
        {
            return model;
        }

        var ole = Ole2CompoundFile.Open(raw);
        model.Title = Path.GetFileNameWithoutExtension(filePath);

        var sum = OlePropertySetHelper.ReadSummaryInfo(ole.GetStream("SummaryInformation") ?? ole.GetStream("\x05SummaryInformation"));
        if (!string.IsNullOrWhiteSpace(sum.Title)) model.Title = sum.Title;

        byte[]? pptDoc = ole.GetStream("PowerPoint Document");
        if (pptDoc == null || pptDoc.Length < 8)
        {
            model.Slides.Add(new SlideModel { Title = "スライド 1" });
            return model;
        }

        var notesTexts = new List<string>();
        ParseContainer(pptDoc, 0, pptDoc.Length, model, notesTexts);

        for (int i = 0; i < model.Slides.Count && i < notesTexts.Count; i++)
        {
            model.Slides[i].Notes = notesTexts[i];
        }

        if (model.Slides.Count == 0)
        {
            model.Slides.Add(new SlideModel { Title = "スライド 1" });
        }

        return model;
    }

    public void SavePresentation(PresentationModel model, string filePath)
    {
        using var docMs = new MemoryStream();

        byte[] docAtom = new byte[40];
        BitConverter.GetBytes((int)(model.SlideWidthPt * 8)).CopyTo(docAtom, 0);
        BitConverter.GetBytes((int)(model.SlideHeightPt * 8)).CopyTo(docAtom, 4);
        byte[] docAtomRec = WrapRecord(0, 0, RtDocumentAtom, docAtom);

        var childrenMs = new MemoryStream();
        childrenMs.Write(docAtomRec, 0, docAtomRec.Length);

        foreach (var slide in model.Slides)
        {
            byte[] slideRec = BuildSlideRecord(slide);
            childrenMs.Write(slideRec, 0, slideRec.Length);

            if (!string.IsNullOrEmpty(slide.Notes))
            {
                byte[] notesRec = BuildNotesRecord(slide.Notes);
                childrenMs.Write(notesRec, 0, notesRec.Length);
            }
        }

        byte[] docContainer = WrapRecord(0x0F, 0, RtDocument, childrenMs.ToArray());
        docMs.Write(docContainer, 0, docContainer.Length);

        var ole = new Ole2CompoundFile();
        ole.SetStream("PowerPoint Document", docMs.ToArray());
        ole.SetStream("SummaryInformation", OlePropertySetHelper.BuildSummaryInfo(model.Title));
        ole.Save(filePath);
    }

    private static void ParseContainer(byte[] data, int start, int end, PresentationModel model, List<string> notesTexts)
    {
        int pos = start;
        while (pos + 8 <= end)
        {
            ushort verInst = BitConverter.ToUInt16(data, pos);
            ushort recVer = (ushort)(verInst & 0x0F);
            ushort recInst = (ushort)(verInst >> 4);
            ushort recType = BitConverter.ToUInt16(data, pos + 2);
            uint recLen = BitConverter.ToUInt32(data, pos + 4);
            pos += 8;

            int recEnd = (int)Math.Min(end, (long)pos + recLen);
            if (recType == RtDocumentAtom && pos + 8 <= recEnd)
            {
                int wMaster = BitConverter.ToInt32(data, pos);
                int hMaster = BitConverter.ToInt32(data, pos + 4);
                if (wMaster > 0 && hMaster > 0)
                {
                    model.SlideWidthPt = wMaster / 8.0;
                    model.SlideHeightPt = hMaster / 8.0;
                }
            }
            else if (recType == RtSlide)
            {
                var slide = new SlideModel { Title = $"スライド {model.Slides.Count + 1}" };
                ParseSlideContainer(data, pos, recEnd, slide, model.SlideWidthPt, model.SlideHeightPt);
                if (slide.Shapes.Count > 0 && !string.IsNullOrWhiteSpace(slide.Shapes[0].Text))
                {
                    string t = slide.Shapes[0].Text.Trim();
                    slide.Title = t.Length > 20 ? t.Substring(0, 20) + "..." : t;
                }

                model.Slides.Add(slide);
            }
            else if (recType == RtNotes)
            {
                var sb = new StringBuilder();
                ExtractAllTextsInRange(data, pos, recEnd, sb);
                notesTexts.Add(sb.ToString().Trim());
            }
            else if (recVer == 0x0F)
            {
                ParseContainer(data, pos, recEnd, model, notesTexts);
            }

            pos = recEnd;
        }
    }

    private static void ParseSlideContainer(byte[] data, int start, int end, SlideModel slide, double slideWpt, double slideHpt)
    {
        int pos = start;
        while (pos + 8 <= end)
        {
            ushort verInst = BitConverter.ToUInt16(data, pos);
            ushort recVer = (ushort)(verInst & 0x0F);
            ushort recType = BitConverter.ToUInt16(data, pos + 2);
            uint recLen = BitConverter.ToUInt32(data, pos + 4);
            pos += 8;
            int recEnd = (int)Math.Min(end, (long)pos + recLen);

            if (recType == RtPPDrawing || recType == RtEscherDgContainer || recType == RtEscherSpgrContainer)
            {
                ParseSlideContainer(data, pos, recEnd, slide, slideWpt, slideHpt);
            }
            else if (recType == RtEscherSpContainer)
            {
                var sm = ParseEscherShape(data, pos, recEnd, slideWpt, slideHpt);
                if (sm != null) slide.Shapes.Add(sm);
            }
            else if (recVer == 0x0F)
            {
                ParseSlideContainer(data, pos, recEnd, slide, slideWpt, slideHpt);
            }

            pos = recEnd;
        }
    }

    private static SlideShapeModel? ParseEscherShape(byte[] data, int start, int end, double slideWpt, double slideHpt)
    {
        var sm = new SlideShapeModel { ShapeKind = ShapeKind.TextBox, FillColorHex = "Transparent", TextColorHex = "000000" };
        bool hasTextbox = false;
        bool hasAnchor = false;
        var textSb = new StringBuilder();

        int pos = start;
        while (pos + 8 <= end)
        {
            ushort verInst = BitConverter.ToUInt16(data, pos);
            ushort recInst = (ushort)(verInst >> 4);
            ushort recType = BitConverter.ToUInt16(data, pos + 2);
            uint recLen = BitConverter.ToUInt32(data, pos + 4);
            pos += 8;
            int recEnd = (int)Math.Min(end, (long)pos + recLen);

            if (recType == RtEscherSp)
            {
                if (recInst == 2) sm.ShapeKind = ShapeKind.Ellipse;
                else if (recInst == 1 || recInst == 202) sm.ShapeKind = ShapeKind.TextBox;
            }
            else if (recType == RtEscherOpt)
            {
                ParseEscherOpt(data, pos, recEnd, recInst, sm);
            }
            else if (recType == RtEscherClientAnchor && recEnd - pos >= 8)
            {
                hasAnchor = true;
                short top = BitConverter.ToInt16(data, pos);
                short left = BitConverter.ToInt16(data, pos + 2);
                short right = BitConverter.ToInt16(data, pos + 4);
                short bottom = BitConverter.ToInt16(data, pos + 6);
                double scaleX = 960.0 / Math.Max(1.0, slideWpt * 8.0);
                double scaleY = 540.0 / Math.Max(1.0, slideHpt * 8.0);
                sm.Left = Math.Max(0, left * scaleX);
                sm.Top = Math.Max(0, top * scaleY);
                sm.Width = Math.Max(40, (right - left) * scaleX);
                sm.Height = Math.Max(30, (bottom - top) * scaleY);
            }
            else if (recType == RtEscherClientTextbox)
            {
                hasTextbox = true;
                ExtractAllTextsInRange(data, pos, recEnd, textSb);
            }

            pos = recEnd;
        }

        sm.Text = textSb.ToString().Trim();
        if (!hasTextbox && !hasAnchor) return null;
        if (string.IsNullOrEmpty(sm.Text) && sm.FillColorHex == "Transparent") return null;
        return sm;
    }

    private static void ParseEscherOpt(byte[] data, int pos, int end, ushort count, SlideShapeModel sm)
    {
        for (int i = 0; i < count && pos + 6 <= end; i++)
        {
            ushort propId = BitConverter.ToUInt16(data, pos);
            uint propVal = BitConverter.ToUInt32(data, pos + 2);
            pos += 6;
            if ((propId & 0x3FFF) == 385) // fillColor
            {
                sm.FillColorHex = $"{(propVal & 0xFF):X2}{((propVal >> 8) & 0xFF):X2}{((propVal >> 16) & 0xFF):X2}";
            }
        }
    }

    private static void ExtractAllTextsInRange(byte[] data, int start, int end, StringBuilder sb)
    {
        int pos = start;
        while (pos + 8 <= end)
        {
            ushort recType = BitConverter.ToUInt16(data, pos + 2);
            uint recLen = BitConverter.ToUInt32(data, pos + 4);
            pos += 8;
            int recEnd = (int)Math.Min(end, (long)pos + recLen);

            if (recType == RtTextCharsAtom && recEnd > pos)
            {
                string t = Encoding.Unicode.GetString(data, pos, recEnd - pos).Replace('\r', '\n');
                if (sb.Length > 0) sb.AppendLine();
                sb.Append(t);
            }
            else if (recType == RtTextBytesAtom && recEnd > pos)
            {
                string t = EncodingInit.GetCp932().GetString(data, pos, recEnd - pos).Replace('\r', '\n');
                if (sb.Length > 0) sb.AppendLine();
                sb.Append(t);
            }

            pos = recEnd;
        }
    }

    private static byte[] BuildSlideRecord(SlideModel slide)
    {
        var shapesMs = new MemoryStream();
        foreach (var sh in slide.Shapes)
        {
            byte[] spRec = BuildEscherShapeRecord(sh);
            shapesMs.Write(spRec, 0, spRec.Length);
        }

        byte[] spgr = WrapRecord(0x0F, 0, RtEscherSpgrContainer, shapesMs.ToArray());
        byte[] dg = WrapRecord(0x0F, 0, RtEscherDgContainer, spgr);
        byte[] ppDraw = WrapRecord(0x0F, 0, RtPPDrawing, dg);
        return WrapRecord(0x0F, 0, RtSlide, ppDraw);
    }

    private static byte[] BuildNotesRecord(string notes)
    {
        byte[] txtBytes = Encoding.Unicode.GetBytes(notes);
        byte[] txtRec = WrapRecord(0, 0, RtTextCharsAtom, txtBytes);
        return WrapRecord(0x0F, 0, RtNotes, txtRec);
    }

    private static byte[] BuildEscherShapeRecord(SlideShapeModel sh)
    {
        using var ms = new MemoryStream();

        byte[] spPayload = new byte[8];
        BitConverter.GetBytes((uint)1025).CopyTo(spPayload, 0);
        BitConverter.GetBytes((uint)0xA00).CopyTo(spPayload, 4);
        ushort shapeTypeInst = sh.ShapeKind == ShapeKind.Ellipse ? (ushort)2 : (ushort)202;
        byte[] spRec = WrapRecord(0x02, shapeTypeInst, RtEscherSp, spPayload);
        ms.Write(spRec, 0, spRec.Length);

        byte[] anchor = new byte[8];
        double scale = 720.0 * 8.0 / 960.0;
        BitConverter.GetBytes((short)(sh.Top * scale)).CopyTo(anchor, 0);
        BitConverter.GetBytes((short)(sh.Left * scale)).CopyTo(anchor, 2);
        BitConverter.GetBytes((short)((sh.Left + sh.Width) * scale)).CopyTo(anchor, 4);
        BitConverter.GetBytes((short)((sh.Top + sh.Height) * scale)).CopyTo(anchor, 6);
        byte[] anchorRec = WrapRecord(0, 0, RtEscherClientAnchor, anchor);
        ms.Write(anchorRec, 0, anchorRec.Length);

        if (!string.IsNullOrEmpty(sh.Text))
        {
            byte[] hdr = WrapRecord(0, 0, RtTextHeaderAtom, BitConverter.GetBytes((uint)0));
            byte[] txt = WrapRecord(0, 0, RtTextCharsAtom, Encoding.Unicode.GetBytes(sh.Text));
            byte[] combined = new byte[hdr.Length + txt.Length];
            Buffer.BlockCopy(hdr, 0, combined, 0, hdr.Length);
            Buffer.BlockCopy(txt, 0, combined, hdr.Length, txt.Length);
            byte[] tbRec = WrapRecord(0x0F, 0, RtEscherClientTextbox, combined);
            ms.Write(tbRec, 0, tbRec.Length);
        }

        return WrapRecord(0x0F, 0, RtEscherSpContainer, ms.ToArray());
    }

    private static byte[] WrapRecord(ushort recVer, ushort recInst, ushort recType, byte[] payload)
    {
        var result = new byte[8 + payload.Length];
        ushort verInst = (ushort)((recVer & 0x0F) | (recInst << 4));
        BitConverter.GetBytes(verInst).CopyTo(result, 0);
        BitConverter.GetBytes(recType).CopyTo(result, 2);
        BitConverter.GetBytes((uint)payload.Length).CopyTo(result, 4);
        Buffer.BlockCopy(payload, 0, result, 8, payload.Length);
        return result;
    }
}

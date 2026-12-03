using System.IO;
using System.Text;
using KanoAyuOffice.Core.Common;
using KanoAyuOffice.Core.Models;

namespace KanoAyuOffice.Core.Word;

public sealed class DocBinaryService
{
    private sealed record PieceEntry(int CpStart, int CpEnd, uint Fc, bool IsCompressed);

    private sealed class CharFormatSpan
    {
        public int FcStart { get; set; }
        public int FcEnd { get; set; }
        public bool Bold { get; set; }
        public bool Italic { get; set; }
        public bool Underline { get; set; }
        public bool Strike { get; set; }
        public double FontSizePt { get; set; } = 11.0;
        public string ColorHex { get; set; } = "000000";
    }

    private sealed class ParaFormatSpan
    {
        public int FcStart { get; set; }
        public int FcEnd { get; set; }
        public TextAlignmentKind Alignment { get; set; } = TextAlignmentKind.Left;
    }

    public WordDocumentModel LoadDocument(string filePath)
    {
        if (!File.Exists(filePath))
        {
            return new WordDocumentModel();
        }

        byte[] raw = File.ReadAllBytes(filePath);
        if (raw.Length >= 5 && Encoding.ASCII.GetString(raw, 0, 5) == "{\\rtf")
        {
            return new RtfService().LoadDocument(filePath);
        }

        if (raw.Length >= 2 && raw[0] == 'P' && raw[1] == 'K')
        {
            return new DocxService().LoadDocument(filePath);
        }

        if (!Ole2CompoundFile.IsOle2Header(raw))
        {
            return new WordDocumentModel { Title = Path.GetFileNameWithoutExtension(filePath) };
        }

        var ole = Ole2CompoundFile.Open(raw);
        byte[]? wordDoc = ole.GetStream("WordDocument");
        if (wordDoc == null || wordDoc.Length < 512)
        {
            return new WordDocumentModel { Title = Path.GetFileNameWithoutExtension(filePath) };
        }

        var model = new WordDocumentModel { Title = Path.GetFileNameWithoutExtension(filePath) };
        var sum = OlePropertySetHelper.ReadSummaryInfo(ole.GetStream("SummaryInformation") ?? ole.GetStream("\x05SummaryInformation"));
        if (!string.IsNullOrWhiteSpace(sum.Title)) model.Title = sum.Title;
        if (!string.IsNullOrWhiteSpace(sum.Author)) model.Author = sum.Author;

        ushort flags1 = BitConverter.ToUInt16(wordDoc, 0x0A);
        bool use1Table = (flags1 & 0x0200) != 0;
        byte[]? tableStream = ole.GetStream(use1Table ? "1Table" : "0Table") ?? ole.GetStream("1Table") ?? ole.GetStream("0Table");

        int ccpText = wordDoc.Length >= 0x50 ? BitConverter.ToInt32(wordDoc, 0x4C) : 0;
        var pieces = new List<PieceEntry>();
        var chpSpans = new List<CharFormatSpan>();
        var papSpans = new List<ParaFormatSpan>();

        if (tableStream != null && wordDoc.Length >= 0x1AC)
        {
            uint fcClx = BitConverter.ToUInt32(wordDoc, 0x01A2);
            uint lcbClx = BitConverter.ToUInt32(wordDoc, 0x01A6);
            if (lcbClx > 0 && fcClx + lcbClx <= tableStream.Length)
            {
                pieces = ParseClxPieces(tableStream, (int)fcClx, (int)lcbClx);
            }

            if (wordDoc.Length >= 0x0108)
            {
                uint fcPlcfbteChpx = BitConverter.ToUInt32(wordDoc, 0x0FA);
                uint lcbPlcfbteChpx = BitConverter.ToUInt32(wordDoc, 0x0FE);
                if (lcbPlcfbteChpx > 0 && fcPlcfbteChpx + lcbPlcfbteChpx <= tableStream.Length)
                {
                    chpSpans = ParseChpFkps(wordDoc, tableStream, (int)fcPlcfbteChpx, (int)lcbPlcfbteChpx);
                }

                uint fcPlcfbtePapx = BitConverter.ToUInt32(wordDoc, 0x102);
                uint lcbPlcfbtePapx = BitConverter.ToUInt32(wordDoc, 0x106);
                if (lcbPlcfbtePapx > 0 && fcPlcfbtePapx + lcbPlcfbtePapx <= tableStream.Length)
                {
                    papSpans = ParsePapFkps(wordDoc, tableStream, (int)fcPlcfbtePapx, (int)lcbPlcfbtePapx);
                }
            }
        }

        if (pieces.Count == 0)
        {
            ReadFallbackPlainDoc(wordDoc, ccpText, model);
            return model;
        }

        BuildDocumentFromPieces(wordDoc, pieces, ccpText, chpSpans, papSpans, model);
        ExtractImagesFromDataStream(ole.GetStream("Data"), model);
        return model;
    }

    public void SaveDocument(WordDocumentModel model, string filePath)
    {
        var blocks = model.Blocks.Count > 0
            ? model.Blocks
            : model.Paragraphs.Cast<IWordBlockModel>().Concat(model.Tables).ToList();

        var fullTextSb = new StringBuilder();
        var chpRuns = new List<(int FcStart, int FcEnd, WordRunModel Run)>();
        var papEntries = new List<(int FcStart, int FcEnd, TextAlignmentKind Align)>();

        const uint textStartFc = 0x0800; // 2048 bytes header/FIB
        int curFc = (int)textStartFc;

        void AppendParaToBinary(WordParagraphModel p, bool endsWithCellMark)
        {
            int pFcStart = curFc;
            foreach (var r in p.Runs)
            {
                string txt = r.IsTab ? "\t" : (r.IsLineBreak ? "\v" : r.Text);
                if (string.IsNullOrEmpty(txt)) continue;
                int rFcStart = curFc;
                fullTextSb.Append(txt);
                curFc += txt.Length * 2;
                chpRuns.Add((rFcStart, curFc, r));
            }

            char term = endsWithCellMark ? '\u0007' : '\r';
            fullTextSb.Append(term);
            curFc += 2;
            papEntries.Add((pFcStart, curFc, p.Alignment));
        }

        foreach (var block in blocks)
        {
            if (block is WordParagraphModel p)
            {
                AppendParaToBinary(p, false);
            }
            else if (block is WordTableModel tbl)
            {
                foreach (var row in tbl.Rows)
                {
                    foreach (var cell in row)
                    {
                        var cellPara = cell.Paragraphs.FirstOrDefault() ?? new WordParagraphModel
                        {
                            Runs = { new WordRunModel { Text = cell.Text, IsBold = cell.IsBold } }
                        };
                        AppendParaToBinary(cellPara, true);
                    }

                    // Row terminator (0x07)
                    int rowFcStart = curFc;
                    fullTextSb.Append('\u0007');
                    curFc += 2;
                    papEntries.Add((rowFcStart, curFc, TextAlignmentKind.Left));
                }
            }
        }

        if (fullTextSb.Length == 0)
        {
            fullTextSb.Append('\r');
            curFc += 2;
            papEntries.Add(((int)textStartFc, curFc, TextAlignmentKind.Left));
        }

        byte[] textBytes = Encoding.Unicode.GetBytes(fullTextSb.ToString());
        int ccpText = fullTextSb.Length;
        int fcMac = (int)textStartFc + textBytes.Length;

        int chpFkpPage = 1;
        int papFkpPage = 2;
        byte[] chpFkp = BuildChpFkp(chpRuns);
        byte[] papFkp = BuildPapFkp(papEntries);

        var tableMs = new MemoryStream();
        uint fcClx = 0;
        byte[] clxBytes = BuildClx(ccpText, textStartFc);
        tableMs.Write(clxBytes, 0, clxBytes.Length);
        uint lcbClx = (uint)clxBytes.Length;

        uint fcPlcfbteChpx = (uint)tableMs.Position;
        byte[] plcbChp = BuildSingleBinTable((uint)textStartFc, (uint)fcMac, (uint)chpFkpPage);
        tableMs.Write(plcbChp, 0, plcbChp.Length);
        uint lcbPlcfbteChpx = (uint)plcbChp.Length;

        uint fcPlcfbtePapx = (uint)tableMs.Position;
        byte[] plcbPap = BuildSingleBinTable((uint)textStartFc, (uint)fcMac, (uint)papFkpPage);
        tableMs.Write(plcbPap, 0, plcbPap.Length);
        uint lcbPlcfbtePapx = (uint)plcbPap.Length;

        byte[] tableBytes = tableMs.ToArray();

        int fkpOffset = ((fcMac + 511) / 512) * 512;
        int totalWordDocLen = Math.Max(4096, fkpOffset + 3 * 512);
        byte[] wordDoc = new byte[totalWordDocLen];

        // FIB Base + csw + rgw + cslw + rglw + cbRgFcLcb + rgFcLcb
        BitConverter.GetBytes((ushort)0xA5EC).CopyTo(wordDoc, 0x00); // wIdent
        BitConverter.GetBytes((ushort)0x00C1).CopyTo(wordDoc, 0x02); // nFib (Word 97+)
        BitConverter.GetBytes((ushort)0x0411).CopyTo(wordDoc, 0x06); // lid (ja-JP)
        BitConverter.GetBytes((ushort)0x0200).CopyTo(wordDoc, 0x0A); // fWhichTblStm = 1Table
        BitConverter.GetBytes((uint)textStartFc).CopyTo(wordDoc, 0x18); // fcMin
        BitConverter.GetBytes((uint)fcMac).CopyTo(wordDoc, 0x1C); // fcMac
        BitConverter.GetBytes((ushort)14).CopyTo(wordDoc, 0x20); // csw
        BitConverter.GetBytes((ushort)22).CopyTo(wordDoc, 0x3E); // cslw
        BitConverter.GetBytes(ccpText).CopyTo(wordDoc, 0x4C); // ccpText
        BitConverter.GetBytes((ushort)93).CopyTo(wordDoc, 0x98); // cbRgFcLcb

        BitConverter.GetBytes(fcPlcfbteChpx).CopyTo(wordDoc, 0xFA);
        BitConverter.GetBytes(lcbPlcfbteChpx).CopyTo(wordDoc, 0xFE);
        BitConverter.GetBytes(fcPlcfbtePapx).CopyTo(wordDoc, 0x102);
        BitConverter.GetBytes(lcbPlcfbtePapx).CopyTo(wordDoc, 0x106);
        BitConverter.GetBytes(fcClx).CopyTo(wordDoc, 0x01A2);
        BitConverter.GetBytes(lcbClx).CopyTo(wordDoc, 0x01A6);

        Buffer.BlockCopy(textBytes, 0, wordDoc, (int)textStartFc, textBytes.Length);
        chpFkpPage = fkpOffset / 512;
        papFkpPage = chpFkpPage + 1;
        // Re-patch BinTable page numbers with actual fkpOffset pages
        BitConverter.GetBytes((uint)chpFkpPage).CopyTo(tableBytes, (int)fcPlcfbteChpx + 8);
        BitConverter.GetBytes((uint)papFkpPage).CopyTo(tableBytes, (int)fcPlcfbtePapx + 8);

        Buffer.BlockCopy(chpFkp, 0, wordDoc, chpFkpPage * 512, 512);
        Buffer.BlockCopy(papFkp, 0, wordDoc, papFkpPage * 512, 512);

        if (tableBytes.Length < 4096) Array.Resize(ref tableBytes, 4096);

        var ole = new Ole2CompoundFile();
        ole.SetStream("WordDocument", wordDoc);
        ole.SetStream("1Table", tableBytes);
        ole.SetStream("SummaryInformation", OlePropertySetHelper.BuildSummaryInfo(model.Title, model.Author));
        ole.Save(filePath);
    }

    private static List<PieceEntry> ParseClxPieces(byte[] tableStream, int fcClx, int lcbClx)
    {
        var list = new List<PieceEntry>();
        int pos = fcClx;
        int end = fcClx + lcbClx;

        while (pos < end && tableStream[pos] == 0x01)
        {
            if (pos + 3 > end) break;
            ushort grpprlSize = BitConverter.ToUInt16(tableStream, pos + 1);
            pos += 3 + grpprlSize;
        }

        if (pos + 5 > end || tableStream[pos] != 0x02)
        {
            return list;
        }

        uint pcdSize = BitConverter.ToUInt32(tableStream, pos + 1);
        pos += 5;
        if (pos + pcdSize > end) pcdSize = (uint)(end - pos);

        int n = (int)((pcdSize - 4) / 12);
        if (n <= 0) return list;

        int cpBase = pos;
        int pcdBase = pos + (n + 1) * 4;

        for (int i = 0; i < n; i++)
        {
            int cpStart = BitConverter.ToInt32(tableStream, cpBase + i * 4);
            int cpEnd = BitConverter.ToInt32(tableStream, cpBase + (i + 1) * 4);
            int pcdPos = pcdBase + i * 8;
            if (pcdPos + 8 > tableStream.Length) break;

            uint rawFc = BitConverter.ToUInt32(tableStream, pcdPos + 2);
            bool isCompressed = (rawFc & 0x40000000) != 0;
            uint fc = rawFc & 0x3FFFFFFF;
            if (isCompressed) fc /= 2;

            list.Add(new PieceEntry(cpStart, cpEnd, fc, isCompressed));
        }

        return list;
    }

    private static List<CharFormatSpan> ParseChpFkps(byte[] wordDoc, byte[] tableStream, int offset, int size)
    {
        var spans = new List<CharFormatSpan>();
        int n = (size - 4) / 8;
        if (n <= 0) return spans;

        int pnBase = offset + (n + 1) * 4;
        for (int i = 0; i < n; i++)
        {
            if (pnBase + i * 4 + 4 > tableStream.Length) break;
            uint pn = BitConverter.ToUInt32(tableStream, pnBase + i * 4);
            int fkpOff = (int)(pn * 512);
            if (fkpOff < 0 || fkpOff + 512 > wordDoc.Length) continue;

            byte crun = wordDoc[fkpOff + 511];
            for (int r = 0; r < crun; r++)
            {
                int fcStart = BitConverter.ToInt32(wordDoc, fkpOff + r * 4);
                int fcEnd = BitConverter.ToInt32(wordDoc, fkpOff + (r + 1) * 4);
                byte chpxOffWord = wordDoc[fkpOff + (crun + 1) * 4 + r];
                var span = new CharFormatSpan { FcStart = fcStart, FcEnd = fcEnd };

                if (chpxOffWord > 0)
                {
                    int chpxOff = fkpOff + chpxOffWord * 2;
                    if (chpxOff < fkpOff + 511)
                    {
                        int cb = wordDoc[chpxOff];
                        ApplyChpSprms(wordDoc, chpxOff + 1, Math.Min(cb, fkpOff + 511 - (chpxOff + 1)), span);
                    }
                }

                spans.Add(span);
            }
        }

        return spans;
    }

    private static void ApplyChpSprms(byte[] data, int pos, int len, CharFormatSpan span)
    {
        int end = pos + len;
        while (pos + 2 <= end)
        {
            ushort sprm = BitConverter.ToUInt16(data, pos);
            pos += 2;
            int opSize = GetSprmOperandSize(sprm, data, pos, end);
            if (pos + opSize > end) break;

            switch (sprm)
            {
                case 0x0835: span.Bold = data[pos] != 0; break;
                case 0x0836: span.Italic = data[pos] != 0; break;
                case 0x0837: span.Strike = data[pos] != 0; break;
                case 0x2A3E: span.Underline = data[pos] != 0; break;
                case 0x4A43: span.FontSizePt = BitConverter.ToUInt16(data, pos) / 2.0; break;
                case 0x6870:
                    span.ColorHex = $"{data[pos]:X2}{data[pos + 1]:X2}{data[pos + 2]:X2}";
                    break;
            }

            pos += opSize;
        }
    }

    private static List<ParaFormatSpan> ParsePapFkps(byte[] wordDoc, byte[] tableStream, int offset, int size)
    {
        var spans = new List<ParaFormatSpan>();
        int n = (size - 4) / 8;
        if (n <= 0) return spans;

        int pnBase = offset + (n + 1) * 4;
        for (int i = 0; i < n; i++)
        {
            if (pnBase + i * 4 + 4 > tableStream.Length) break;
            uint pn = BitConverter.ToUInt32(tableStream, pnBase + i * 4);
            int fkpOff = (int)(pn * 512);
            if (fkpOff < 0 || fkpOff + 512 > wordDoc.Length) continue;

            byte crun = wordDoc[fkpOff + 511];
            for (int r = 0; r < crun; r++)
            {
                int fcStart = BitConverter.ToInt32(wordDoc, fkpOff + r * 4);
                int fcEnd = BitConverter.ToInt32(wordDoc, fkpOff + (r + 1) * 4);
                int bxPos = fkpOff + (crun + 1) * 4 + r * 13;
                if (bxPos >= fkpOff + 511) break;

                byte papxOffWord = wordDoc[bxPos];
                var span = new ParaFormatSpan { FcStart = fcStart, FcEnd = fcEnd };
                if (papxOffWord > 0)
                {
                    int papxOff = fkpOff + papxOffWord * 2;
                    if (papxOff + 2 < fkpOff + 511)
                    {
                        byte cw = wordDoc[papxOff];
                        int grpLen = cw == 0 ? wordDoc[papxOff + 1] * 2 : cw * 2 - 1;
                        int sprmStart = cw == 0 ? papxOff + 4 : papxOff + 3;
                        ApplyPapSprms(wordDoc, sprmStart, Math.Min(grpLen, fkpOff + 511 - sprmStart), span);
                    }
                }

                spans.Add(span);
            }
        }

        return spans;
    }

    private static void ApplyPapSprms(byte[] data, int pos, int len, ParaFormatSpan span)
    {
        int end = pos + len;
        while (pos + 2 <= end)
        {
            ushort sprm = BitConverter.ToUInt16(data, pos);
            pos += 2;
            int opSize = GetSprmOperandSize(sprm, data, pos, end);
            if (pos + opSize > end) break;

            if ((sprm == 0x2403 || sprm == 0x2461) && opSize >= 1)
            {
                span.Alignment = data[pos] switch
                {
                    1 => TextAlignmentKind.Center,
                    2 => TextAlignmentKind.Right,
                    3 => TextAlignmentKind.Justify,
                    _ => TextAlignmentKind.Left
                };
            }

            pos += opSize;
        }
    }

    private static int GetSprmOperandSize(ushort sprm, byte[] data, int pos, int end)
    {
        int spra = (sprm >> 13) & 0x07;
        return spra switch
        {
            0 or 1 => 1,
            2 or 4 or 5 => 2,
            3 => 4,
            7 => 3,
            6 => pos < end ? data[pos] + 1 : 1,
            _ => 1
        };
    }

    private static void BuildDocumentFromPieces(
        byte[] wordDoc,
        List<PieceEntry> pieces,
        int ccpText,
        List<CharFormatSpan> chpSpans,
        List<ParaFormatSpan> papSpans,
        WordDocumentModel model)
    {
        Encoding cp1252 = EncodingInit.GetCp1252();
        var chars = new List<(char Ch, int Fc)>();
        int totalCp = 0;

        foreach (var piece in pieces)
        {
            int count = piece.CpEnd - piece.CpStart;
            if (count <= 0) continue;
            if (ccpText > 0 && totalCp >= ccpText) break;
            if (ccpText > 0 && totalCp + count > ccpText) count = ccpText - totalCp;

            int bytesPerChar = piece.IsCompressed ? 1 : 2;
            for (int i = 0; i < count; i++)
            {
                int off = (int)piece.Fc + i * bytesPerChar;
                if (off + bytesPerChar > wordDoc.Length) break;

                char ch = piece.IsCompressed
                    ? cp1252.GetString(wordDoc, off, 1)[0]
                    : (char)BitConverter.ToUInt16(wordDoc, off);
                chars.Add((ch, off));
                totalCp++;
            }
        }

        var curPara = new WordParagraphModel();
        var runBuf = new StringBuilder();
        CharFormatSpan? activeChp = null;
        WordTableModel? activeTable = null;
        var curRowCells = new List<WordTableCellModel>();
        var curCellParas = new List<WordParagraphModel>();

        void FlushRun()
        {
            if (runBuf.Length == 0) return;
            curPara.Runs.Add(new WordRunModel
            {
                Text = runBuf.ToString(),
                FontFamily = "Yu Gothic UI",
                FontSizePt = activeChp?.FontSizePt ?? 11.0,
                IsBold = activeChp?.Bold ?? false,
                IsItalic = activeChp?.Italic ?? false,
                Underline = (activeChp?.Underline ?? false) ? UnderlineKind.Single : UnderlineKind.None,
                IsStrikeThrough = activeChp?.Strike ?? false,
                TextColorHex = activeChp?.ColorHex ?? "000000"
            });
            runBuf.Clear();
        }

        for (int i = 0; i < chars.Count; i++)
        {
            var (ch, fc) = chars[i];
            if (ch == '\r' || ch == '\u0007' || ch == '\u000C')
            {
                FlushRun();
                var pSpan = papSpans.FirstOrDefault(p => fc >= p.FcStart && fc < p.FcEnd);
                if (pSpan != null) curPara.Alignment = pSpan.Alignment;

                if (ch == '\u0007')
                {
                    if (curPara.Runs.Count == 0 && curCellParas.Count == 0 && curRowCells.Count > 0)
                    {
                        activeTable ??= new WordTableModel();
                        activeTable.Rows.Add(new List<WordTableCellModel>(curRowCells));
                        activeTable.RowCount = activeTable.Rows.Count;
                        activeTable.ColumnCount = Math.Max(activeTable.ColumnCount, curRowCells.Count);
                        curRowCells.Clear();
                    }
                    else
                    {
                        curCellParas.Add(curPara);
                        curRowCells.Add(new WordTableCellModel { Paragraphs = new List<WordParagraphModel>(curCellParas) });
                        curCellParas.Clear();
                    }

                    curPara = new WordParagraphModel();
                    continue;
                }

                if (activeTable != null)
                {
                    model.Tables.Add(activeTable);
                    model.Blocks.Add(activeTable);
                    activeTable = null;
                }

                if (ch == '\u000C') curPara.Runs.Add(new WordRunModel { IsPageBreak = true });
                model.Paragraphs.Add(curPara);
                model.Blocks.Add(curPara);
                curPara = new WordParagraphModel();
                continue;
            }

            if (ch == '\t')
            {
                FlushRun();
                curPara.Runs.Add(new WordRunModel { IsTab = true });
                continue;
            }

            if (ch < ' ' && ch != '\v') continue;
            if (ch == '\v')
            {
                FlushRun();
                curPara.Runs.Add(new WordRunModel { IsLineBreak = true });
                continue;
            }

            var chp = chpSpans.FirstOrDefault(s => fc >= s.FcStart && fc < s.FcEnd);
            if (!SameChp(activeChp, chp))
            {
                FlushRun();
                activeChp = chp;
            }

            runBuf.Append(ch);
        }

        FlushRun();
        if (activeTable != null)
        {
            model.Tables.Add(activeTable);
            model.Blocks.Add(activeTable);
            activeTable = null;
        }

        if (curPara.Runs.Count > 0)
        {
            model.Paragraphs.Add(curPara);
            model.Blocks.Add(curPara);
        }
    }

    private static bool SameChp(CharFormatSpan? a, CharFormatSpan? b)
    {
        if (a == null && b == null) return true;
        if (a == null || b == null) return false;
        return a.Bold == b.Bold && a.Italic == b.Italic && a.Underline == b.Underline &&
               Math.Abs(a.FontSizePt - b.FontSizePt) < 0.1 && a.ColorHex == b.ColorHex;
    }

    private static void ReadFallbackPlainDoc(byte[] wordDoc, int ccpText, WordDocumentModel model)
    {
        int start = Math.Min(0x0800, wordDoc.Length);
        int len = ccpText > 0 ? Math.Min(ccpText, wordDoc.Length - start) : wordDoc.Length - start;
        if (len <= 0) return;

        string text = EncodingInit.GetCp1252().GetString(wordDoc, start, len);
        foreach (string line in text.Split('\r', StringSplitOptions.RemoveEmptyEntries))
        {
            var p = new WordParagraphModel();
            p.Runs.Add(new WordRunModel { Text = line });
            model.Paragraphs.Add(p);
            model.Blocks.Add(p);
        }
    }

    private static void ExtractImagesFromDataStream(byte[]? dataStream, WordDocumentModel model)
    {
        if (dataStream == null || dataStream.Length < 16) return;
        for (int i = 0; i + 8 < dataStream.Length; i++)
        {
            if (dataStream[i] == 0x89 && dataStream[i + 1] == 0x50 && dataStream[i + 2] == 0x4E && dataStream[i + 3] == 0x47)
            {
                int end = FindPngEnd(dataStream, i);
                if (end > i)
                {
                    byte[] imgBytes = new byte[end - i];
                    Buffer.BlockCopy(dataStream, i, imgBytes, 0, imgBytes.Length);
                    var img = new WordImageModel { ImageData = imgBytes, ContentType = "image/png" };
                    model.Images.Add(img);
                    model.Blocks.Add(img);
                    i = end;
                }
            }
        }
    }

    private static int FindPngEnd(byte[] data, int start)
    {
        for (int i = start + 8; i + 8 <= data.Length; i++)
        {
            if (data[i] == 'I' && data[i + 1] == 'E' && data[i + 2] == 'N' && data[i + 3] == 'D')
            {
                return Math.Min(data.Length, i + 8);
            }
        }

        return -1;
    }

    private static byte[] BuildClx(int ccpText, uint fcStart)
    {
        using var ms = new MemoryStream();
        using var bw = new BinaryWriter(ms);
        bw.Write((byte)0x02);
        bw.Write((uint)20); // 2 CPs (8 bytes) + 1 PCD (8 bytes) + padding
        bw.Write(0);
        bw.Write(ccpText);
        bw.Write((ushort)0);
        bw.Write(fcStart); // bit30=0 => UTF-16LE
        bw.Write((ushort)0);
        return ms.ToArray();
    }

    private static byte[] BuildSingleBinTable(uint fcStart, uint fcEnd, uint pn)
    {
        using var ms = new MemoryStream();
        using var bw = new BinaryWriter(ms);
        bw.Write(fcStart);
        bw.Write(fcEnd);
        bw.Write(pn);
        return ms.ToArray();
    }

    private static byte[] BuildChpFkp(List<(int FcStart, int FcEnd, WordRunModel Run)> runs)
    {
        var fkp = new byte[512];
        if (runs.Count == 0) return fkp;

        int maxRuns = Math.Min(runs.Count, 30);
        int dataTop = 511;
        fkp[511] = (byte)maxRuns;

        for (int i = 0; i < maxRuns; i++)
        {
            BitConverter.GetBytes(runs[i].FcStart).CopyTo(fkp, i * 4);
        }

        BitConverter.GetBytes(runs[maxRuns - 1].FcEnd).CopyTo(fkp, maxRuns * 4);
        int rgbBase = (maxRuns + 1) * 4;

        for (int i = 0; i < maxRuns; i++)
        {
            var r = runs[i].Run;
            var sprms = new List<byte>();
            if (r.IsBold) { sprms.AddRange(BitConverter.GetBytes((ushort)0x0835)); sprms.Add(1); }
            if (r.IsItalic) { sprms.AddRange(BitConverter.GetBytes((ushort)0x0836)); sprms.Add(1); }
            if (r.Underline != UnderlineKind.None) { sprms.AddRange(BitConverter.GetBytes((ushort)0x2A3E)); sprms.Add(1); sprms.Add(0); }
            if (r.FontSizePt > 0) { sprms.AddRange(BitConverter.GetBytes((ushort)0x4A43)); sprms.AddRange(BitConverter.GetBytes((ushort)(r.FontSizePt * 2))); }

            if (sprms.Count == 0)
            {
                fkp[rgbBase + i] = 0;
                continue;
            }

            int needed = sprms.Count + 2;
            int writeAt = ((dataTop - needed) / 2) * 2;
            if (writeAt <= rgbBase + maxRuns) break;

            fkp[writeAt] = (byte)sprms.Count;
            sprms.CopyTo(fkp, writeAt + 1);
            fkp[rgbBase + i] = (byte)(writeAt / 2);
            dataTop = writeAt;
        }

        return fkp;
    }

    private static byte[] BuildPapFkp(List<(int FcStart, int FcEnd, TextAlignmentKind Align)> paras)
    {
        var fkp = new byte[512];
        if (paras.Count == 0) return fkp;

        int maxParas = Math.Min(paras.Count, 22);
        int dataTop = 511;
        fkp[511] = (byte)maxParas;

        for (int i = 0; i < maxParas; i++)
        {
            BitConverter.GetBytes(paras[i].FcStart).CopyTo(fkp, i * 4);
        }

        BitConverter.GetBytes(paras[maxParas - 1].FcEnd).CopyTo(fkp, maxParas * 4);
        int bxBase = (maxParas + 1) * 4;

        for (int i = 0; i < maxParas; i++)
        {
            byte alignCode = paras[i].Align switch
            {
                TextAlignmentKind.Center => 1,
                TextAlignmentKind.Right => 2,
                TextAlignmentKind.Justify => 3,
                _ => 0
            };

            if (alignCode == 0) continue;

            byte[] papx = { 2, 0, 0, 0x03, 0x24, alignCode }; // cw=2 (4 bytes including istd + sprmPJc80)
            int writeAt = ((dataTop - papx.Length) / 2) * 2;
            if (writeAt <= bxBase + maxParas * 13) break;

            Buffer.BlockCopy(papx, 0, fkp, writeAt, papx.Length);
            fkp[bxBase + i * 13] = (byte)(writeAt / 2);
            dataTop = writeAt;
        }

        return fkp;
    }
}

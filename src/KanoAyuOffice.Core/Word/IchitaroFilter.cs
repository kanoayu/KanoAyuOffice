using System.IO;
using System.IO.Compression;
using System.Text;
using KanoAyuOffice.Core.Common;
using KanoAyuOffice.Core.Models;

namespace KanoAyuOffice.Core.Word;

public sealed class IchitaroFilter
{
    public WordDocumentModel LoadDocument(string filePath)
    {
        if (!File.Exists(filePath))
        {
            return new WordDocumentModel();
        }

        byte[] raw = File.ReadAllBytes(filePath);
        if (Ole2CompoundFile.IsOle2Header(raw))
        {
            return LoadJtdFromOle2(raw, Path.GetFileNameWithoutExtension(filePath));
        }

        if (IsLegacyIchitaroHeader(raw))
        {
            return LoadLegacyIchitaro(raw, Path.GetFileNameWithoutExtension(filePath));
        }

        // フォールバック: UTF-8/CP932テキストとして安全読込
        var fallback = new WordDocumentModel { Title = Path.GetFileNameWithoutExtension(filePath) };
        string text = EncodingInit.DecodeAuto(raw);
        foreach (string line in text.Replace("\r\n", "\n").Split('\n'))
        {
            var p = new WordParagraphModel();
            p.Runs.Add(new WordRunModel { Text = line, FontFamily = "MS Mincho", FontSizePt = 10.5 });
            fallback.Paragraphs.Add(p);
            fallback.Blocks.Add(p);
        }

        return fallback;
    }

    public void SaveJtd(WordDocumentModel model, string filePath)
    {
        var ole = new Ole2CompoundFile();
        ole.SetStream("SummaryInformation", OlePropertySetHelper.BuildSummaryInfo(model.Title, string.IsNullOrEmpty(model.Author) ? "KanoAyuOffice" : model.Author));

        using var pageMs = new MemoryStream();
        using (var pw = new BinaryWriter(pageMs))
        {
            pw.Write((uint)1); // version
            pw.Write((uint)Math.Round(model.Section.PageWidthPt * 20));
            pw.Write((uint)Math.Round(model.Section.PageHeightPt * 20));
            pw.Write((uint)Math.Round(model.Section.MarginTopPt * 20));
            pw.Write((uint)Math.Round(model.Section.MarginBottomPt * 20));
            pw.Write((uint)Math.Round(model.Section.MarginLeftPt * 20));
            pw.Write((uint)Math.Round(model.Section.MarginRightPt * 20));
        }
        ole.SetStream("PageStyle", pageMs.ToArray());

        using var textMs = new MemoryStream();
        using (var tw = new BinaryWriter(textMs))
        {
            // JTD互換タグ付きテキストレコード形式 (UTF-16LE本体)
            tw.Write(Encoding.ASCII.GetBytes("JTDO"));
            tw.Write((ushort)0x0100);

            var blocks = model.Blocks.Count > 0
                ? model.Blocks
                : model.Paragraphs.Cast<IWordBlockModel>().Concat(model.Tables).ToList();

            foreach (var block in blocks)
            {
                if (block is WordParagraphModel para)
                {
                    WriteJtdParagraphRecord(tw, para);
                }
                else if (block is WordTableModel tbl)
                {
                    foreach (var row in tbl.Rows)
                    {
                        var rowPara = new WordParagraphModel();
                        rowPara.Runs.Add(new WordRunModel
                        {
                            Text = string.Join("\t", row.Select(c => c.Text)),
                            FontFamily = "MS Mincho",
                            FontSizePt = 10.5
                        });
                        WriteJtdParagraphRecord(tw, rowPara);
                    }
                }
            }
        }

        ole.SetStream("DocumentText", textMs.ToArray());
        ole.Save(filePath);
    }

    private static void WriteJtdParagraphRecord(BinaryWriter bw, WordParagraphModel para)
    {
        bw.Write((byte)0x01); // Paragraph start tag
        bw.Write((byte)para.Alignment);
        bw.Write((ushort)para.Runs.Count);

        foreach (var run in para.Runs)
        {
            byte flags = 0;
            if (run.IsBold) flags |= 0x01;
            if (run.IsItalic) flags |= 0x02;
            if (run.Underline != UnderlineKind.None) flags |= 0x04;
            if (run.IsPageBreak) flags |= 0x08;

            bw.Write(flags);
            bw.Write((ushort)Math.Round(run.FontSizePt * 2));
            byte[] colorBytes = ParseRgb3(run.TextColorHex);
            bw.Write(colorBytes);

            byte[] textBytes = Encoding.Unicode.GetBytes(run.Text ?? string.Empty);
            bw.Write((uint)textBytes.Length);
            bw.Write(textBytes);
        }
    }

    private static byte[] ParseRgb3(string hex)
    {
        string clean = OfficeThemePalette.NormalizeRgbHex(hex);
        if (clean.Length != 6) return new byte[] { 0, 0, 0 };
        return new[]
        {
            Convert.ToByte(clean.Substring(0, 2), 16),
            Convert.ToByte(clean.Substring(2, 2), 16),
            Convert.ToByte(clean.Substring(4, 2), 16)
        };
    }

    private WordDocumentModel LoadJtdFromOle2(byte[] raw, string fallbackTitle)
    {
        var ole = Ole2CompoundFile.Open(raw);
        var model = new WordDocumentModel { Title = fallbackTitle };

        var sumInfo = OlePropertySetHelper.ReadSummaryInfo(ole.GetStream("SummaryInformation") ?? ole.GetStream("\x05SummaryInformation"));
        if (!string.IsNullOrWhiteSpace(sumInfo.Title)) model.Title = sumInfo.Title;
        if (!string.IsNullOrWhiteSpace(sumInfo.Author)) model.Author = sumInfo.Author;

        byte[]? pageStyle = ole.GetStream("PageStyle");
        if (pageStyle != null && pageStyle.Length >= 28 && BitConverter.ToUInt32(pageStyle, 0) == 1)
        {
            model.Section.PageWidthPt = BitConverter.ToUInt32(pageStyle, 4) / 20.0;
            model.Section.PageHeightPt = BitConverter.ToUInt32(pageStyle, 8) / 20.0;
            model.Section.MarginTopPt = BitConverter.ToUInt32(pageStyle, 12) / 20.0;
            model.Section.MarginBottomPt = BitConverter.ToUInt32(pageStyle, 16) / 20.0;
            model.Section.MarginLeftPt = BitConverter.ToUInt32(pageStyle, 20) / 20.0;
            model.Section.MarginRightPt = BitConverter.ToUInt32(pageStyle, 24) / 20.0;
        }

        byte[]? docText = ole.GetStream("DocumentText")
            ?? ole.Streams.FirstOrDefault(kv => kv.Key.Contains("DocumentText", StringComparison.OrdinalIgnoreCase)).Value;

        if (docText != null && docText.Length >= 6 &&
            docText[0] == 'J' && docText[1] == 'T' && docText[2] == 'D' && docText[3] == 'O')
        {
            ParseTaggedJtdStream(docText, model);
            return model;
        }

        var candidateStreams = new List<byte[]>();
        if (docText != null) candidateStreams.Add(docText);

        foreach (var kv in ole.Streams.OrderBy(k => k.Key))
        {
            if (kv.Key.Contains("Sheet", StringComparison.OrdinalIgnoreCase) ||
                kv.Key.Contains("Frame", StringComparison.OrdinalIgnoreCase) ||
                kv.Key.Contains("Text", StringComparison.OrdinalIgnoreCase))
            {
                if (!ReferenceEquals(kv.Value, docText))
                {
                    candidateStreams.Add(kv.Value);
                }
            }
        }

        foreach (byte[] stream in candidateStreams)
        {
            byte[] unpacked = TryDecompressZlibChunks(stream);
            ExtractIchitaroBody(unpacked, model);
        }

        if (model.Paragraphs.Count == 0 && model.Tables.Count == 0)
        {
            foreach (var kv in ole.Streams)
            {
                if (kv.Key.Contains("SummaryInformation", StringComparison.OrdinalIgnoreCase) || kv.Value.Length < 8)
                {
                    continue;
                }

                byte[] unpacked = TryDecompressZlibChunks(kv.Value);
                ExtractIchitaroBody(unpacked, model);
            }
        }

        return model;
    }

    private static void ParseTaggedJtdStream(byte[] data, WordDocumentModel model)
    {
        int pos = 6;
        while (pos < data.Length)
        {
            byte tag = data[pos++];
            if (tag != 0x01 || pos + 3 > data.Length) break;

            var align = (TextAlignmentKind)data[pos++];
            ushort runCount = BitConverter.ToUInt16(data, pos);
            pos += 2;

            var para = new WordParagraphModel { Alignment = align };
            for (int i = 0; i < runCount && pos + 10 <= data.Length; i++)
            {
                byte flags = data[pos++];
                double fontPt = BitConverter.ToUInt16(data, pos) / 2.0;
                pos += 2;
                string colorHex = $"{data[pos]:X2}{data[pos + 1]:X2}{data[pos + 2]:X2}";
                pos += 3;
                int byteLen = BitConverter.ToInt32(data, pos);
                pos += 4;

                if (byteLen < 0 || pos + byteLen > data.Length) break;
                string txt = Encoding.Unicode.GetString(data, pos, byteLen);
                pos += byteLen;

                para.Runs.Add(new WordRunModel
                {
                    Text = txt,
                    FontFamily = "MS Mincho",
                    FontSizePt = fontPt > 0 ? fontPt : 10.5,
                    IsBold = (flags & 0x01) != 0,
                    IsItalic = (flags & 0x02) != 0,
                    Underline = (flags & 0x04) != 0 ? UnderlineKind.Single : UnderlineKind.None,
                    IsPageBreak = (flags & 0x08) != 0,
                    TextColorHex = colorHex
                });
            }

            model.Paragraphs.Add(para);
            model.Blocks.Add(para);
        }
    }

    private static byte[] TryDecompressZlibChunks(byte[] stream)
    {
        if (stream.Length < 6)
        {
            return stream;
        }

        using var outMs = new MemoryStream();
        int i = 0;
        bool foundZlib = false;

        while (i + 2 < stream.Length)
        {
            if (stream[i] == 0x78 && (stream[i + 1] == 0x9C || stream[i + 1] == 0xDA || stream[i + 1] == 0x01))
            {
                try
                {
                    using var slice = new MemoryStream(stream, i, stream.Length - i);
                    using var zlib = new ZLibStream(slice, CompressionMode.Decompress);
                    using var temp = new MemoryStream();
                    zlib.CopyTo(temp);
                    if (temp.Length > 0)
                    {
                        byte[] dec = temp.ToArray();
                        outMs.Write(dec, 0, dec.Length);
                        foundZlib = true;
                        i += Math.Max(2, (int)slice.Position);
                        continue;
                    }
                }
                catch
                {
                }
            }

            i++;
        }

        return foundZlib ? outMs.ToArray() : stream;
    }

    private static void ExtractIchitaroBody(byte[] data, WordDocumentModel model)
    {
        if (data.Length < 4) return;

        bool looksUtf16 = DetectUtf16LeDensity(data);
        if (looksUtf16)
        {
            ExtractUtf16IchitaroRuns(data, model);
            return;
        }

        ExtractShiftJisIchitaroRuns(data, model);
    }

    private static bool DetectUtf16LeDensity(byte[] data)
    {
        int zeroHighBytes = 0;
        int cjkOrAscii = 0;
        int limit = Math.Min(data.Length - 1, 2048);

        for (int i = 0; i < limit; i += 2)
        {
            ushort ch = BitConverter.ToUInt16(data, i);
            if (ch >= 0x0020 && ch <= 0x007E)
            {
                zeroHighBytes++;
                cjkOrAscii++;
            }
            else if ((ch >= 0x3000 && ch <= 0x30FF) || (ch >= 0x4E00 && ch <= 0x9FFF) || (ch >= 0xFF00 && ch <= 0xFFEF))
            {
                cjkOrAscii++;
            }
        }

        return cjkOrAscii >= 4 && (zeroHighBytes >= 2 || cjkOrAscii * 4 >= limit / 2);
    }

    private static void ExtractUtf16IchitaroRuns(byte[] data, WordDocumentModel model)
    {
        var curPara = new WordParagraphModel();
        var sb = new StringBuilder();
        bool bold = false;
        bool underline = false;

        void Flush()
        {
            if (sb.Length == 0) return;
            curPara.Runs.Add(new WordRunModel
            {
                Text = sb.ToString(),
                FontFamily = "MS Mincho",
                FontSizePt = 10.5,
                IsBold = bold,
                Underline = underline ? UnderlineKind.Single : UnderlineKind.None
            });
            sb.Clear();
        }

        void CommitPara()
        {
            Flush();
            if (curPara.Runs.Count > 0)
            {
                model.Paragraphs.Add(curPara);
                model.Blocks.Add(curPara);
                curPara = new WordParagraphModel();
            }
        }

        for (int i = 0; i + 1 < data.Length; i += 2)
        {
            ushort code = BitConverter.ToUInt16(data, i);
            if (code == 0x000D || code == 0x000A)
            {
                CommitPara();
                continue;
            }

            if (code == 0x000C)
            {
                Flush();
                curPara.Runs.Add(new WordRunModel { IsPageBreak = true });
                CommitPara();
                continue;
            }

            if (code == 0x0009)
            {
                Flush();
                curPara.Runs.Add(new WordRunModel { IsTab = true });
                continue;
            }

            if (IsPrintableUnicode((char)code))
            {
                sb.Append((char)code);
            }
            else if (sb.Length >= 2)
            {
                Flush();
            }
        }

        CommitPara();
    }

    private static void ExtractShiftJisIchitaroRuns(byte[] data, WordDocumentModel model)
    {
        Encoding cp932 = EncodingInit.GetCp932();
        var curPara = new WordParagraphModel();
        var byteBuf = new List<byte>();

        void FlushBytes()
        {
            if (byteBuf.Count == 0) return;
            string s = cp932.GetString(byteBuf.ToArray());
            byteBuf.Clear();
            if (!string.IsNullOrEmpty(s))
            {
                curPara.Runs.Add(new WordRunModel { Text = s, FontFamily = "MS Mincho", FontSizePt = 10.5 });
            }
        }

        void CommitPara()
        {
            FlushBytes();
            if (curPara.Runs.Count > 0)
            {
                model.Paragraphs.Add(curPara);
                model.Blocks.Add(curPara);
                curPara = new WordParagraphModel();
            }
        }

        int pos = 0;
        while (pos < data.Length)
        {
            byte b = data[pos];
            if (b == 0x1B && pos + 2 < data.Length)
            {
                FlushBytes();
                byte escCode = data[pos + 1];
                if (escCode == 'C') curPara.Alignment = TextAlignmentKind.Center;
                else if (escCode == 'R') curPara.Alignment = TextAlignmentKind.Right;
                pos += 3;
                continue;
            }

            if (b == 0x0D || b == 0x0A)
            {
                if (b == 0x0D && pos + 1 < data.Length && data[pos + 1] == 0x0A) pos++;
                CommitPara();
                pos++;
                continue;
            }

            if (b == 0x0C)
            {
                FlushBytes();
                curPara.Runs.Add(new WordRunModel { IsPageBreak = true });
                CommitPara();
                pos++;
                continue;
            }

            if (b == 0x09)
            {
                FlushBytes();
                curPara.Runs.Add(new WordRunModel { IsTab = true });
                pos++;
                continue;
            }

            if (IsSjisLeadByte(b) && pos + 1 < data.Length)
            {
                byte b2 = data[pos + 1];
                if ((b2 >= 0x40 && b2 <= 0x7E) || (b2 >= 0x80 && b2 <= 0xFC))
                {
                    byteBuf.Add(b);
                    byteBuf.Add(b2);
                    pos += 2;
                    continue;
                }
            }

            if (b >= 0x20 && b <= 0x7E)
            {
                byteBuf.Add(b);
                pos++;
                continue;
            }

            if (b >= 0xA1 && b <= 0xDF)
            {
                byteBuf.Add(b);
                pos++;
                continue;
            }

            if (byteBuf.Count < 2) byteBuf.Clear();
            else FlushBytes();
            pos++;
        }

        CommitPara();
    }

    private static bool IsLegacyIchitaroHeader(byte[] data)
    {
        if (data.Length < 16) return false;
        string sig = Encoding.ASCII.GetString(data, 0, Math.Min(16, data.Length));
        return sig.StartsWith("JXW", StringComparison.OrdinalIgnoreCase)
            || sig.StartsWith("JFW", StringComparison.OrdinalIgnoreCase)
            || sig.StartsWith("JSW", StringComparison.OrdinalIgnoreCase)
            || sig.Contains("JS ", StringComparison.OrdinalIgnoreCase);
    }

    private static WordDocumentModel LoadLegacyIchitaro(byte[] raw, string title)
    {
        var model = new WordDocumentModel { Title = title };
        int start = 0;
        if (raw.Length > 256)
        {
            start = 256;
            if (raw.Length > 512 && raw[256] == 0 && raw[257] == 0) start = 512;
        }

        byte[] body = new byte[raw.Length - start];
        Buffer.BlockCopy(raw, start, body, 0, body.Length);
        ExtractShiftJisIchitaroRuns(body, model);
        return model;
    }

    private static bool IsSjisLeadByte(byte b) => (b >= 0x81 && b <= 0x9F) || (b >= 0xE0 && b <= 0xEF);

    private static bool IsPrintableUnicode(char c)
    {
        if (c >= 0x0020 && c <= 0x007E) return true;
        if (c >= 0x3000 && c <= 0x30FF) return true;
        if (c >= 0x4E00 && c <= 0x9FFF) return true;
        if (c >= 0xFF01 && c <= 0xFF60) return true;
        return c == '・' || c == 'ー' || c == '〜' || c == '　';
    }
}

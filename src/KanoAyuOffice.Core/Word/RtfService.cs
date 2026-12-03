using System.Globalization;
using System.IO;
using System.Text;
using KanoAyuOffice.Core.Common;
using KanoAyuOffice.Core.Models;

namespace KanoAyuOffice.Core.Word;

public sealed class RtfService
{
    private sealed class RtfState
    {
        public string FontFamily { get; set; } = "Yu Gothic UI";
        public double FontSizePt { get; set; } = 11.0;
        public bool Bold { get; set; }
        public bool Italic { get; set; }
        public bool Underline { get; set; }
        public bool Strike { get; set; }
        public string TextColorHex { get; set; } = "000000";
        public string HighlightColorHex { get; set; } = string.Empty;
        public TextAlignmentKind Alignment { get; set; } = TextAlignmentKind.Left;
        public int UnicodeSkip { get; set; } = 1;
        public int FontIndex { get; set; }

        public RtfState Clone() => (RtfState)MemberwiseClone();
    }

    public WordDocumentModel LoadDocument(string filePath)
    {
        if (!File.Exists(filePath))
        {
            return new WordDocumentModel();
        }

        string raw = File.ReadAllText(filePath, Encoding.ASCII);
        return ParseRtf(raw, Path.GetFileNameWithoutExtension(filePath));
    }

    public WordDocumentModel ParseRtf(string rtf, string title = "RTF Document")
    {
        var doc = new WordDocumentModel { Title = title };
        if (string.IsNullOrWhiteSpace(rtf))
        {
            return doc;
        }

        int codePage = 932;
        var fontTable = new Dictionary<int, string>();
        var colorTable = new List<string> { "000000" };
        var stack = new Stack<RtfState>();
        var state = new RtfState();

        var curPara = new WordParagraphModel();
        var runBuf = new StringBuilder();
        var pendingBytes = new List<byte>();

        bool inTableRow = false;
        var currentRowCells = new List<WordTableCellModel>();
        WordTableModel? activeTable = null;
        var cellParagraphs = new List<WordParagraphModel>();

        int pos = 0;
        int len = rtf.Length;

        void FlushBytes()
        {
            if (pendingBytes.Count == 0) return;
            var enc = EncodingInit.GetCodePage(codePage);
            runBuf.Append(enc.GetString(pendingBytes.ToArray()));
            pendingBytes.Clear();
        }

        void FlushRun()
        {
            FlushBytes();
            if (runBuf.Length == 0) return;
            curPara.Runs.Add(new WordRunModel
            {
                Text = runBuf.ToString(),
                FontFamily = state.FontFamily,
                EastAsiaFontFamily = state.FontFamily,
                FontSizePt = state.FontSizePt,
                IsBold = state.Bold,
                IsItalic = state.Italic,
                Underline = state.Underline ? UnderlineKind.Single : UnderlineKind.None,
                IsStrikeThrough = state.Strike,
                TextColorHex = state.TextColorHex,
                HighlightColorHex = state.HighlightColorHex
            });
            runBuf.Clear();
        }

        void FinishParagraph()
        {
            FlushRun();
            curPara.Alignment = state.Alignment;
            if (inTableRow)
            {
                cellParagraphs.Add(curPara);
            }
            else
            {
                if (activeTable != null)
                {
                    doc.Tables.Add(activeTable);
                    doc.Blocks.Add(activeTable);
                    activeTable = null;
                }

                doc.Paragraphs.Add(curPara);
                doc.Blocks.Add(curPara);
            }

            curPara = new WordParagraphModel();
        }

        while (pos < len)
        {
            char c = rtf[pos];
            if (c == '\r' || c == '\n')
            {
                pos++;
                continue;
            }

            if (c == '{')
            {
                FlushRun();
                stack.Push(state.Clone());
                pos++;
                if (pos < len && rtf[pos] == '\\')
                {
                    if (TryPeekSpecialGroup(rtf, pos, out string grpName))
                    {
                        if (grpName == "fonttbl")
                        {
                            pos = ParseFontTable(rtf, pos, fontTable);
                            if (stack.Count > 0) state = stack.Pop();
                            continue;
                        }

                        if (grpName == "colortbl")
                        {
                            pos = ParseColorTable(rtf, pos, colorTable);
                            if (stack.Count > 0) state = stack.Pop();
                            continue;
                        }

                        if (grpName is "stylesheet" or "info" or "pict" or "object" or "fldinst" or "header" or "footer" or "headerl" or "headerr" or "headerf" or "footerl" or "footerr" or "footerf" or "*")
                        {
                            pos = SkipGroup(rtf, pos);
                            if (stack.Count > 0) state = stack.Pop();
                            continue;
                        }
                    }
                }

                continue;
            }

            if (c == '}')
            {
                FlushRun();
                if (stack.Count > 0)
                {
                    state = stack.Pop();
                }

                pos++;
                continue;
            }

            if (c == '\\')
            {
                pos++;
                if (pos >= len) break;
                char next = rtf[pos];

                if (next == '\'' && pos + 2 < len)
                {
                    string hex = rtf.Substring(pos + 1, 2);
                    if (byte.TryParse(hex, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out byte b))
                    {
                        pendingBytes.Add(b);
                    }

                    pos += 3;
                    continue;
                }

                FlushBytes();

                if (next == '\\' || next == '{' || next == '}')
                {
                    runBuf.Append(next);
                    pos++;
                    continue;
                }

                if (next == '~') { runBuf.Append('\u00A0'); pos++; continue; }
                if (next == '-') { pos++; continue; }
                if (next == '_') { runBuf.Append('-'); pos++; continue; }
                if (next == '*') { pos++; continue; }

                int wordStart = pos;
                while (pos < len && char.IsLetter(rtf[pos])) pos++;
                string word = rtf.Substring(wordStart, pos - wordStart);

                int? param = null;
                if (pos < len && (rtf[pos] == '-' || char.IsDigit(rtf[pos])))
                {
                    int pStart = pos;
                    if (rtf[pos] == '-') pos++;
                    while (pos < len && char.IsDigit(rtf[pos])) pos++;
                    if (int.TryParse(rtf.Substring(pStart, pos - pStart), out int pVal))
                    {
                        param = pVal;
                    }
                }

                if (pos < len && rtf[pos] == ' ') pos++;

                if (word == "u" && param.HasValue)
                {
                    int codePoint = param.Value < 0 ? param.Value + 65536 : param.Value;
                    runBuf.Append((char)codePoint);
                    pos = SkipUnicodeReplacement(rtf, pos, state.UnicodeSkip);
                    continue;
                }

                switch (word)
                {
                    case "ansicpg":
                        if (param.HasValue) codePage = param.Value;
                        break;
                    case "uc":
                        if (param.HasValue) state.UnicodeSkip = Math.Max(0, param.Value);
                        break;
                    case "par":
                        FinishParagraph();
                        break;
                    case "line":
                        FlushRun();
                        curPara.Runs.Add(new WordRunModel { IsLineBreak = true });
                        break;
                    case "tab":
                        FlushRun();
                        curPara.Runs.Add(new WordRunModel { IsTab = true });
                        break;
                    case "page":
                        FlushRun();
                        curPara.Runs.Add(new WordRunModel { IsPageBreak = true });
                        FinishParagraph();
                        break;
                    case "trowd":
                        inTableRow = true;
                        currentRowCells.Clear();
                        cellParagraphs.Clear();
                        activeTable ??= new WordTableModel();
                        break;
                    case "cell":
                        FlushRun();
                        curPara.Alignment = state.Alignment;
                        cellParagraphs.Add(curPara);
                        curPara = new WordParagraphModel();
                        var cell = new WordTableCellModel { Paragraphs = new List<WordParagraphModel>(cellParagraphs) };
                        currentRowCells.Add(cell);
                        cellParagraphs.Clear();
                        break;
                    case "row":
                        if (activeTable != null && currentRowCells.Count > 0)
                        {
                            activeTable.Rows.Add(new List<WordTableCellModel>(currentRowCells));
                            activeTable.RowCount = activeTable.Rows.Count;
                            activeTable.ColumnCount = Math.Max(activeTable.ColumnCount, currentRowCells.Count);
                        }

                        currentRowCells.Clear();
                        inTableRow = false;
                        break;
                    case "b":
                        FlushRun();
                        state.Bold = param != 0;
                        break;
                    case "i":
                        FlushRun();
                        state.Italic = param != 0;
                        break;
                    case "ul":
                        FlushRun();
                        state.Underline = param != 0;
                        break;
                    case "ulnone":
                        FlushRun();
                        state.Underline = false;
                        break;
                    case "strike":
                        FlushRun();
                        state.Strike = param != 0;
                        break;
                    case "fs":
                        FlushRun();
                        if (param.HasValue && param.Value > 0) state.FontSizePt = param.Value / 2.0;
                        break;
                    case "f":
                        FlushRun();
                        if (param.HasValue && fontTable.TryGetValue(param.Value, out string? fName))
                        {
                            state.FontFamily = fName;
                        }
                        break;
                    case "cf":
                        FlushRun();
                        if (param.HasValue && param.Value >= 0 && param.Value < colorTable.Count)
                        {
                            state.TextColorHex = colorTable[param.Value];
                        }
                        break;
                    case "highlight":
                        FlushRun();
                        if (param.HasValue && param.Value > 0 && param.Value < colorTable.Count)
                        {
                            state.HighlightColorHex = colorTable[param.Value];
                        }
                        else if (param == 0)
                        {
                            state.HighlightColorHex = string.Empty;
                        }
                        break;
                    case "ql": state.Alignment = TextAlignmentKind.Left; break;
                    case "qc": state.Alignment = TextAlignmentKind.Center; break;
                    case "qr": state.Alignment = TextAlignmentKind.Right; break;
                    case "qj": state.Alignment = TextAlignmentKind.Justify; break;
                    case "pard":
                        state.Alignment = TextAlignmentKind.Left;
                        inTableRow = false;
                        break;
                    case "plain":
                        FlushRun();
                        state.Bold = false;
                        state.Italic = false;
                        state.Underline = false;
                        state.Strike = false;
                        state.FontSizePt = 11.0;
                        state.TextColorHex = "000000";
                        break;
                }

                continue;
            }

            FlushBytes();
            runBuf.Append(c);
            pos++;
        }

        FlushRun();
        if (curPara.Runs.Count > 0)
        {
            doc.Paragraphs.Add(curPara);
            doc.Blocks.Add(curPara);
        }

        if (activeTable != null && activeTable.Rows.Count > 0)
        {
            doc.Tables.Add(activeTable);
            doc.Blocks.Add(activeTable);
        }

        return doc;
    }

    public void SaveDocument(WordDocumentModel model, string filePath)
    {
        var sb = new StringBuilder();
        var fonts = new List<string> { "Yu Gothic UI" };
        var colors = new List<string> { "000000" };

        int EnsureFont(string? font)
        {
            string f = string.IsNullOrWhiteSpace(font) ? "Yu Gothic UI" : font;
            int idx = fonts.FindIndex(x => x.Equals(f, StringComparison.OrdinalIgnoreCase));
            if (idx >= 0) return idx;
            fonts.Add(f);
            return fonts.Count - 1;
        }

        int EnsureColor(string? hex)
        {
            string h = OfficeThemeColorsHex(hex);
            int idx = colors.FindIndex(x => x.Equals(h, StringComparison.OrdinalIgnoreCase));
            if (idx >= 0) return idx;
            colors.Add(h);
            return colors.Count - 1;
        }

        var bodySb = new StringBuilder();
        var blocks = model.Blocks.Count > 0
            ? model.Blocks
            : model.Paragraphs.Cast<IWordBlockModel>().Concat(model.Tables).ToList();

        foreach (var block in blocks)
        {
            if (block is WordParagraphModel p)
            {
                AppendRtfParagraph(bodySb, p, EnsureFont, EnsureColor);
            }
            else if (block is WordTableModel t)
            {
                foreach (var row in t.Rows)
                {
                    bodySb.Append(@"\trowd\trgaph108");
                    int x = 0;
                    for (int c = 0; c < row.Count; c++)
                    {
                        x += (int)((row[c].WidthPt > 0 ? row[c].WidthPt : 140) * 20);
                        bodySb.Append($@"\cellx{x}");
                    }

                    foreach (var cell in row)
                    {
                        if (cell.Paragraphs.Count > 0)
                        {
                            foreach (var cp in cell.Paragraphs)
                            {
                                AppendRtfParagraph(bodySb, cp, EnsureFont, EnsureColor, isTableCell: true);
                            }
                        }
                        else
                        {
                            bodySb.Append(EscapeRtfText(cell.Text));
                        }

                        bodySb.Append(@"\cell");
                    }

                    bodySb.AppendLine(@"\row");
                }
            }
        }

        sb.AppendLine(@"{\rtf1\ansi\ansicpg932\deff0");
        sb.Append(@"{\fonttbl");
        for (int i = 0; i < fonts.Count; i++)
        {
            sb.Append($@"{{\f{i}\fnil\fcharset128 {fonts[i]};}}");
        }

        sb.AppendLine("}");
        sb.Append(@"{\colortbl ;");
        for (int i = 1; i < colors.Count; i++)
        {
            string h = colors[i];
            int r = Convert.ToInt32(h.Substring(0, 2), 16);
            int g = Convert.ToInt32(h.Substring(2, 2), 16);
            int b = Convert.ToInt32(h.Substring(4, 2), 16);
            sb.Append($@"\red{r}\green{g}\blue{b};");
        }

        sb.AppendLine("}");
        sb.Append(bodySb);
        sb.Append('}');

        File.WriteAllText(filePath, sb.ToString(), EncodingInit.GetCp932());
    }

    private static void AppendRtfParagraph(
        StringBuilder sb,
        WordParagraphModel p,
        Func<string?, int> ensureFont,
        Func<string?, int> ensureColor,
        bool isTableCell = false)
    {
        sb.Append(isTableCell ? @"\pard\intbl" : @"\pard");
        sb.Append(p.Alignment switch
        {
            TextAlignmentKind.Center => @"\qc",
            TextAlignmentKind.Right => @"\qr",
            TextAlignmentKind.Justify => @"\qj",
            _ => @"\ql"
        });

        foreach (var r in p.Runs)
        {
            if (r.IsPageBreak) { sb.Append(@"\page"); continue; }
            if (r.IsLineBreak) { sb.Append(@"\line"); continue; }
            if (r.IsTab) { sb.Append(@"\tab"); continue; }

            int fIdx = ensureFont(r.FontFamily);
            int cIdx = ensureColor(r.TextColorHex);
            sb.Append($@"\f{fIdx}\fs{(int)(r.FontSizePt * 2)}");
            if (cIdx > 0) sb.Append($@"\cf{cIdx}");
            if (r.IsBold) sb.Append(@"\b");
            if (r.IsItalic) sb.Append(@"\i");
            if (r.Underline != UnderlineKind.None) sb.Append(@"\ul");
            if (r.IsStrikeThrough) sb.Append(@"\strike");
            sb.Append(' ');
            sb.Append(EscapeRtfText(r.Text));
            if (r.IsBold) sb.Append(@"\b0");
            if (r.IsItalic) sb.Append(@"\i0");
            if (r.Underline != UnderlineKind.None) sb.Append(@"\ulnone");
            if (r.IsStrikeThrough) sb.Append(@"\strike0");
        }

        if (!isTableCell)
        {
            sb.AppendLine(@"\par");
        }
    }

    private static string EscapeRtfText(string text)
    {
        var sb = new StringBuilder(text.Length);
        foreach (char c in text)
        {
            if (c == '\\' || c == '{' || c == '}')
            {
                sb.Append('\\').Append(c);
            }
            else if (c < 128)
            {
                sb.Append(c);
            }
            else
            {
                sb.Append($@"\u{(short)c}?");
            }
        }

        return sb.ToString();
    }

    private static string OfficeThemeColorsHex(string? hex)
    {
        string clean = OfficeThemePalette.NormalizeRgbHex(hex);
        return clean.Length == 6 ? clean : "000000";
    }

    private static bool TryPeekSpecialGroup(string rtf, int pos, out string name)
    {
        name = string.Empty;
        if (pos + 1 >= rtf.Length || rtf[pos] != '\\') return false;
        if (rtf[pos + 1] == '*')
        {
            name = "*";
            return true;
        }

        int i = pos + 1;
        while (i < rtf.Length && char.IsLetter(rtf[i])) i++;
        name = rtf.Substring(pos + 1, i - (pos + 1));
        return name is "fonttbl" or "colortbl" or "stylesheet" or "info" or "pict" or "object" or "fldinst" or "header" or "footer" or "headerl" or "headerr" or "headerf" or "footerl" or "footerr" or "footerf";
    }

    private static int SkipGroup(string rtf, int pos)
    {
        int depth = 1;
        while (pos < rtf.Length && depth > 0)
        {
            if (rtf[pos] == '\\' && pos + 1 < rtf.Length) { pos += 2; continue; }
            if (rtf[pos] == '{') depth++;
            else if (rtf[pos] == '}') depth--;
            pos++;
        }

        return pos;
    }

    private static int ParseFontTable(string rtf, int pos, Dictionary<int, string> table)
    {
        int end = SkipGroup(rtf, pos);
        string sub = rtf.Substring(pos, Math.Max(0, end - pos));
        var matches = System.Text.RegularExpressions.Regex.Matches(sub, @"\\f(\d+)[^;]*?\s+([^;{}]+);");
        foreach (System.Text.RegularExpressions.Match m in matches)
        {
            if (int.TryParse(m.Groups[1].Value, out int idx))
            {
                table[idx] = m.Groups[2].Value.Trim();
            }
        }

        return end;
    }

    private static int ParseColorTable(string rtf, int pos, List<string> table)
    {
        int end = SkipGroup(rtf, pos);
        string sub = rtf.Substring(pos, Math.Max(0, end - pos));
        int semiIdx = sub.IndexOf(';');
        if (semiIdx >= 0)
        {
            var entries = sub.Substring(semiIdx + 1).Split(';', StringSplitOptions.RemoveEmptyEntries);
            foreach (string entry in entries)
            {
                var rm = System.Text.RegularExpressions.Regex.Match(entry, @"\\red(\d+)");
                var gm = System.Text.RegularExpressions.Regex.Match(entry, @"\\green(\d+)");
                var bm = System.Text.RegularExpressions.Regex.Match(entry, @"\\blue(\d+)");
                if (rm.Success && gm.Success && bm.Success)
                {
                    int r = int.Parse(rm.Groups[1].Value);
                    int g = int.Parse(gm.Groups[1].Value);
                    int b = int.Parse(bm.Groups[1].Value);
                    table.Add($"{r:X2}{g:X2}{b:X2}");
                }
            }
        }

        return end;
    }

    private static int SkipUnicodeReplacement(string rtf, int pos, int skipCount)
    {
        int skipped = 0;
        while (pos < rtf.Length && skipped < skipCount)
        {
            if (rtf[pos] == '\\' && pos + 3 < rtf.Length && rtf[pos + 1] == '\'')
            {
                pos += 4;
                skipped++;
            }
            else if (rtf[pos] != '{' && rtf[pos] != '}' && rtf[pos] != '\\')
            {
                pos++;
                skipped++;
            }
            else
            {
                break;
            }
        }

        return pos;
    }
}

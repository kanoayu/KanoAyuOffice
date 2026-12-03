using System;
using System.Collections.Generic;
using System.Linq;
using System.Net;
using System.Text;
using KanoAyuOffice.Core.Excel;
using KanoAyuOffice.Core.Models;

namespace KanoAyuOffice.Core.Word;

public enum WordPressOutputFormat
{
    CleanHtml,
    HtmlCode,
    Markdown,
    PlainText
}

public sealed class WordPressCopyOptions
{
    public bool ShiftHeadingsToH2 { get; set; } = true;
    public bool RemoveEmptyBlocks { get; set; } = true;
    public bool KeepImages { get; set; } = true;
    public WordPressOutputFormat Format { get; set; } = WordPressOutputFormat.CleanHtml;
}

public sealed class WordPressCopyResult
{
    public string? HtmlContent { get; init; }
    public string PlainContent { get; init; } = string.Empty;
    public string DisplayContent { get; init; } = string.Empty;
    public int CharCount { get; init; }
    public int BlockCount { get; init; }
}

/// <summary>
/// Built-in KanoAyu WordPress Copy converter producing clean Gutenberg HTML, Markdown, Plain Text, and CF_HTML clipboard payloads.
/// </summary>
public static class WordPressCopyService
{
    public static WordPressCopyResult ConvertDocument(
        WordDocumentModel doc,
        WordPressCopyOptions? options = null,
        int? singleBlockIndex = null)
    {
        options ??= new WordPressCopyOptions();
        List<IWordBlockModel> sourceBlocks = ResolveSourceBlocks(doc, singleBlockIndex);

        var htmlSb = new StringBuilder();
        var mdSb = new StringBuilder();
        var plainSb = new StringBuilder();
        int blockCount = 0;
        int imageCounter = 0;

        int i = 0;
        while (i < sourceBlocks.Count)
        {
            if (sourceBlocks[i] is WordParagraphModel p && p.IsBullet)
            {
                htmlSb.AppendLine("<ul>");
                while (i < sourceBlocks.Count && sourceBlocks[i] is WordParagraphModel bp && bp.IsBullet)
                {
                    string liHtml = RenderRunsHtml(bp.Runs, options, ref imageCounter);
                    string liMd = RenderRunsMarkdown(bp.Runs, options, ref imageCounter);
                    if (!options.RemoveEmptyBlocks || !string.IsNullOrWhiteSpace(bp.FullText))
                    {
                        htmlSb.Append("<li>").Append(liHtml).AppendLine("</li>");
                        mdSb.Append("- ").AppendLine(liMd.Trim());
                        plainSb.Append("・").AppendLine(bp.FullText.Trim());
                        blockCount++;
                    }
                    i++;
                }

                htmlSb.AppendLine("</ul>\n");
                mdSb.AppendLine();
                plainSb.AppendLine();
                continue;
            }

            IWordBlockModel blk = sourceBlocks[i++];
            if (blk is WordParagraphModel para)
            {
                AppendParagraph(para, options, htmlSb, mdSb, plainSb, ref blockCount, ref imageCounter);
            }
            else if (blk is WordTableModel tbl)
            {
                AppendTable(tbl, options, htmlSb, mdSb, plainSb, ref blockCount);
            }
            else if (blk is WordImageModel img)
            {
                AppendStandaloneImage(img.ContentType, options, htmlSb, mdSb, plainSb, ref blockCount, ref imageCounter);
            }
            else if (blk is WordWordArtModel wa && (!options.RemoveEmptyBlocks || !string.IsNullOrWhiteSpace(wa.Text)))
            {
                string enc = WebUtility.HtmlEncode(wa.Text.Trim());
                htmlSb.Append("<p><strong>").Append(enc).AppendLine("</strong></p>\n");
                mdSb.Append("**").Append(wa.Text.Trim()).AppendLine("**\n");
                plainSb.AppendLine(wa.Text.Trim()).AppendLine();
                blockCount++;
            }
            else if (blk is WordShapeModel shp && (!options.RemoveEmptyBlocks || !string.IsNullOrWhiteSpace(shp.Text)))
            {
                string enc = WebUtility.HtmlEncode(shp.Text.Trim());
                htmlSb.Append("<p>").Append(enc).AppendLine("</p>\n");
                mdSb.AppendLine(shp.Text.Trim()).AppendLine();
                plainSb.AppendLine(shp.Text.Trim()).AppendLine();
                blockCount++;
            }
        }

        string cleanHtml = htmlSb.ToString().Trim();
        string md = mdSb.ToString().Trim();
        string plain = plainSb.ToString().Trim();
        int charCount = plain.Replace("\r", string.Empty).Replace("\n", string.Empty).Replace(" ", string.Empty).Replace("　", string.Empty).Length;

        return options.Format switch
        {
            WordPressOutputFormat.Markdown => new WordPressCopyResult
            {
                HtmlContent = null,
                PlainContent = md,
                DisplayContent = md,
                CharCount = charCount,
                BlockCount = blockCount
            },
            WordPressOutputFormat.PlainText => new WordPressCopyResult
            {
                HtmlContent = null,
                PlainContent = plain,
                DisplayContent = plain,
                CharCount = charCount,
                BlockCount = blockCount
            },
            WordPressOutputFormat.HtmlCode => new WordPressCopyResult
            {
                HtmlContent = null,
                PlainContent = cleanHtml,
                DisplayContent = cleanHtml,
                CharCount = charCount,
                BlockCount = blockCount
            },
            _ => new WordPressCopyResult
            {
                HtmlContent = cleanHtml,
                PlainContent = string.IsNullOrEmpty(md) ? plain : md,
                DisplayContent = cleanHtml,
                CharCount = charCount,
                BlockCount = blockCount
            }
        };
    }

    /// <summary>
    /// Wraps an HTML fragment in a standard Windows Clipboard CF_HTML UTF-8 header.
    /// </summary>
    public static string BuildWindowsCfHtml(string htmlFragment)
    {
        const string headerTemplate =
            "Version:0.9\r\n" +
            "StartHTML:0000000000\r\n" +
            "EndHTML:0000000000\r\n" +
            "StartFragment:0000000000\r\n" +
            "EndFragment:0000000000\r\n";

        const string prefix = "<!DOCTYPE html>\r\n<html>\r\n<head><meta charset=\"utf-8\"></head>\r\n<body>\r\n<!--StartFragment-->";
        const string suffix = "<!--EndFragment-->\r\n</body>\r\n</html>";

        int headerBytes = Encoding.UTF8.GetByteCount(headerTemplate);
        int startHtml = headerBytes;
        int startFragment = startHtml + Encoding.UTF8.GetByteCount(prefix);
        int endFragment = startFragment + Encoding.UTF8.GetByteCount(htmlFragment);
        int endHtml = endFragment + Encoding.UTF8.GetByteCount(suffix);

        string header =
            $"Version:0.9\r\n" +
            $"StartHTML:{startHtml:D10}\r\n" +
            $"EndHTML:{endHtml:D10}\r\n" +
            $"StartFragment:{startFragment:D10}\r\n" +
            $"EndFragment:{endFragment:D10}\r\n";

        return header + prefix + htmlFragment + suffix;
    }

    private static List<IWordBlockModel> ResolveSourceBlocks(WordDocumentModel doc, int? singleBlockIndex)
    {
        if (doc.Blocks.Count == 0 && doc.Paragraphs.Count > 0)
        {
            var fallback = new List<IWordBlockModel>();
            fallback.AddRange(doc.Paragraphs);
            fallback.AddRange(doc.Tables);
            fallback.AddRange(doc.Images);
            fallback.AddRange(doc.Shapes);
            fallback.AddRange(doc.WordArts);
            return fallback;
        }

        if (singleBlockIndex.HasValue && singleBlockIndex.Value >= 0 && singleBlockIndex.Value < doc.Blocks.Count)
        {
            return new List<IWordBlockModel> { doc.Blocks[singleBlockIndex.Value] };
        }

        return doc.Blocks;
    }

    private static void AppendParagraph(
        WordParagraphModel para,
        WordPressCopyOptions options,
        StringBuilder htmlSb,
        StringBuilder mdSb,
        StringBuilder plainSb,
        ref int blockCount,
        ref int imageCounter)
    {
        bool hasInlineImage = para.Runs.Any(r => r.InlineImage != null);
        if (options.RemoveEmptyBlocks && string.IsNullOrWhiteSpace(para.FullText) && !hasInlineImage)
        {
            return;
        }

        int headingLevel = ResolveTargetHeadingLevel(para, options);
        string innerHtml = RenderRunsHtml(para.Runs, options, ref imageCounter);
        string innerMd = RenderRunsMarkdown(para.Runs, options, ref imageCounter);
        string innerPlain = para.FullText.Trim();

        if (headingLevel >= 1)
        {
            int clamped = Math.Clamp(headingLevel, 1, 6);
            string plainHeading = WebUtility.HtmlEncode(innerPlain);
            htmlSb.Append('<').Append('h').Append(clamped).Append('>').Append(plainHeading).Append("</h").Append(clamped).AppendLine(">\n");
            mdSb.Append(new string('#', clamped)).Append(' ').AppendLine(innerPlain).AppendLine();
            plainSb.AppendLine(innerPlain).AppendLine();
            blockCount++;
            return;
        }

        bool isQuote = para.StyleId.Contains("Quote", StringComparison.OrdinalIgnoreCase);
        if (isQuote)
        {
            htmlSb.Append("<blockquote><p>").Append(innerHtml).AppendLine("</p></blockquote>\n");
            mdSb.Append("> ").AppendLine(innerMd).AppendLine();
            plainSb.AppendLine(innerPlain).AppendLine();
            blockCount++;
            return;
        }

        if (!string.IsNullOrWhiteSpace(innerHtml) || !options.RemoveEmptyBlocks)
        {
            htmlSb.Append("<p>").Append(innerHtml).AppendLine("</p>\n");
            mdSb.AppendLine(innerMd).AppendLine();
            plainSb.AppendLine(innerPlain).AppendLine();
            blockCount++;
        }
    }

    private static int ResolveTargetHeadingLevel(WordParagraphModel para, WordPressCopyOptions options)
    {
        int raw = para.HeadingLevel switch
        {
            HeadingLevelKind.Heading1 => 1,
            HeadingLevelKind.Heading2 => 2,
            HeadingLevelKind.Heading3 => 3,
            _ => 0
        };

        if (raw == 0 && para.StyleId.Contains("Title", StringComparison.OrdinalIgnoreCase))
        {
            raw = 1;
        }

        if (raw == 0) return 0;
        return options.ShiftHeadingsToH2 ? Math.Min(6, raw + 1) : raw;
    }

    private static string RenderRunsHtml(List<WordRunModel> runs, WordPressCopyOptions options, ref int imageCounter)
    {
        var sb = new StringBuilder();
        foreach (WordRunModel run in runs)
        {
            if (run.InlineImage != null)
            {
                if (options.KeepImages)
                {
                    imageCounter++;
                    sb.Append($"📷 [画像{imageCounter}: ここにWordPressメディアから画像を挿入]");
                }
                continue;
            }

            if (run.IsPageBreak) continue;
            if (run.IsLineBreak) { sb.Append("<br>\n"); continue; }
            if (run.IsTab) { sb.Append(" "); continue; }
            if (string.IsNullOrEmpty(run.Text)) continue;

            string token = WebUtility.HtmlEncode(run.Text);
            if (!string.IsNullOrEmpty(run.HighlightColorHex)) token = $"<mark>{token}</mark>";
            if (run.IsStrikeThrough) token = $"<s>{token}</s>";
            if (run.Underline != UnderlineKind.None) token = $"<u>{token}</u>";
            if (run.IsItalic) token = $"<em>{token}</em>";
            if (run.IsBold) token = $"<strong>{token}</strong>";

            if (!string.IsNullOrWhiteSpace(run.HyperlinkUrl))
            {
                string safeUrl = WebUtility.HtmlEncode(run.HyperlinkUrl.Trim());
                string attrs = run.HyperlinkUrl.StartsWith("http", StringComparison.OrdinalIgnoreCase)
                    ? " target=\"_blank\" rel=\"noopener noreferrer\""
                    : string.Empty;
                token = $"<a href=\"{safeUrl}\"{attrs}>{token}</a>";
            }

            sb.Append(token);
        }

        return sb.ToString().Trim();
    }

    private static string RenderRunsMarkdown(List<WordRunModel> runs, WordPressCopyOptions options, ref int imageCounter)
    {
        var sb = new StringBuilder();
        foreach (WordRunModel run in runs)
        {
            if (run.InlineImage != null)
            {
                if (options.KeepImages)
                {
                    imageCounter++;
                    sb.Append($"📷 [画像{imageCounter}: ここにWordPressメディアから画像を挿入]");
                }
                continue;
            }

            if (run.IsPageBreak) continue;
            if (run.IsLineBreak) { sb.Append("  \n"); continue; }
            if (run.IsTab) { sb.Append(" "); continue; }
            if (string.IsNullOrEmpty(run.Text)) continue;

            string token = run.Text;
            if (run.IsStrikeThrough) token = $"~~{token}~~";
            if (run.IsItalic) token = $"*{token}*";
            if (run.IsBold) token = $"**{token}**";
            if (!string.IsNullOrWhiteSpace(run.HyperlinkUrl))
            {
                token = $"[{token}]({run.HyperlinkUrl.Trim()})";
            }

            sb.Append(token);
        }

        return sb.ToString().Trim();
    }

    private static void AppendTable(
        WordTableModel tbl,
        WordPressCopyOptions options,
        StringBuilder htmlSb,
        StringBuilder mdSb,
        StringBuilder plainSb,
        ref int blockCount)
    {
        if (tbl.Rows.Count == 0) return;

        htmlSb.AppendLine("<table>");
        for (int r = 0; r < tbl.Rows.Count; r++)
        {
            if (r == 0) htmlSb.AppendLine("<thead>");
            else if (r == 1) htmlSb.AppendLine("<tbody>");

            htmlSb.Append("<tr>");
            var rowTextCells = new List<string>();
            foreach (WordTableCellModel cell in tbl.Rows[r])
            {
                if (cell.IsMergedContinuation) continue;
                string tag = r == 0 ? "th" : "td";
                string attrs = string.Empty;
                if (cell.ColSpan > 1) attrs += $" colspan=\"{cell.ColSpan}\"";
                if (cell.RowSpan > 1) attrs += $" rowspan=\"{cell.RowSpan}\"";

                string cellText = cell.Text.Trim();
                htmlSb.Append($"<{tag}{attrs}>{WebUtility.HtmlEncode(cellText)}</{tag}>");
                rowTextCells.Add(cellText);
            }

            htmlSb.AppendLine("</tr>");
            if (r == 0) htmlSb.AppendLine("</thead>");

            mdSb.Append("| ").Append(string.Join(" | ", rowTextCells)).AppendLine(" |");
            if (r == 0 && rowTextCells.Count > 0)
            {
                mdSb.Append("| ").Append(string.Join(" | ", rowTextCells.Select(_ => "---"))).AppendLine(" |");
            }

            plainSb.AppendLine(string.Join("\t", rowTextCells));
        }

        if (tbl.Rows.Count > 1) htmlSb.AppendLine("</tbody>");
        htmlSb.AppendLine("</table>\n");
        mdSb.AppendLine();
        plainSb.AppendLine();
        blockCount++;
    }

    private static void AppendStandaloneImage(
        string contentType,
        WordPressCopyOptions options,
        StringBuilder htmlSb,
        StringBuilder mdSb,
        StringBuilder plainSb,
        ref int blockCount,
        ref int imageCounter)
    {
        if (!options.KeepImages) return;

        imageCounter++;
        string text = $"📷 [画像{imageCounter}: ここにWordPressメディアから画像を挿入]";
        htmlSb.Append("<p>").Append(WebUtility.HtmlEncode(text)).AppendLine("</p>\n");
        mdSb.AppendLine(text).AppendLine();
        plainSb.AppendLine(text).AppendLine();
        blockCount++;
    }
}

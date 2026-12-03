using System.Globalization;
using System.Windows;
using System.Windows.Media;
using KanoAyuOffice.Core.Models;

namespace KanoAyuOffice.Core.Word.Layout;

public static class LayoutEngine
{
    private const double PtToPx = 96.0 / 72.0;

    private static PageLayout CreatePageLayout(WordSectionModel section, int pageNum)
    {
        var page = new PageLayout
        {
            PageNumber = pageNum,
            Width = section.PageWidthPt * PtToPx,
            Height = section.PageHeightPt * PtToPx,
            MarginTop = section.MarginTopPt * PtToPx,
            MarginBottom = section.MarginBottomPt * PtToPx,
            MarginLeft = section.MarginLeftPt * PtToPx,
            MarginRight = section.MarginRightPt * PtToPx,
            HeaderText = section.HeaderText,
            FooterText = section.FooterText,
            IsVerticalText = section.IsVerticalText,
            GridMode = section.GridMode,
            PageBackgroundHex = string.IsNullOrWhiteSpace(section.PageBackgroundHex) ? "FFFFFF" : section.PageBackgroundHex,
            HasPageBorder = section.HasPageBorder,
            WatermarkText = section.WatermarkText ?? string.Empty
        };

        if (section.GridMode is WordGridModeKind.Genko20x20 or WordGridModeKind.Genko20x10)
        {
            ConfigureGenkoMetrics(page, section);
        }

        return page;
    }

    private static void ConfigureGenkoMetrics(PageLayout page, WordSectionModel section)
    {
        int cols = section.GridMode == WordGridModeKind.Genko20x10 ? 10 : 20;
        const int rows = 20;
        page.GenkoCols = cols;
        page.GenkoRows = rows;

        double innerW = Math.Max(180, page.Width - page.MarginLeft - page.MarginRight);
        double innerH = Math.Max(180, page.Height - page.MarginTop - page.MarginBottom);

        if (section.IsVerticalText)
        {
            double maxByH = innerH / rows;
            double colUnits = cols + (cols - 1) * 0.32 + (cols >= 20 ? 0.65 : 0.0);
            double maxByW = innerW / colUnits;
            double cell = Math.Max(14.0, Math.Min(maxByH, maxByW));
            double ruby = cell * 0.32;
            double centerGap = cols >= 20 ? cell * 0.65 : 0.0;
            double totalW = cols * cell + (cols - 1) * ruby + centerGap;
            double totalH = rows * cell;

            page.GenkoCellPx = cell;
            page.GenkoRubyGapPx = ruby;
            page.GenkoCenterGapPx = centerGap;
            page.GenkoOriginX = page.MarginLeft + Math.Max(0, (innerW - totalW) / 2.0);
            page.GenkoOriginY = page.MarginTop + Math.Max(0, (innerH - totalH) / 2.0);
            return;
        }

        double hMaxW = innerW / rows;
        double hRowUnits = cols + (cols - 1) * 0.32;
        double hMaxH = innerH / hRowUnits;
        double hCell = Math.Max(14.0, Math.Min(hMaxW, hMaxH));
        double hRuby = hCell * 0.32;
        double hTotalW = rows * hCell;
        double hTotalH = cols * hCell + (cols - 1) * hRuby;

        page.GenkoCellPx = hCell;
        page.GenkoRubyGapPx = hRuby;
        page.GenkoCenterGapPx = 0;
        page.GenkoOriginX = page.MarginLeft + Math.Max(0, (innerW - hTotalW) / 2.0);
        page.GenkoOriginY = page.MarginTop + Math.Max(0, (innerH - hTotalH) / 2.0);
    }

    public static DocumentLayout CalculateLayout(WordDocumentModel doc)
    {
        if (doc.Section.GridMode is WordGridModeKind.Genko20x20 or WordGridModeKind.Genko20x10)
        {
            return LayoutGenkoYoshi(doc);
        }

        if (doc.Section.IsVerticalText)
        {
            return LayoutVerticalFlow(doc);
        }

        if (doc.Section.ColumnCount > 1)
        {
            return LayoutMultiColumn(doc);
        }

        var docLayout = new DocumentLayout();
        var currentPage = CreatePageLayout(doc.Section, 1);
        docLayout.Pages.Add(currentPage);

        double currentY = currentPage.MarginTop;

        PageLayout NewPage()
        {
            var next = CreatePageLayout(doc.Section, docLayout.Pages.Count + 1);
            docLayout.Pages.Add(next);
            currentY = next.MarginTop;
            return next;
        }

        for (int bIdx = 0; bIdx < doc.Blocks.Count; bIdx++)
        {
            var block = doc.Blocks[bIdx];
            if (block is WordParagraphModel para)
            {
                if (para.PageBreakBefore && currentPage.Blocks.Count > 0)
                {
                    currentPage = NewPage();
                }

                currentPage = LayoutParagraph(doc, para, bIdx, currentPage, ref currentY, NewPage);
            }
            else if (block is WordTableModel table)
            {
                currentPage = LayoutTable(table, bIdx, currentPage, ref currentY, NewPage);
            }
            else if (block is WordShapeModel shape)
            {
                currentPage = LayoutShape(shape, bIdx, currentPage, ref currentY, NewPage);
            }
            else if (block is WordImageModel img)
            {
                currentPage = LayoutImage(img, bIdx, currentPage, ref currentY, NewPage);
            }
            else if (block is WordWordArtModel wa)
            {
                currentPage = LayoutWordArt(wa, bIdx, currentPage, ref currentY, NewPage);
            }
        }

        int total = docLayout.Pages.Count;
        foreach (var page in docLayout.Pages)
        {
            page.TotalPages = total;
        }

        return docLayout;
    }

    private static PageLayout LayoutParagraph(
        WordDocumentModel doc,
        WordParagraphModel para,
        int blockIndex,
        PageLayout currentPage,
        ref double currentY,
        Func<PageLayout> newPage)
    {
        double indentLeft = para.IndentLeftPt * PtToPx;
        double indentRight = para.IndentRightPt * PtToPx;
        double firstLine = para.IndentFirstLinePt * PtToPx - para.IndentHangingPt * PtToPx;
        double baseLeft = currentPage.MarginLeft + indentLeft;
        double contentMaxWidth = Math.Max(40.0, currentPage.Width - currentPage.MarginLeft - currentPage.MarginRight - indentLeft - indentRight);

        double spacingBefore = para.SpacingBeforePt * PtToPx;
        double spacingAfter = para.SpacingAfterPt * PtToPx;
        double lineMult = para.LineSpacingRule == LineSpacingRuleKind.Auto && para.LineSpacingMultiplier > 0
            ? para.LineSpacingMultiplier
            : 1.15;

        currentY += spacingBefore;

        var lines = BuildParagraphLines(para, baseLeft, firstLine, contentMaxWidth, lineMult);
        var pLayout = new ParagraphLayout
        {
            X = baseLeft,
            Y = currentY,
            Width = contentMaxWidth,
            Alignment = para.Alignment,
            ShadingColorHex = para.ShadingColorHex,
            BottomBorderColorHex = para.BottomBorderColorHex,
            SourceBlockIndex = blockIndex
        };

        double pageBottom = currentPage.Height - currentPage.MarginBottom;

        for (int li = 0; li < lines.Count; li++)
        {
            var line = lines[li];
            bool forceBreakAfter = line.Runs.Any(r => r.Text == "\f");

            if (currentY + line.Height > pageBottom && pLayout.Lines.Count > 0)
            {
                pLayout.Height = currentY - pLayout.Y;
                currentPage.Blocks.Add(pLayout);

                currentPage = newPage();
                pageBottom = currentPage.Height - currentPage.MarginBottom;
                pLayout = new ParagraphLayout
                {
                    X = baseLeft,
                    Y = currentY,
                    Width = contentMaxWidth,
                    Alignment = para.Alignment,
                    ShadingColorHex = para.ShadingColorHex,
                    BottomBorderColorHex = para.BottomBorderColorHex,
                    SourceBlockIndex = blockIndex
                };
            }

            line.Y = currentY;
            ApplyHorizontalAlignment(line, baseLeft, li == 0 ? firstLine : 0, contentMaxWidth, para.Alignment, li == lines.Count - 1);
            foreach (var r in line.Runs) r.Y = currentY;

            pLayout.Lines.Add(line);
            currentY += line.Height;

            if (forceBreakAfter)
            {
                pLayout.Height = currentY - pLayout.Y;
                currentPage.Blocks.Add(pLayout);
                currentPage = newPage();
                pageBottom = currentPage.Height - currentPage.MarginBottom;
                pLayout = new ParagraphLayout
                {
                    X = baseLeft,
                    Y = currentY,
                    Width = contentMaxWidth,
                    Alignment = para.Alignment,
                    SourceBlockIndex = blockIndex
                };
            }
        }

        if (pLayout.Lines.Count > 0 || currentPage.Blocks.Count == 0)
        {
            pLayout.Height = Math.Max(14.0, currentY - pLayout.Y);
            currentPage.Blocks.Add(pLayout);
        }

        currentY += spacingAfter;
        if (currentY > currentPage.Height - currentPage.MarginBottom)
        {
            currentPage = newPage();
        }

        return currentPage;
    }

    private static List<LineLayout> BuildParagraphLines(
        WordParagraphModel para,
        double baseLeft,
        double firstLineDelta,
        double contentMaxWidth,
        double lineMult)
    {
        var lines = new List<LineLayout>();
        double firstLineX = baseLeft + firstLineDelta;
        double currentLineStartX = firstLineX;
        double currentMaxW = Math.Max(40.0, contentMaxWidth - firstLineDelta);
        var currentLine = new LineLayout { X = currentLineStartX };
        double cursorX = currentLineStartX;

        void CommitLine()
        {
            if (currentLine.Height <= 0) currentLine.Height = 14.0 * lineMult;
            else currentLine.Height *= lineMult;
            lines.Add(currentLine);
            currentLineStartX = baseLeft;
            currentMaxW = contentMaxWidth;
            currentLine = new LineLayout { X = currentLineStartX };
            cursorX = currentLineStartX;
        }

        if (para.IsBullet)
        {
            string marker = string.IsNullOrEmpty(para.ListMarkerText) ? "• " : para.ListMarkerText;
            var mRun = new WordRunModel
            {
                Text = marker,
                FontFamily = para.Runs.FirstOrDefault()?.FontFamily ?? "Yu Gothic UI",
                FontSizePt = para.Runs.FirstOrDefault()?.FontSizePt ?? 10.5
            };
            var mLayout = MeasureRunText(mRun, marker, cursorX, 0, -1, 0);
            currentLine.Runs.Add(mLayout);
            cursorX += mLayout.Width;
            currentLine.Width = cursorX - currentLineStartX;
            currentLine.Height = Math.Max(currentLine.Height, mLayout.Height);
        }

        for (int rIdx = 0; rIdx < para.Runs.Count; rIdx++)
        {
            var run = para.Runs[rIdx];
            if (run.IsPageBreak)
            {
                currentLine.Runs.Add(new RunLayout { Text = "\f", X = cursorX, Height = 14.0 });
                CommitLine();
                continue;
            }

            if (run.IsLineBreak)
            {
                CommitLine();
                continue;
            }

            string text = run.IsTab ? "    " : (run.Text ?? string.Empty);
            if (string.IsNullOrEmpty(text))
            {
                var emptyL = MeasureRunText(run, " ", cursorX, 0, rIdx, 0);
                emptyL.Text = string.Empty;
                emptyL.Width = 0;
                currentLine.Runs.Add(emptyL);
                currentLine.Height = Math.Max(currentLine.Height, emptyL.Height);
                continue;
            }

            int start = 0;
            while (start < text.Length)
            {
                double avail = (currentLineStartX + currentMaxW) - cursorX;
                int fitLen = FindMaxFitLength(run, text, start, avail);
                if (fitLen == 0 && cursorX > currentLineStartX)
                {
                    CommitLine();
                    continue;
                }

                if (fitLen <= 0) fitLen = 1;
                string seg = text.Substring(start, fitLen);
                var segLayout = MeasureRunText(run, seg, cursorX, 0, rIdx, start);
                currentLine.Runs.Add(segLayout);
                cursorX += segLayout.Width;
                currentLine.Width = cursorX - currentLineStartX;
                currentLine.Height = Math.Max(currentLine.Height, segLayout.Height);
                start += fitLen;

                if (start < text.Length)
                {
                    CommitLine();
                }
            }
        }

        if (currentLine.Runs.Count > 0 || lines.Count == 0)
        {
            if (currentLine.Height <= 0) currentLine.Height = 16.0;
            else currentLine.Height *= lineMult;
            lines.Add(currentLine);
        }

        return lines;
    }

    private static int FindMaxFitLength(WordRunModel run, string text, int start, double availableWidth)
    {
        int remaining = text.Length - start;
        var full = MeasureRunText(run, text.Substring(start), 0, 0, 0, 0);
        if (full.Width <= availableWidth) return remaining;

        int lo = 1;
        int hi = remaining;
        int best = 0;

        while (lo <= hi)
        {
            int mid = lo + (hi - lo) / 2;
            var test = MeasureRunText(run, text.Substring(start, mid), 0, 0, 0, 0);
            if (test.Width <= availableWidth)
            {
                best = mid;
                lo = mid + 1;
            }
            else
            {
                hi = mid - 1;
            }
        }

        return best;
    }

    private static void ApplyHorizontalAlignment(
        LineLayout line,
        double baseLeft,
        double firstLineDelta,
        double contentMaxWidth,
        TextAlignmentKind align,
        bool isLastLine)
    {
        double avail = contentMaxWidth - firstLineDelta;
        double shift = align switch
        {
            TextAlignmentKind.Center => Math.Max(0, (avail - line.Width) / 2.0),
            TextAlignmentKind.Right => Math.Max(0, avail - line.Width),
            _ => 0
        };

        if (shift > 0)
        {
            line.X += shift;
            foreach (var r in line.Runs) r.X += shift;
        }
        else if (align == TextAlignmentKind.Justify && !isLastLine && line.Runs.Count > 1 && avail > line.Width)
        {
            double extraPerGap = (avail - line.Width) / (line.Runs.Count - 1);
            for (int i = 1; i < line.Runs.Count; i++)
            {
                line.Runs[i].X += extraPerGap * i;
            }
        }
    }

    private static PageLayout LayoutTable(
        WordTableModel table,
        int blockIndex,
        PageLayout currentPage,
        ref double currentY,
        Func<PageLayout> newPage)
    {
        if (table.RowCount == 0 || table.ColumnCount == 0) return currentPage;

        double maxWidth = currentPage.Width - currentPage.MarginLeft - currentPage.MarginRight;
        var colWidthsPx = ComputeTableColumnWidths(table, maxWidth);

        var activeLayout = new TableLayout
        {
            X = currentPage.MarginLeft,
            Y = currentY,
            Width = maxWidth,
            ColumnCount = table.ColumnCount,
            SourceBlockIndex = blockIndex
        };

        for (int r = 0; r < table.Rows.Count; r++)
        {
            var srcRow = table.Rows[r];
            var cellLayouts = new List<CellLayout>();
            double rowHeight = r < table.RowHeightsPt.Count && table.RowHeightsPt[r] > 0
                ? table.RowHeightsPt[r] * PtToPx
                : 24.0;

            double cellX = currentPage.MarginLeft;
            int colIdx = 0;

            foreach (var cell in srcRow)
            {
                int span = Math.Max(1, cell.ColSpan);
                double cellW = 0;
                for (int s = 0; s < span && colIdx + s < colWidthsPx.Count; s++)
                {
                    cellW += colWidthsPx[colIdx + s];
                }

                if (cellW <= 0) cellW = maxWidth / Math.Max(1, table.ColumnCount);
                colIdx += span;

                var cellLines = new List<LineLayout>();
                double localY = 4.0;
                var paras = cell.Paragraphs.Count > 0 ? cell.Paragraphs : new List<WordParagraphModel>
                {
                    new() { Runs = { new WordRunModel { Text = cell.Text, IsBold = cell.IsBold, FontSizePt = 10.0 } } }
                };

                foreach (var cp in paras)
                {
                    var built = BuildParagraphLines(cp, cellX + 6.0, 0, Math.Max(20.0, cellW - 12.0), 1.1);
                    foreach (var ln in built)
                    {
                        ln.Y = localY;
                        foreach (var lr in ln.Runs) lr.Y = localY;
                        cellLines.Add(ln);
                        localY += ln.Height;
                    }
                }

                rowHeight = Math.Max(rowHeight, localY + 4.0);
                cellLayouts.Add(new CellLayout
                {
                    X = cellX,
                    Y = currentY,
                    Width = cellW,
                    Text = cell.Text,
                    BackgroundColorHex = cell.BackgroundColorHex,
                    IsBold = cell.IsBold,
                    ColSpan = span,
                    Lines = cellLines,
                    Borders = cell.Borders
                });

                cellX += cellW;
            }

            if (currentY + rowHeight > currentPage.Height - currentPage.MarginBottom && activeLayout.Rows.Count > 0)
            {
                activeLayout.RowCount = activeLayout.Rows.Count;
                activeLayout.Height = currentY - activeLayout.Y;
                currentPage.Blocks.Add(activeLayout);

                currentPage = newPage();
                activeLayout = new TableLayout
                {
                    X = currentPage.MarginLeft,
                    Y = currentY,
                    Width = maxWidth,
                    ColumnCount = table.ColumnCount,
                    SourceBlockIndex = blockIndex
                };
            }

            foreach (var cl in cellLayouts)
            {
                cl.Y = currentY;
                cl.Height = rowHeight;
                foreach (var ln in cl.Lines)
                {
                    ln.Y += currentY;
                    foreach (var lr in ln.Runs) lr.Y = ln.Y;
                }
            }

            activeLayout.Rows.Add(cellLayouts);
            currentY += rowHeight;
        }

        if (activeLayout.Rows.Count > 0)
        {
            activeLayout.RowCount = activeLayout.Rows.Count;
            activeLayout.Height = currentY - activeLayout.Y;
            currentPage.Blocks.Add(activeLayout);
        }

        currentY += 12.0;
        return currentPage;
    }

    private static List<double> ComputeTableColumnWidths(WordTableModel table, double maxWidth)
    {
        var list = new List<double>();
        if (table.ColumnWidthsPt.Count > 0)
        {
            foreach (double pt in table.ColumnWidthsPt) list.Add(pt * PtToPx);
            double sum = list.Sum();
            if (sum > maxWidth && sum > 0)
            {
                double scale = maxWidth / sum;
                for (int i = 0; i < list.Count; i++) list[i] *= scale;
            }

            return list;
        }

        double equalW = maxWidth / Math.Max(1, table.ColumnCount);
        for (int i = 0; i < table.ColumnCount; i++) list.Add(equalW);
        return list;
    }

    private static PageLayout LayoutShape(WordShapeModel shape, int idx, PageLayout currentPage, ref double currentY, Func<PageLayout> newPage)
    {
        double w = shape.WidthEmu / 914400.0 * 96.0;
        double h = shape.HeightEmu / 914400.0 * 96.0;
        if (currentY + h > currentPage.Height - currentPage.MarginBottom && currentPage.Blocks.Count > 0)
        {
            currentPage = newPage();
        }

        currentPage.Blocks.Add(new ShapeLayout
        {
            ShapeType = shape.ShapeType,
            X = currentPage.MarginLeft,
            Y = currentY,
            Width = w,
            Height = h,
            FillColorHex = shape.FillColorHex,
            OutlineColorHex = shape.OutlineColorHex,
            OutlineWidthPt = shape.OutlineWidthPt,
            Text = shape.Text,
            TextColorHex = shape.TextColorHex,
            FontSizePt = shape.FontSizePt,
            SourceBlockIndex = idx
        });
        currentY += h + 12.0;
        return currentPage;
    }

    private static PageLayout LayoutImage(WordImageModel img, int idx, PageLayout currentPage, ref double currentY, Func<PageLayout> newPage)
    {
        double w = img.WidthEmu / 914400.0 * 96.0;
        double h = img.HeightEmu / 914400.0 * 96.0;
        double maxW = currentPage.Width - currentPage.MarginLeft - currentPage.MarginRight;
        if (w > maxW && w > 0)
        {
            double ratio = maxW / w;
            w = maxW;
            h *= ratio;
        }

        if (currentY + h > currentPage.Height - currentPage.MarginBottom && currentPage.Blocks.Count > 0)
        {
            currentPage = newPage();
        }

        currentPage.Blocks.Add(new ImageLayout
        {
            ImageData = img.ImageData,
            ContentType = img.ContentType,
            X = currentPage.MarginLeft,
            Y = currentY,
            Width = w,
            Height = h,
            SourceBlockIndex = idx
        });
        currentY += h + 12.0;
        return currentPage;
    }

    private static PageLayout LayoutWordArt(WordWordArtModel wa, int idx, PageLayout currentPage, ref double currentY, Func<PageLayout> newPage)
    {
        double fontSizePx = wa.FontSizePt * PtToPx;
        var ft = new FormattedText(
            string.IsNullOrEmpty(wa.Text) ? "WordArt" : wa.Text,
            CultureInfo.CurrentUICulture,
            FlowDirection.LeftToRight,
            new Typeface(new FontFamily(wa.FontFamily), FontStyles.Normal, FontWeights.ExtraBold, FontStretches.Normal),
            fontSizePx,
            Brushes.Black,
            1.0);

        double waW = Math.Max(ft.Width + 20, 100);
        double waH = ft.Height + 20;
        double maxW = currentPage.Width - currentPage.MarginLeft - currentPage.MarginRight;

        if (currentY + waH > currentPage.Height - currentPage.MarginBottom && currentPage.Blocks.Count > 0)
        {
            currentPage = newPage();
        }

        double waX = currentPage.MarginLeft;
        if (wa.Alignment == TextAlignmentKind.Center) waX += Math.Max(0, (maxW - waW) / 2.0);
        else if (wa.Alignment == TextAlignmentKind.Right) waX += Math.Max(0, maxW - waW);

        currentPage.Blocks.Add(new WordArtLayout
        {
            Text = wa.Text,
            Preset = wa.Preset,
            FontSizePt = wa.FontSizePt,
            FontFamily = wa.FontFamily,
            FillColorHex = wa.FillColorHex,
            OutlineColorHex = wa.OutlineColorHex,
            OutlineThicknessPt = wa.OutlineThicknessPt,
            HasShadow = wa.HasShadow,
            Alignment = wa.Alignment,
            X = waX,
            Y = currentY,
            Width = waW,
            Height = waH,
            SourceBlockIndex = idx
        });
        currentY += waH + 16.0;
        return currentPage;
    }

    private static RunLayout MeasureRunText(WordRunModel run, string text, double x, double y, int runIndex, int charStart)
    {
        double scale = run.VerticalScript != VerticalScriptKind.Normal ? 0.65 : 1.0;
        double fontSizePx = run.FontSizePt * scale * PtToPx;

        var typeFace = new Typeface(
            new FontFamily(string.IsNullOrWhiteSpace(run.FontFamily) ? "Yu Gothic UI" : run.FontFamily),
            run.IsItalic ? FontStyles.Italic : FontStyles.Normal,
            run.IsBold ? FontWeights.Bold : FontWeights.Normal,
            FontStretches.Normal);

        var ft = new FormattedText(
            string.IsNullOrEmpty(text) ? " " : text,
            CultureInfo.CurrentUICulture,
            FlowDirection.LeftToRight,
            typeFace,
            fontSizePx,
            Brushes.Black,
            1.0);

        return new RunLayout
        {
            X = x,
            Y = y,
            Width = string.IsNullOrEmpty(text) ? 0 : ft.WidthIncludingTrailingWhitespace,
            Height = ft.Height / scale,
            Text = text,
            FontFamily = run.FontFamily,
            FontSizePt = run.FontSizePt,
            IsBold = run.IsBold,
            IsItalic = run.IsItalic,
            Underline = run.Underline,
            IsStrikeThrough = run.IsStrikeThrough,
            TextColorHex = run.TextColorHex,
            HighlightColorHex = run.HighlightColorHex,
            VerticalScript = run.VerticalScript,
            HyperlinkUrl = run.HyperlinkUrl,
            SourceRunIndex = runIndex,
            SourceCharStart = charStart
        };
    }

    private static DocumentLayout LayoutGenkoYoshi(WordDocumentModel doc)
    {
        var docLayout = new DocumentLayout();
        PageLayout page = CreatePageLayout(doc.Section, 1);
        docLayout.Pages.Add(page);

        bool vertical = doc.Section.IsVerticalText;
        int maxLines = page.GenkoCols;
        int maxChars = page.GenkoRows;
        int curLineIdx = 0;

        PageLayout NewGenkoPage()
        {
            var next = CreatePageLayout(doc.Section, docLayout.Pages.Count + 1);
            docLayout.Pages.Add(next);
            curLineIdx = 0;
            return next;
        }

        double GetColX(PageLayout p, int colIdx)
        {
            double frameRight = p.GenkoOriginX + p.GenkoCols * p.GenkoCellPx + (p.GenkoCols - 1) * p.GenkoRubyGapPx + p.GenkoCenterGapPx;
            double extraCenter = (p.GenkoCols >= 20 && colIdx >= 10) ? p.GenkoCenterGapPx : 0.0;
            return frameRight - (colIdx + 1) * p.GenkoCellPx - colIdx * p.GenkoRubyGapPx - extraCenter;
        }

        double GetRowY(PageLayout p, int rowIdx) => p.GenkoOriginY + rowIdx * (p.GenkoCellPx + p.GenkoRubyGapPx);

        for (int bIdx = 0; bIdx < doc.Blocks.Count; bIdx++)
        {
            if (doc.Blocks[bIdx] is not WordParagraphModel para)
            {
                continue;
            }

            if (para.PageBreakBefore && curLineIdx > 0)
            {
                page = NewGenkoPage();
            }

            var pLayout = new ParagraphLayout
            {
                X = page.GenkoOriginX,
                Y = page.GenkoOriginY,
                Width = page.Width - page.MarginLeft - page.MarginRight,
                Height = page.Height - page.MarginTop - page.MarginBottom,
                Alignment = para.Alignment,
                SourceBlockIndex = bIdx
            };

            int charSlot = 0;
            if (curLineIdx >= maxLines)
            {
                page = NewGenkoPage();
            }

            LineLayout curLine = CreateGenkoLine(page, curLineIdx, vertical, GetColX, GetRowY);

            void CommitGenkoLine()
            {
                pLayout.Lines.Add(curLine);
                curLineIdx++;
                charSlot = 0;

                if (curLineIdx >= maxLines)
                {
                    page.Blocks.Add(pLayout);
                    page = NewGenkoPage();
                    pLayout = new ParagraphLayout
                    {
                        X = page.GenkoOriginX,
                        Y = page.GenkoOriginY,
                        Width = page.Width - page.MarginLeft - page.MarginRight,
                        Height = page.Height - page.MarginTop - page.MarginBottom,
                        Alignment = para.Alignment,
                        SourceBlockIndex = bIdx
                    };
                }

                curLine = CreateGenkoLine(page, curLineIdx, vertical, GetColX, GetRowY);
            }

            double cellFontPt = Math.Max(8.0, (page.GenkoCellPx * 0.72) / PtToPx);

            for (int rIdx = 0; rIdx < para.Runs.Count; rIdx++)
            {
                WordRunModel run = para.Runs[rIdx];
                if (run.IsPageBreak)
                {
                    page.Blocks.Add(pLayout);
                    page = NewGenkoPage();
                    pLayout = new ParagraphLayout { X = page.GenkoOriginX, Y = page.GenkoOriginY, SourceBlockIndex = bIdx };
                    curLine = CreateGenkoLine(page, curLineIdx, vertical, GetColX, GetRowY);
                    continue;
                }

                if (run.IsLineBreak)
                {
                    CommitGenkoLine();
                    continue;
                }

                string text = run.IsTab ? "　" : (run.Text ?? string.Empty);
                if (string.IsNullOrEmpty(text))
                {
                    curLine.Runs.Add(new RunLayout
                    {
                        X = vertical ? curLine.X : page.GenkoOriginX + charSlot * page.GenkoCellPx,
                        Y = vertical ? page.GenkoOriginY + charSlot * page.GenkoCellPx : curLine.Y,
                        Width = vertical ? page.GenkoCellPx : 0,
                        Height = vertical ? 0 : page.GenkoCellPx,
                        Text = string.Empty,
                        FontFamily = string.IsNullOrWhiteSpace(run.FontFamily) ? "Yu Mincho" : run.FontFamily,
                        FontSizePt = cellFontPt,
                        IsVertical = vertical,
                        CharAdvancePx = page.GenkoCellPx,
                        SourceRunIndex = rIdx,
                        SourceCharStart = 0
                    });
                    continue;
                }

                int start = 0;
                while (start < text.Length)
                {
                    int room = Math.Max(1, maxChars - charSlot);
                    int take = Math.Min(room, text.Length - start);
                    string seg = text.Substring(start, take);

                    double rx = vertical ? curLine.X : page.GenkoOriginX + charSlot * page.GenkoCellPx;
                    double ry = vertical ? page.GenkoOriginY + charSlot * page.GenkoCellPx : curLine.Y;

                    curLine.Runs.Add(new RunLayout
                    {
                        X = rx,
                        Y = ry,
                        Width = vertical ? page.GenkoCellPx : take * page.GenkoCellPx,
                        Height = vertical ? take * page.GenkoCellPx : page.GenkoCellPx,
                        Text = seg,
                        FontFamily = string.IsNullOrWhiteSpace(run.FontFamily) ? "Yu Mincho" : run.FontFamily,
                        FontSizePt = Math.Min(cellFontPt, run.FontSizePt > 0 ? run.FontSizePt : cellFontPt),
                        IsBold = run.IsBold,
                        IsItalic = run.IsItalic,
                        Underline = run.Underline,
                        IsStrikeThrough = run.IsStrikeThrough,
                        TextColorHex = run.TextColorHex,
                        HighlightColorHex = run.HighlightColorHex,
                        HyperlinkUrl = run.HyperlinkUrl,
                        IsVertical = vertical,
                        CharAdvancePx = page.GenkoCellPx,
                        SourceRunIndex = rIdx,
                        SourceCharStart = start
                    });

                    charSlot += take;
                    start += take;

                    if (charSlot >= maxChars && start < text.Length)
                    {
                        CommitGenkoLine();
                    }
                }
            }

            pLayout.Lines.Add(curLine);
            page.Blocks.Add(pLayout);
            curLineIdx++;
        }

        FinalizePageTotals(docLayout);
        return docLayout;
    }

    private static LineLayout CreateGenkoLine(
        PageLayout page,
        int lineIdx,
        bool vertical,
        Func<PageLayout, int, double> getColX,
        Func<PageLayout, int, double> getRowY)
    {
        if (vertical)
        {
            return new LineLayout
            {
                X = getColX(page, lineIdx),
                Y = page.GenkoOriginY,
                Width = page.GenkoCellPx,
                Height = page.GenkoRows * page.GenkoCellPx
            };
        }

        return new LineLayout
        {
            X = page.GenkoOriginX,
            Y = getRowY(page, lineIdx),
            Width = page.GenkoRows * page.GenkoCellPx,
            Height = page.GenkoCellPx
        };
    }

    private static DocumentLayout LayoutVerticalFlow(WordDocumentModel doc)
    {
        var docLayout = new DocumentLayout();
        PageLayout currentPage = CreatePageLayout(doc.Section, 1);
        docLayout.Pages.Add(currentPage);

        double currentX = currentPage.Width - currentPage.MarginRight;

        PageLayout NewVPage()
        {
            var next = CreatePageLayout(doc.Section, docLayout.Pages.Count + 1);
            docLayout.Pages.Add(next);
            currentX = next.Width - next.MarginRight;
            return next;
        }

        for (int bIdx = 0; bIdx < doc.Blocks.Count; bIdx++)
        {
            IWordBlockModel block = doc.Blocks[bIdx];

            if (block is WordParagraphModel para)
            {
                if (para.PageBreakBefore && currentPage.Blocks.Count > 0)
                {
                    currentPage = NewVPage();
                }

                currentPage = LayoutVerticalParagraph(para, bIdx, currentPage, ref currentX, NewVPage);
                continue;
            }

            double dummyY = currentPage.MarginTop;
            if (block is WordTableModel tbl)
            {
                currentPage = LayoutTable(tbl, bIdx, currentPage, ref dummyY, NewVPage);
                currentX = currentPage.MarginLeft - 1;
            }
            else if (block is WordImageModel img)
            {
                currentPage = LayoutImage(img, bIdx, currentPage, ref dummyY, NewVPage);
                currentX -= (img.WidthEmu / 914400.0 * 96.0) + 16;
            }
            else if (block is WordShapeModel shp)
            {
                currentPage = LayoutShape(shp, bIdx, currentPage, ref dummyY, NewVPage);
                currentX -= (shp.WidthEmu / 914400.0 * 96.0) + 16;
            }
            else if (block is WordWordArtModel wa)
            {
                currentPage = LayoutWordArt(wa, bIdx, currentPage, ref dummyY, NewVPage);
                currentX -= 60;
            }
        }

        FinalizePageTotals(docLayout);
        return docLayout;
    }

    private static PageLayout LayoutVerticalParagraph(
        WordParagraphModel para,
        int blockIdx,
        PageLayout currentPage,
        ref double currentX,
        Func<PageLayout> newPage)
    {
        double topStart = currentPage.MarginTop + para.IndentLeftPt * PtToPx;
        double firstTopDelta = para.IndentFirstLinePt * PtToPx;
        double bottomLimit = currentPage.Height - currentPage.MarginBottom - para.IndentRightPt * PtToPx;
        double maxColHeight = Math.Max(60.0, bottomLimit - topStart);

        double maxFontPt = para.Runs.Count > 0 ? para.Runs.Max(r => r.FontSizePt > 0 ? r.FontSizePt : 11.0) : 11.0;
        double lineMult = para.LineSpacingRule == LineSpacingRuleKind.Auto && para.LineSpacingMultiplier > 0
            ? para.LineSpacingMultiplier
            : 1.2;
        double colPitch = Math.Max(18.0, maxFontPt * PtToPx * lineMult * 1.35);

        double curX = currentX - para.SpacingBeforePt * PtToPx * 0.6;

        var pLayout = new ParagraphLayout
        {
            Y = topStart,
            Height = maxColHeight,
            Alignment = para.Alignment,
            ShadingColorHex = para.ShadingColorHex,
            SourceBlockIndex = blockIdx
        };

        bool isFirstCol = true;
        double colStartY = topStart + firstTopDelta;
        double cursorY = colStartY;

        if (curX - colPitch < currentPage.MarginLeft && currentPage.Blocks.Count > 0)
        {
            currentPage = newPage();
            curX = currentPage.Width - currentPage.MarginRight;
        }

        double colX = curX - colPitch;
        var curCol = new LineLayout { X = colX, Y = colStartY, Width = colPitch };

        void CommitColumn()
        {
            curCol.Height = Math.Max(16.0, cursorY - curCol.Y);
            ApplyVerticalAlignment(curCol, topStart, isFirstCol ? firstTopDelta : 0, maxColHeight, para.Alignment);
            pLayout.Lines.Add(curCol);

            curX -= colPitch;
            isFirstCol = false;

            if (curX - colPitch < currentPage.MarginLeft)
            {
                FinalizeVerticalParaBounds(pLayout);
                currentPage.Blocks.Add(pLayout);
                currentPage = newPage();
                curX = currentPage.Width - currentPage.MarginRight;
                pLayout = new ParagraphLayout { Y = topStart, Height = maxColHeight, Alignment = para.Alignment, SourceBlockIndex = blockIdx };
            }

            colX = curX - colPitch;
            colStartY = topStart;
            cursorY = colStartY;
            curCol = new LineLayout { X = colX, Y = colStartY, Width = colPitch };
        }

        if (para.IsBullet)
        {
            double adv = maxFontPt * PtToPx * 1.05;
            curCol.Runs.Add(new RunLayout
            {
                X = colX,
                Y = cursorY,
                Width = colPitch,
                Height = adv,
                Text = "・",
                FontFamily = para.Runs.FirstOrDefault()?.FontFamily ?? "Yu Mincho",
                FontSizePt = maxFontPt,
                IsVertical = true,
                CharAdvancePx = adv,
                SourceRunIndex = -1
            });
            cursorY += adv;
        }

        for (int rIdx = 0; rIdx < para.Runs.Count; rIdx++)
        {
            WordRunModel run = para.Runs[rIdx];
            if (run.IsPageBreak)
            {
                FinalizeVerticalParaBounds(pLayout);
                currentPage.Blocks.Add(pLayout);
                currentPage = newPage();
                curX = currentPage.Width - currentPage.MarginRight;
                pLayout = new ParagraphLayout { Y = topStart, Height = maxColHeight, SourceBlockIndex = blockIdx };
                colX = curX - colPitch;
                cursorY = topStart;
                curCol = new LineLayout { X = colX, Y = topStart, Width = colPitch };
                continue;
            }

            if (run.IsLineBreak)
            {
                CommitColumn();
                continue;
            }

            double charAdv = Math.Max(10.0, run.FontSizePt * PtToPx * 1.06);
            string text = run.IsTab ? "　" : (run.Text ?? string.Empty);

            if (string.IsNullOrEmpty(text))
            {
                curCol.Runs.Add(new RunLayout
                {
                    X = colX,
                    Y = cursorY,
                    Width = colPitch,
                    Height = 0,
                    Text = string.Empty,
                    FontFamily = run.FontFamily,
                    FontSizePt = run.FontSizePt,
                    IsVertical = true,
                    CharAdvancePx = charAdv,
                    SourceRunIndex = rIdx,
                    SourceCharStart = 0
                });
                continue;
            }

            int start = 0;
            while (start < text.Length)
            {
                double availH = bottomLimit - cursorY;
                int fit = (int)Math.Floor(availH / charAdv);
                if (fit <= 0 && cursorY > colStartY)
                {
                    CommitColumn();
                    continue;
                }

                if (fit <= 0) fit = 1;
                int take = Math.Min(fit, text.Length - start);
                string seg = text.Substring(start, take);

                curCol.Runs.Add(new RunLayout
                {
                    X = colX,
                    Y = cursorY,
                    Width = colPitch,
                    Height = take * charAdv,
                    Text = seg,
                    FontFamily = run.FontFamily,
                    FontSizePt = run.FontSizePt,
                    IsBold = run.IsBold,
                    IsItalic = run.IsItalic,
                    Underline = run.Underline,
                    IsStrikeThrough = run.IsStrikeThrough,
                    TextColorHex = run.TextColorHex,
                    HighlightColorHex = run.HighlightColorHex,
                    VerticalScript = run.VerticalScript,
                    HyperlinkUrl = run.HyperlinkUrl,
                    IsVertical = true,
                    CharAdvancePx = charAdv,
                    SourceRunIndex = rIdx,
                    SourceCharStart = start
                });

                cursorY += take * charAdv;
                start += take;

                if (start < text.Length)
                {
                    CommitColumn();
                }
            }
        }

        curCol.Height = Math.Max(16.0, cursorY - curCol.Y);
        ApplyVerticalAlignment(curCol, topStart, isFirstCol ? firstTopDelta : 0, maxColHeight, para.Alignment);
        pLayout.Lines.Add(curCol);
        FinalizeVerticalParaBounds(pLayout);
        currentPage.Blocks.Add(pLayout);

        curX -= colPitch + para.SpacingAfterPt * PtToPx * 0.5;
        if (curX - colPitch < currentPage.MarginLeft)
        {
            currentPage = newPage();
            curX = currentPage.Width - currentPage.MarginRight;
        }

        currentX = curX;
        return currentPage;
    }

    private static void ApplyVerticalAlignment(LineLayout col, double topStart, double firstDelta, double maxH, TextAlignmentKind align)
    {
        double avail = maxH - firstDelta;
        double shift = align switch
        {
            TextAlignmentKind.Center => Math.Max(0, (avail - col.Height) / 2.0),
            TextAlignmentKind.Right => Math.Max(0, avail - col.Height),
            _ => 0
        };

        if (shift <= 0) return;

        col.Y += shift;
        foreach (RunLayout r in col.Runs)
        {
            r.Y += shift;
        }
    }

    private static void FinalizeVerticalParaBounds(ParagraphLayout pLayout)
    {
        if (pLayout.Lines.Count == 0) return;

        double minX = pLayout.Lines.Min(l => l.X);
        double maxX = pLayout.Lines.Max(l => l.X + l.Width);
        pLayout.X = minX;
        pLayout.Width = Math.Max(16.0, maxX - minX);
    }

    private static DocumentLayout LayoutMultiColumn(WordDocumentModel doc)
    {
        int colCount = Math.Clamp(doc.Section.ColumnCount, 2, 3);
        const double colGap = 24.0;

        var docLayout = new DocumentLayout();
        PageLayout currentPage = CreatePageLayout(doc.Section, 1);
        docLayout.Pages.Add(currentPage);

        double innerW = Math.Max(120.0, currentPage.Width - currentPage.MarginLeft - currentPage.MarginRight);
        double colW = (innerW - colGap * (colCount - 1)) / colCount;
        int curCol = 0;
        double currentY = currentPage.MarginTop;

        PageLayout NextColumnOrPage()
        {
            curCol++;
            if (curCol >= colCount)
            {
                curCol = 0;
                currentPage = CreatePageLayout(doc.Section, docLayout.Pages.Count + 1);
                docLayout.Pages.Add(currentPage);
            }

            currentY = currentPage.MarginTop;
            return currentPage;
        }

        for (int bIdx = 0; bIdx < doc.Blocks.Count; bIdx++)
        {
            if (doc.Blocks[bIdx] is not WordParagraphModel para)
            {
                continue;
            }

            double colLeft = currentPage.MarginLeft + curCol * (colW + colGap);
            double lineMult = para.LineSpacingRule == LineSpacingRuleKind.Auto && para.LineSpacingMultiplier > 0
                ? para.LineSpacingMultiplier
                : 1.15;

            var lines = BuildParagraphLines(para, colLeft, para.IndentFirstLinePt * PtToPx, colW, lineMult);
            var pLayout = new ParagraphLayout
            {
                X = colLeft,
                Y = currentY,
                Width = colW,
                Alignment = para.Alignment,
                ShadingColorHex = para.ShadingColorHex,
                BottomBorderColorHex = para.BottomBorderColorHex,
                SourceBlockIndex = bIdx
            };

            double pageBottom = currentPage.Height - currentPage.MarginBottom;
            foreach (LineLayout line in lines)
            {
                if (currentY + line.Height > pageBottom && pLayout.Lines.Count > 0)
                {
                    pLayout.Height = currentY - pLayout.Y;
                    currentPage.Blocks.Add(pLayout);
                    currentPage = NextColumnOrPage();
                    colLeft = currentPage.MarginLeft + curCol * (colW + colGap);
                    double dx = colLeft - line.X;
                    line.X += dx;
                    foreach (var r in line.Runs) r.X += dx;

                    pLayout = new ParagraphLayout
                    {
                        X = colLeft,
                        Y = currentY,
                        Width = colW,
                        Alignment = para.Alignment,
                        SourceBlockIndex = bIdx
                    };
                }

                line.Y = currentY;
                foreach (var r in line.Runs) r.Y = currentY;
                pLayout.Lines.Add(line);
                currentY += line.Height;
            }

            pLayout.Height = Math.Max(14.0, currentY - pLayout.Y);
            currentPage.Blocks.Add(pLayout);
            currentY += para.SpacingAfterPt * PtToPx;
        }

        FinalizePageTotals(docLayout);
        return docLayout;
    }

    private static void FinalizePageTotals(DocumentLayout docLayout)
    {
        int total = docLayout.Pages.Count;
        foreach (PageLayout p in docLayout.Pages)
        {
            p.TotalPages = total;
        }
    }
}

using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using KanoAyuOffice.Core.Excel;
using KanoAyuOffice.Core.Word;
using KanoAyuOffice.Core.Word.Layout;

namespace KanoAyuOffice.UI.Controls;

public readonly record struct WordHitTestResult(int BlockIndex, int RunIndex, int CharOffset);

public sealed class DocumentPageCanvas : FrameworkElement
{
    private const double PtToPx = 96.0 / 72.0;
    private static readonly ConditionalWeakTable<byte[], BitmapSource> ImageCache = new();
    private static readonly Dictionary<string, Color> ColorCache = new(StringComparer.OrdinalIgnoreCase);

    public PageLayout? PageData
    {
        get => (PageLayout?)GetValue(PageDataProperty);
        set => SetValue(PageDataProperty, value);
    }

    public static readonly DependencyProperty PageDataProperty =
        DependencyProperty.Register(nameof(PageData), typeof(PageLayout), typeof(DocumentPageCanvas),
            new FrameworkPropertyMetadata(null, FrameworkPropertyMetadataOptions.AffectsRender | FrameworkPropertyMetadataOptions.AffectsMeasure));

    public bool HidePageChrome
    {
        get => (bool)GetValue(HidePageChromeProperty);
        set => SetValue(HidePageChromeProperty, value);
    }

    public static readonly DependencyProperty HidePageChromeProperty =
        DependencyProperty.Register(nameof(HidePageChrome), typeof(bool), typeof(DocumentPageCanvas),
            new FrameworkPropertyMetadata(false, FrameworkPropertyMetadataOptions.AffectsRender));

    public bool WarmPaperBackground
    {
        get => (bool)GetValue(WarmPaperBackgroundProperty);
        set => SetValue(WarmPaperBackgroundProperty, value);
    }

    public static readonly DependencyProperty WarmPaperBackgroundProperty =
        DependencyProperty.Register(nameof(WarmPaperBackground), typeof(bool), typeof(DocumentPageCanvas),
            new FrameworkPropertyMetadata(false, FrameworkPropertyMetadataOptions.AffectsRender));

    public Rect? CursorPosition
    {
        get => (Rect?)GetValue(CursorPositionProperty);
        set => SetValue(CursorPositionProperty, value);
    }

    public static readonly DependencyProperty CursorPositionProperty =
        DependencyProperty.Register(nameof(CursorPosition), typeof(Rect?), typeof(DocumentPageCanvas),
            new FrameworkPropertyMetadata(null, FrameworkPropertyMetadataOptions.AffectsRender));

    protected override Size MeasureOverride(Size availableSize)
    {
        return PageData == null
            ? new Size(793.7, 1122.5)
            : new Size(Math.Max(100, PageData.Width), Math.Max(100, PageData.Height));
    }

    protected override void OnRender(DrawingContext dc)
    {
        base.OnRender(dc);
        if (PageData == null) return;

        var pageRect = new Rect(0, 0, PageData.Width, PageData.Height);
        Brush paperBrush = WarmPaperBackground
            ? new SolidColorBrush(Color.FromRgb(255, 253, 247))
            : new SolidColorBrush(ParseColor(PageData.PageBackgroundHex, Colors.White));
        Pen? borderPen = HidePageChrome
            ? null
            : new Pen(new SolidColorBrush(Color.FromRgb(203, 213, 225)), 1.0);
        dc.DrawRectangle(paperBrush, borderPen, pageRect);

        if (PageData.GridMode != WordGridModeKind.None)
        {
            DrawGridOverlay(dc, PageData);
        }

        if (PageData.HasPageBorder && !HidePageChrome)
        {
            DrawPageBorderFrame(dc, PageData);
        }

        if (!string.IsNullOrWhiteSpace(PageData.WatermarkText))
        {
            DrawWatermark(dc, PageData);
        }

        if (!HidePageChrome && !WarmPaperBackground && PageData.GridMode == WordGridModeKind.None)
        {
            DrawMarginCropMarks(dc, PageData);
        }

        if (!HidePageChrome)
        {
            DrawHeaderFooter(dc, PageData);
        }

        foreach (var block in PageData.Blocks)
        {
            switch (block)
            {
                case ParagraphLayout para:
                    DrawParagraph(dc, para);
                    break;
                case TableLayout table:
                    DrawTable(dc, table);
                    break;
                case ShapeLayout shape:
                    DrawShape(dc, shape);
                    break;
                case ImageLayout img:
                    DrawImage(dc, img);
                    break;
                case WordArtLayout wa:
                    DrawWordArt(dc, wa);
                    break;
            }
        }

        if (CursorPosition.HasValue && !WarmPaperBackground)
        {
            var r = CursorPosition.Value;
            var caretPen = new Pen(new SolidColorBrush(Color.FromRgb(24, 90, 189)), 1.8);
            if (PageData.IsVerticalText)
            {
                dc.DrawLine(caretPen, new Point(r.X, r.Y), new Point(r.X + Math.Max(14, r.Width), r.Y));
            }
            else
            {
                dc.DrawLine(caretPen, new Point(r.X, r.Y), new Point(r.X, r.Y + Math.Max(14, r.Height)));
            }
        }
    }

    private static void DrawGridOverlay(DrawingContext dc, PageLayout page)
    {
        if (page.GridMode is WordGridModeKind.Genko20x20 or WordGridModeKind.Genko20x10)
        {
            DrawGenkoYoshiGrid(dc, page);
            return;
        }

        const double mmPx = 96.0 / 25.4;
        double minorStep = page.GridMode == WordGridModeKind.Squared10mm ? 10.0 * mmPx : 5.0 * mmPx;
        double majorStep = 10.0 * mmPx;

        double left = page.MarginLeft * 0.5;
        double right = page.Width - page.MarginRight * 0.5;
        double top = page.MarginTop * 0.5;
        double bottom = page.Height - page.MarginBottom * 0.5;

        var minorPen = new Pen(new SolidColorBrush(Color.FromRgb(207, 232, 245)), 0.55);
        var majorPen = new Pen(new SolidColorBrush(Color.FromRgb(147, 197, 224)), 0.9);
        minorPen.Freeze();
        majorPen.Freeze();

        int colIdx = 0;
        for (double x = left; x <= right + 0.5; x += minorStep)
        {
            bool isMajor = page.GridMode == WordGridModeKind.Squared10mm || colIdx % 2 == 0;
            dc.DrawLine(isMajor ? majorPen : minorPen, new Point(x, top), new Point(x, bottom));
            colIdx++;
        }

        int rowIdx = 0;
        for (double y = top; y <= bottom + 0.5; y += minorStep)
        {
            bool isMajor = page.GridMode == WordGridModeKind.Squared10mm || rowIdx % 2 == 0;
            dc.DrawLine(isMajor ? majorPen : minorPen, new Point(left, y), new Point(right, y));
            rowIdx++;
        }

        double maxMajorX = left + Math.Floor((right - left) / majorStep) * majorStep;
        double maxMajorY = top + Math.Floor((bottom - top) / majorStep) * majorStep;
        dc.DrawRectangle(null, majorPen, new Rect(left, top, Math.Max(10, maxMajorX - left), Math.Max(10, maxMajorY - top)));
    }

    private static void DrawGenkoYoshiGrid(DrawingContext dc, PageLayout page)
    {
        double cell = page.GenkoCellPx;
        if (cell <= 4.0) return;

        int cols = page.GenkoCols;
        int rows = page.GenkoRows;
        double ruby = page.GenkoRubyGapPx;
        double centerGap = page.GenkoCenterGapPx;

        var greenOuter = new Pen(new SolidColorBrush(Color.FromRgb(64, 138, 88)), 1.6);
        var greenInner = new Pen(new SolidColorBrush(Color.FromRgb(94, 162, 115)), 0.75);
        var greenFill = new SolidColorBrush(Color.FromRgb(74, 148, 98));
        greenOuter.Freeze();
        greenInner.Freeze();
        greenFill.Freeze();

        if (page.IsVerticalText)
        {
            double totalW = cols * cell + (cols - 1) * ruby + centerGap;
            double totalH = rows * cell;
            double x0 = page.GenkoOriginX;
            double y0 = page.GenkoOriginY;

            dc.DrawRectangle(null, greenOuter, new Rect(x0 - 4, y0 - 4, totalW + 8, totalH + 8));
            dc.DrawRectangle(null, greenInner, new Rect(x0, y0, totalW, totalH));

            double frameRight = x0 + totalW;
            for (int c = 0; c < cols; c++)
            {
                double extraCenter = (cols >= 20 && c >= 10) ? centerGap : 0.0;
                double cx = frameRight - (c + 1) * cell - c * ruby - extraCenter;
                dc.DrawRectangle(null, greenInner, new Rect(cx, y0, cell, totalH));

                for (int r = 1; r < rows; r++)
                {
                    double ry = y0 + r * cell;
                    dc.DrawLine(greenInner, new Point(cx, ry), new Point(cx + cell, ry));
                }
            }

            if (cols >= 20 && centerGap > 6.0)
            {
                double midX = x0 + 10 * cell + 9 * ruby + centerGap * 0.5;
                double midY = y0 + totalH * 0.5;
                var gyobi = new StreamGeometry();
                using (var g = gyobi.Open())
                {
                    g.BeginFigure(new Point(midX - centerGap * 0.36, midY - 12), true, true);
                    g.LineTo(new Point(midX + centerGap * 0.36, midY - 12), true, false);
                    g.LineTo(new Point(midX, midY - 2), true, false);
                    g.BeginFigure(new Point(midX - centerGap * 0.36, midY + 12), true, true);
                    g.LineTo(new Point(midX + centerGap * 0.36, midY + 12), true, false);
                    g.LineTo(new Point(midX, midY + 2), true, false);
                }
                gyobi.Freeze();
                dc.DrawGeometry(greenFill, null, gyobi);
            }

            return;
        }

        double hW = rows * cell;
        double hH = cols * cell + (cols - 1) * ruby;
        dc.DrawRectangle(null, greenOuter, new Rect(page.GenkoOriginX - 4, page.GenkoOriginY - 4, hW + 8, hH + 8));

        for (int r = 0; r < cols; r++)
        {
            double ry = page.GenkoOriginY + r * (cell + ruby);
            dc.DrawRectangle(null, greenInner, new Rect(page.GenkoOriginX, ry, hW, cell));
            for (int c = 1; c < rows; c++)
            {
                double cx = page.GenkoOriginX + c * cell;
                dc.DrawLine(greenInner, new Point(cx, ry), new Point(cx, ry + cell));
            }
        }
    }

    private static void DrawPageBorderFrame(DrawingContext dc, PageLayout page)
    {
        double pad = 12.0;
        var rect = new Rect(
            Math.Max(10, page.MarginLeft - pad),
            Math.Max(10, page.MarginTop - pad),
            Math.Max(40, page.Width - page.MarginLeft - page.MarginRight + pad * 2),
            Math.Max(40, page.Height - page.MarginTop - page.MarginBottom + pad * 2));

        var outer = new Pen(new SolidColorBrush(Color.FromRgb(71, 85, 105)), 1.4);
        var inner = new Pen(new SolidColorBrush(Color.FromRgb(148, 163, 184)), 0.8);
        dc.DrawRectangle(null, outer, rect);
        dc.DrawRectangle(null, inner, new Rect(rect.X + 3, rect.Y + 3, Math.Max(10, rect.Width - 6), Math.Max(10, rect.Height - 6)));
    }

    private static void DrawWatermark(DrawingContext dc, PageLayout page)
    {
        var tf = new Typeface(new FontFamily("Yu Gothic UI"), FontStyles.Normal, FontWeights.Bold, FontStretches.Normal);
        var brush = new SolidColorBrush(Color.FromArgb(42, 100, 116, 139));
        var ft = new FormattedText(page.WatermarkText, CultureInfo.CurrentUICulture, FlowDirection.LeftToRight, tf, 64.0, brush, 1.0);

        double cx = page.Width / 2.0;
        double cy = page.Height / 2.0;

        dc.PushTransform(new RotateTransform(-35.0, cx, cy));
        dc.DrawText(ft, new Point(cx - ft.Width / 2.0, cy - ft.Height / 2.0));
        dc.Pop();
    }

    private static void DrawMarginCropMarks(DrawingContext dc, PageLayout page)
    {
        var pen = new Pen(new SolidColorBrush(Color.FromRgb(218, 222, 228)), 0.8);
        double l = page.MarginLeft;
        double r = page.Width - page.MarginRight;
        double t = page.MarginTop;
        double b = page.Height - page.MarginBottom;
        const double len = 10;

        dc.DrawLine(pen, new Point(l - len, t), new Point(l, t));
        dc.DrawLine(pen, new Point(l, t - len), new Point(l, t));
        dc.DrawLine(pen, new Point(r, t), new Point(r + len, t));
        dc.DrawLine(pen, new Point(r, t - len), new Point(r, t));
        dc.DrawLine(pen, new Point(l - len, b), new Point(l, b));
        dc.DrawLine(pen, new Point(l, b), new Point(l, b + len));
        dc.DrawLine(pen, new Point(r, b), new Point(r + len, b));
        dc.DrawLine(pen, new Point(r, b), new Point(r, b + len));
    }

    private static void DrawHeaderFooter(DrawingContext dc, PageLayout page)
    {
        var tf = new Typeface(new FontFamily("Yu Gothic UI"), FontStyles.Normal, FontWeights.Normal, FontStretches.Normal);
        var muted = new SolidColorBrush(Color.FromRgb(107, 114, 128));

        if (!string.IsNullOrWhiteSpace(page.HeaderText))
        {
            string txt = FormatPageTokens(page.HeaderText, page);
            var ft = new FormattedText(txt, CultureInfo.CurrentUICulture, FlowDirection.LeftToRight, tf, 9.0 * PtToPx, muted, 1.0);
            dc.DrawText(ft, new Point(page.MarginLeft, Math.Max(14, page.MarginTop * 0.45)));
            dc.DrawLine(new Pen(new SolidColorBrush(Color.FromRgb(229, 231, 235)), 0.6),
                new Point(page.MarginLeft, page.MarginTop - 8),
                new Point(page.Width - page.MarginRight, page.MarginTop - 8));
        }

        if (!string.IsNullOrWhiteSpace(page.FooterText))
        {
            string txt = FormatPageTokens(page.FooterText, page);
            var ft = new FormattedText(txt, CultureInfo.CurrentUICulture, FlowDirection.LeftToRight, tf, 9.0 * PtToPx, muted, 1.0);
            double fy = page.Height - page.MarginBottom * 0.55;
            dc.DrawLine(new Pen(new SolidColorBrush(Color.FromRgb(229, 231, 235)), 0.6),
                new Point(page.MarginLeft, page.Height - page.MarginBottom + 8),
                new Point(page.Width - page.MarginRight, page.Height - page.MarginBottom + 8));
            dc.DrawText(ft, new Point(page.MarginLeft, fy));
        }
    }

    private static string FormatPageTokens(string text, PageLayout page) =>
        text.Replace("{Page}", page.PageNumber.ToString(), StringComparison.OrdinalIgnoreCase)
            .Replace("{TotalPages}", page.TotalPages.ToString(), StringComparison.OrdinalIgnoreCase);

    private static void DrawParagraph(DrawingContext dc, ParagraphLayout para)
    {
        if (!string.IsNullOrEmpty(para.ShadingColorHex) && para.Height > 0)
        {
            var bg = ParseColor(para.ShadingColorHex, Colors.Transparent);
            if (bg.A > 0)
            {
                dc.DrawRectangle(new SolidColorBrush(bg), null, new Rect(para.X - 2, para.Y, para.Width + 4, para.Height));
            }
        }

        foreach (var line in para.Lines)
        {
            foreach (var run in line.Runs)
            {
                DrawRun(dc, run);
            }
        }

        if (!string.IsNullOrEmpty(para.BottomBorderColorHex))
        {
            var bColor = ParseColor(para.BottomBorderColorHex, Colors.Gray);
            double lineY = para.Y + Math.Max(4, para.Height) - 2;
            dc.DrawLine(new Pen(new SolidColorBrush(bColor), 1.0), new Point(para.X, lineY), new Point(para.X + para.Width, lineY));
        }
    }

    private static void DrawRun(DrawingContext dc, RunLayout run)
    {
        if (string.IsNullOrEmpty(run.Text) || run.Text == "\f") return;

        if (run.IsVertical)
        {
            DrawVerticalRun(dc, run);
            return;
        }

        if (run.CharAdvancePx > 0)
        {
            DrawHorizontalCellRun(dc, run);
            return;
        }

        if (!string.IsNullOrEmpty(run.HighlightColorHex))
        {
            var hColor = ParseColor(run.HighlightColorHex, Colors.Yellow);
            dc.DrawRectangle(new SolidColorBrush(hColor), null, new Rect(run.X, run.Y, run.Width, run.Height));
        }

        double scale = run.VerticalScript != VerticalScriptKind.Normal ? 0.65 : 1.0;
        double fontSizePx = Math.Max(1.0, run.FontSizePt * scale * PtToPx);
        double drawY = run.Y;
        if (run.VerticalScript == VerticalScriptKind.Subscript) drawY += run.Height * 0.3;

        string hexColor = !string.IsNullOrEmpty(run.HyperlinkUrl) && run.TextColorHex == "000000" ? "0563C1" : run.TextColorHex;
        var brush = new SolidColorBrush(ParseColor(hexColor, Colors.Black));

        var typeFace = new Typeface(
            new FontFamily(string.IsNullOrWhiteSpace(run.FontFamily) ? "Yu Gothic UI" : run.FontFamily),
            run.IsItalic ? FontStyles.Italic : FontStyles.Normal,
            run.IsBold ? FontWeights.Bold : FontWeights.Normal,
            FontStretches.Normal);

        var ft = new FormattedText(run.Text, CultureInfo.CurrentUICulture, FlowDirection.LeftToRight, typeFace, fontSizePx, brush, 1.0);
        dc.DrawText(ft, new Point(run.X, drawY));

        var underline = !string.IsNullOrEmpty(run.HyperlinkUrl) && run.Underline == UnderlineKind.None
            ? UnderlineKind.Single
            : run.Underline;

        if (underline != UnderlineKind.None)
        {
            double uy = run.Y + run.Height - 2.0;
            var pen = new Pen(brush, 1.0);
            if (underline == UnderlineKind.Dotted) pen.DashStyle = DashStyles.Dot;
            dc.DrawLine(pen, new Point(run.X, uy), new Point(run.X + run.Width, uy));
            if (underline == UnderlineKind.Double)
            {
                dc.DrawLine(pen, new Point(run.X, uy + 2.0), new Point(run.X + run.Width, uy + 2.0));
            }
        }

        if (run.IsStrikeThrough)
        {
            double sy = run.Y + run.Height * 0.5;
            dc.DrawLine(new Pen(brush, 1.0), new Point(run.X, sy), new Point(run.X + run.Width, sy));
        }
    }

    private static void DrawHorizontalCellRun(DrawingContext dc, RunLayout run)
    {
        double fontPx = Math.Max(8.0, run.FontSizePt * PtToPx);
        double adv = run.CharAdvancePx;
        var brush = new SolidColorBrush(ParseColor(run.TextColorHex, Colors.Black));
        var typeFace = new Typeface(
            new FontFamily(string.IsNullOrWhiteSpace(run.FontFamily) ? "Yu Mincho" : run.FontFamily),
            run.IsItalic ? FontStyles.Italic : FontStyles.Normal,
            run.IsBold ? FontWeights.Bold : FontWeights.Normal,
            FontStretches.Normal);

        for (int i = 0; i < run.Text.Length; i++)
        {
            var ft = new FormattedText(run.Text[i].ToString(), CultureInfo.CurrentUICulture, FlowDirection.LeftToRight, typeFace, fontPx, brush, 1.0);
            double cx = run.X + i * adv + adv / 2.0;
            double cy = run.Y + adv / 2.0;
            dc.DrawText(ft, new Point(cx - ft.Width / 2.0, cy - ft.Height / 2.0));
        }
    }

    private static void DrawVerticalRun(DrawingContext dc, RunLayout run)
    {
        if (!string.IsNullOrEmpty(run.HighlightColorHex))
        {
            var hColor = ParseColor(run.HighlightColorHex, Colors.Yellow);
            dc.DrawRectangle(new SolidColorBrush(hColor), null, new Rect(run.X, run.Y, run.Width, run.Height));
        }

        double fontPx = Math.Max(8.0, run.FontSizePt * PtToPx);
        double adv = run.CharAdvancePx > 0 ? run.CharAdvancePx : fontPx * 1.05;
        string hexColor = !string.IsNullOrEmpty(run.HyperlinkUrl) && run.TextColorHex == "000000" ? "0563C1" : run.TextColorHex;
        var brush = new SolidColorBrush(ParseColor(hexColor, Colors.Black));

        var typeFace = new Typeface(
            new FontFamily(string.IsNullOrWhiteSpace(run.FontFamily) ? "Yu Mincho" : run.FontFamily),
            run.IsItalic ? FontStyles.Italic : FontStyles.Normal,
            run.IsBold ? FontWeights.Bold : FontWeights.Normal,
            FontStretches.Normal);

        for (int i = 0; i < run.Text.Length; i++)
        {
            char rawCh = run.Text[i];
            double cellTop = run.Y + i * adv;
            double cellCenterX = run.X + run.Width / 2.0;
            double cellCenterY = cellTop + adv / 2.0;

            bool rotate90 = ShouldRotateInVertical(rawCh);
            string glyph = MapVerticalChar(rawCh);
            var ft = new FormattedText(glyph, CultureInfo.CurrentUICulture, FlowDirection.LeftToRight, typeFace, fontPx, brush, 1.0);

            if (rotate90)
            {
                dc.PushTransform(new RotateTransform(90.0, cellCenterX, cellCenterY));
                dc.DrawText(ft, new Point(cellCenterX - ft.Width / 2.0, cellCenterY - ft.Height / 2.0));
                dc.Pop();
                continue;
            }

            double dx = 0;
            double dy = 0;
            if (IsVerticalPunctuation(rawCh))
            {
                dx = fontPx * 0.30;
                dy = -fontPx * 0.28;
            }
            else if (IsSmallKana(rawCh))
            {
                dx = fontPx * 0.10;
                dy = -fontPx * 0.08;
            }

            dc.DrawText(ft, new Point(cellCenterX - ft.Width / 2.0 + dx, cellCenterY - ft.Height / 2.0 + dy));
        }

        if (run.Underline != UnderlineKind.None || !string.IsNullOrEmpty(run.HyperlinkUrl))
        {
            double ux = run.X + run.Width - 2.0;
            dc.DrawLine(new Pen(brush, 1.0), new Point(ux, run.Y), new Point(ux, run.Y + run.Height));
        }

        if (run.IsStrikeThrough)
        {
            double sx = run.X + run.Width * 0.5;
            dc.DrawLine(new Pen(brush, 1.0), new Point(sx, run.Y), new Point(sx, run.Y + run.Height));
        }
    }

    private static string MapVerticalChar(char ch) => ch switch
    {
        '「' => "﹁",
        '」' => "﹂",
        '『' => "﹃",
        '』' => "﹄",
        '（' or '(' => "︵",
        '）' or ')' => "︶",
        '【' => "︻",
        '】' => "︼",
        '〈' => "︿",
        '〉' => "﹀",
        '《' => "︽",
        '》' => "︾",
        '［' or '[' => "﹇",
        '］' or ']' => "﹈",
        '｛' or '{' => "︷",
        '｝' or '}' => "︸",
        '…' => "⋮",
        '‥' => "︰",
        _ => ch.ToString()
    };

    private static bool ShouldRotateInVertical(char ch)
    {
        if (ch is 'ー' or '〜' or '～' or '―' or '—' or '‐' or '-' or '＝' or '=' or '：' or ':' or '；' or ';' or '→' or '←')
        {
            return true;
        }

        return ch >= '!' && ch <= '~' && ch is not '(' and not ')' and not '[' and not ']' and not '{' and not '}';
    }

    private static bool IsVerticalPunctuation(char ch) => ch is '。' or '、' or '．' or '，';

    private static bool IsSmallKana(char ch) =>
        ch is 'ぁ' or 'ぃ' or 'ぅ' or 'ぇ' or 'ぉ' or 'っ' or 'ゃ' or 'ゅ' or 'ょ' or 'ゎ'
           or 'ァ' or 'ィ' or 'ゥ' or 'ェ' or 'ォ' or 'ッ' or 'ャ' or 'ュ' or 'ョ' or 'ヮ' or 'ヵ' or 'ヶ';

    private static void DrawTable(DrawingContext dc, TableLayout table)
    {
        foreach (var row in table.Rows)
        {
            foreach (var cell in row)
            {
                var cellRect = new Rect(cell.X, cell.Y, Math.Max(1, cell.Width), Math.Max(1, cell.Height));
                if (!string.IsNullOrEmpty(cell.BackgroundColorHex) &&
                    !cell.BackgroundColorHex.Equals("FFFFFF", StringComparison.OrdinalIgnoreCase))
                {
                    var bg = ParseColor(cell.BackgroundColorHex, Colors.White);
                    dc.DrawRectangle(new SolidColorBrush(bg), null, cellRect);
                }

                dc.PushClip(new RectangleGeometry(cellRect));
                foreach (var line in cell.Lines)
                {
                    foreach (var run in line.Runs)
                    {
                        DrawRun(dc, run);
                    }
                }
                dc.Pop();

                DrawBorderSide(dc, cell.Borders.Top, cellRect.TopLeft, cellRect.TopRight);
                DrawBorderSide(dc, cell.Borders.Bottom, cellRect.BottomLeft, cellRect.BottomRight);
                DrawBorderSide(dc, cell.Borders.Left, cellRect.TopLeft, cellRect.BottomLeft);
                DrawBorderSide(dc, cell.Borders.Right, cellRect.TopRight, cellRect.BottomRight);
            }
        }
    }

    private static void DrawBorderSide(DrawingContext dc, WordBorderSideModel side, Point p1, Point p2)
    {
        if (side.Style == CellBorderStyleKind.None) return;

        double thickness = Math.Max(0.7, side.WidthPt * PtToPx);
        if (side.Style == CellBorderStyleKind.Medium) thickness = Math.Max(thickness, 1.8);
        else if (side.Style == CellBorderStyleKind.Thick) thickness = Math.Max(thickness, 2.8);

        var pen = new Pen(new SolidColorBrush(ParseColor(side.ColorHex, Color.FromRgb(160, 160, 160))), thickness);
        if (side.Style == CellBorderStyleKind.Dashed) pen.DashStyle = DashStyles.Dash;
        else if (side.Style == CellBorderStyleKind.Dotted) pen.DashStyle = DashStyles.Dot;

        dc.DrawLine(pen, p1, p2);
    }

    private static void DrawShape(DrawingContext dc, ShapeLayout shape)
    {
        var rect = new Rect(shape.X, shape.Y, Math.Max(4, shape.Width), Math.Max(4, shape.Height));
        Brush? fill = shape.FillColorHex.Equals("Transparent", StringComparison.OrdinalIgnoreCase)
            ? Brushes.Transparent
            : new SolidColorBrush(ParseColor(shape.FillColorHex, Colors.White));
        var stroke = new Pen(new SolidColorBrush(ParseColor(shape.OutlineColorHex, Colors.Black)), Math.Max(0.75, shape.OutlineWidthPt * PtToPx));

        switch (shape.ShapeType)
        {
            case ShapeTypeKind.Ellipse:
                dc.DrawEllipse(fill, stroke, new Point(rect.X + rect.Width / 2, rect.Y + rect.Height / 2), rect.Width / 2, rect.Height / 2);
                break;
            case ShapeTypeKind.RoundedRectangle:
                dc.DrawRoundedRectangle(fill, stroke, rect, 10, 10);
                break;
            case ShapeTypeKind.Line:
                dc.DrawLine(stroke, new Point(rect.Left, rect.Top + rect.Height / 2), new Point(rect.Right, rect.Top + rect.Height / 2));
                break;
            case ShapeTypeKind.Triangle:
            {
                var geo = new StreamGeometry();
                using (var g = geo.Open())
                {
                    g.BeginFigure(new Point(rect.Left + rect.Width / 2, rect.Top), true, true);
                    g.LineTo(new Point(rect.Right, rect.Bottom), true, false);
                    g.LineTo(new Point(rect.Left, rect.Bottom), true, false);
                }
                geo.Freeze();
                dc.DrawGeometry(fill, stroke, geo);
                break;
            }
            case ShapeTypeKind.RightArrow:
            {
                var geo = new StreamGeometry();
                using (var g = geo.Open())
                {
                    g.BeginFigure(new Point(rect.Left, rect.Top + rect.Height * 0.25), true, true);
                    g.LineTo(new Point(rect.Left + rect.Width * 0.6, rect.Top + rect.Height * 0.25), true, false);
                    g.LineTo(new Point(rect.Left + rect.Width * 0.6, rect.Top), true, false);
                    g.LineTo(new Point(rect.Right, rect.Top + rect.Height * 0.5), true, false);
                    g.LineTo(new Point(rect.Left + rect.Width * 0.6, rect.Bottom), true, false);
                    g.LineTo(new Point(rect.Left + rect.Width * 0.6, rect.Top + rect.Height * 0.75), true, false);
                    g.LineTo(new Point(rect.Left, rect.Top + rect.Height * 0.75), true, false);
                }
                geo.Freeze();
                dc.DrawGeometry(fill, stroke, geo);
                break;
            }
            default:
                dc.DrawRectangle(fill, stroke, rect);
                break;
        }

        if (!string.IsNullOrWhiteSpace(shape.Text))
        {
            var ft = new FormattedText(
                shape.Text,
                CultureInfo.CurrentUICulture,
                FlowDirection.LeftToRight,
                new Typeface("Yu Gothic UI"),
                Math.Max(8, shape.FontSizePt * PtToPx),
                new SolidColorBrush(ParseColor(shape.TextColorHex, Colors.Black)),
                1.0)
            {
                MaxTextWidth = Math.Max(10, rect.Width - 12),
                TextAlignment = TextAlignment.Center
            };
            dc.DrawText(ft, new Point(rect.Left + 6, rect.Top + Math.Max(2, (rect.Height - ft.Height) / 2)));
        }
    }

    private static void DrawImage(DrawingContext dc, ImageLayout img)
    {
        if (img.ImageData == null || img.ImageData.Length == 0) return;
        try
        {
            var bmp = ImageCache.GetValue(img.ImageData, bytes =>
            {
                var bi = new BitmapImage();
                bi.BeginInit();
                bi.StreamSource = new MemoryStream(bytes);
                bi.CacheOption = BitmapCacheOption.OnLoad;
                bi.EndInit();
                bi.Freeze();
                return bi;
            });
            dc.DrawImage(bmp, new Rect(img.X, img.Y, img.Width, img.Height));
        }
        catch
        {
        }
    }

    /// <summary>
    /// Resolves brush, outline, shadow color, and wave-curve flag for a 12-style WordArt preset.
    /// </summary>
    public static (Brush Fill, Color Outline, Color Shadow, bool IsWave) GetWordArtStyle(
        WordArtPresetKind preset,
        string customFillHex,
        string customOutlineHex)
    {
        return preset switch
        {
            WordArtPresetKind.Rainbow => (
                new LinearGradientBrush(
                    new GradientStopCollection
                    {
                        new(Colors.Red, 0.0),
                        new(Colors.Orange, 0.25),
                        new(Colors.SeaGreen, 0.5),
                        new(Colors.DodgerBlue, 0.75),
                        new(Colors.Purple, 1.0)
                    }, 0.0),
                Color.FromRgb(30, 58, 138),
                Color.FromArgb(95, 0, 0, 0),
                false),

            WordArtPresetKind.Gold3D => (
                new LinearGradientBrush(
                    new GradientStopCollection
                    {
                        new(Color.FromRgb(255, 248, 200), 0.0),
                        new(Color.FromRgb(245, 158, 11), 0.55),
                        new(Color.FromRgb(146, 64, 14), 1.0)
                    }, 90.0),
                Color.FromRgb(120, 53, 15),
                Color.FromArgb(145, 120, 53, 15),
                false),

            WordArtPresetKind.NeonBlue => (
                new LinearGradientBrush(Color.FromRgb(56, 189, 248), Color.FromRgb(29, 78, 216), 45.0),
                Color.FromRgb(14, 165, 233),
                Color.FromArgb(115, 56, 189, 248),
                false),

            WordArtPresetKind.ArchWave => (
                new LinearGradientBrush(Color.FromRgb(59, 130, 246), Color.FromRgb(67, 56, 202), 30.0),
                Color.FromRgb(30, 58, 138),
                Color.FromArgb(90, 30, 58, 138),
                true),

            WordArtPresetKind.SilverOutline => (
                new LinearGradientBrush(
                    new GradientStopCollection
                    {
                        new(Colors.White, 0.0),
                        new(Color.FromRgb(203, 213, 225), 0.55),
                        new(Color.FromRgb(100, 116, 139), 1.0)
                    }, 90.0),
                Color.FromRgb(51, 65, 85),
                Color.FromArgb(90, 15, 23, 42),
                false),

            WordArtPresetKind.FireSunset => (
                new LinearGradientBrush(
                    new GradientStopCollection
                    {
                        new(Color.FromRgb(253, 224, 71), 0.0),
                        new(Color.FromRgb(249, 115, 22), 0.5),
                        new(Color.FromRgb(220, 38, 38), 1.0)
                    }, 90.0),
                Color.FromRgb(153, 27, 27),
                Color.FromArgb(100, 127, 29, 29),
                false),

            WordArtPresetKind.EmeraldGlow => (
                new LinearGradientBrush(
                    new GradientStopCollection
                    {
                        new(Color.FromRgb(110, 231, 183), 0.0),
                        new(Color.FromRgb(16, 185, 129), 0.5),
                        new(Color.FromRgb(4, 120, 87), 1.0)
                    }, 90.0),
                Color.FromRgb(6, 78, 59),
                Color.FromArgb(110, 16, 185, 129),
                false),

            WordArtPresetKind.RoyalPurple => (
                new LinearGradientBrush(
                    new GradientStopCollection
                    {
                        new(Color.FromRgb(232, 121, 249), 0.0),
                        new(Color.FromRgb(147, 51, 234), 0.55),
                        new(Color.FromRgb(88, 28, 135), 1.0)
                    }, 45.0),
                Color.FromRgb(59, 7, 100),
                Color.FromArgb(100, 59, 7, 100),
                false),

            WordArtPresetKind.ClassicOutline => (
                new LinearGradientBrush(Colors.White, Color.FromRgb(226, 232, 240), 90.0),
                Color.FromRgb(30, 64, 175),
                Color.FromArgb(75, 51, 65, 85),
                false),

            WordArtPresetKind.ShadowBlack => (
                new LinearGradientBrush(Color.FromRgb(71, 85, 105), Color.FromRgb(15, 23, 42), 90.0),
                Color.FromRgb(203, 213, 225),
                Color.FromArgb(150, 15, 23, 42),
                false),

            WordArtPresetKind.SakuraPink => (
                new LinearGradientBrush(
                    new GradientStopCollection
                    {
                        new(Color.FromRgb(252, 231, 243), 0.0),
                        new(Color.FromRgb(244, 114, 182), 0.55),
                        new(Color.FromRgb(190, 24, 93), 1.0)
                    }, 90.0),
                Color.FromRgb(131, 24, 67),
                Color.FromArgb(95, 190, 24, 93),
                false),

            WordArtPresetKind.OceanWave => (
                new LinearGradientBrush(
                    new GradientStopCollection
                    {
                        new(Color.FromRgb(45, 212, 191), 0.0),
                        new(Color.FromRgb(2, 132, 199), 0.55),
                        new(Color.FromRgb(30, 58, 138), 1.0)
                    }, 0.0),
                Color.FromRgb(15, 118, 110),
                Color.FromArgb(105, 2, 132, 199),
                true),

            _ => (
                new LinearGradientBrush(ParseColor(customFillHex, Colors.RoyalBlue), Colors.Navy, 45.0),
                ParseColor(customOutlineHex, Colors.DarkSlateBlue),
                Color.FromArgb(90, 0, 0, 0),
                false)
        };
    }

    private static void DrawWordArt(DrawingContext dc, WordArtLayout wa) => RenderWordArtCore(dc, wa);

    /// <summary>
    /// Renders styled WordArt text (gradients, outlines, 3D extrusion layers, and arch/wave curves).
    /// </summary>
    public static void RenderWordArtCore(DrawingContext dc, WordArtLayout wa)
    {
        string text = string.IsNullOrEmpty(wa.Text) ? "WordArt" : wa.Text;
        double fontSizePx = wa.FontSizePt * PtToPx;
        var tf = new Typeface(
            new FontFamily(string.IsNullOrWhiteSpace(wa.FontFamily) ? "Yu Gothic UI" : wa.FontFamily),
            FontStyles.Normal,
            FontWeights.ExtraBold,
            FontStretches.Normal);

        var (fillBrush, outlineColor, shadowColor, isWave) = GetWordArtStyle(wa.Preset, wa.FillColorHex, wa.OutlineColorHex);
        double strokeW = wa.Preset == WordArtPresetKind.ClassicOutline
            ? Math.Max(1.8, wa.OutlineThicknessPt)
            : Math.Max(1.0, wa.OutlineThicknessPt);
        var outlinePen = new Pen(new SolidColorBrush(outlineColor), strokeW);
        var origin = new Point(wa.X + 8, wa.Y + 6);

        if (isWave && text.Length > 1)
        {
            RenderCurvedWordArt(dc, text, tf, fontSizePx, origin, wa.Preset, fillBrush, outlinePen, shadowColor, wa.HasShadow);
            return;
        }

        var fullFt = new FormattedText(text, CultureInfo.CurrentUICulture, FlowDirection.LeftToRight, tf, fontSizePx, fillBrush, 1.0);
        if (wa.HasShadow)
        {
            DrawWordArtShadow(dc, fullFt, origin, wa.Preset, shadowColor);
        }

        var geo = fullFt.BuildGeometry(origin);
        dc.DrawGeometry(fillBrush, outlinePen, geo);
    }

    private static void DrawWordArtShadow(DrawingContext dc, FormattedText ft, Point origin, WordArtPresetKind preset, Color shadowColor)
    {
        bool is3D = preset is WordArtPresetKind.Gold3D or WordArtPresetKind.ShadowBlack;
        int layers = is3D ? 3 : 1;
        var shadowBrush = new SolidColorBrush(shadowColor);

        for (int i = layers; i >= 1; i--)
        {
            double offset = is3D ? i * 1.4 : 3.0;
            var sGeo = ft.BuildGeometry(new Point(origin.X + offset, origin.Y + offset));
            dc.DrawGeometry(shadowBrush, null, sGeo);
        }
    }

    private static void RenderCurvedWordArt(
        DrawingContext dc,
        string text,
        Typeface tf,
        double fontSizePx,
        Point origin,
        WordArtPresetKind preset,
        Brush fillBrush,
        Pen outlinePen,
        Color shadowColor,
        bool hasShadow)
    {
        double curX = origin.X;
        double amplitude = fontSizePx * (preset == WordArtPresetKind.OceanWave ? 0.16 : 0.22);
        double baseShift = amplitude * 0.55;
        int denom = Math.Max(1, text.Length - 1);
        var shadowBrush = new SolidColorBrush(shadowColor);

        for (int i = 0; i < text.Length; i++)
        {
            double t = (double)i / denom;
            double dy = preset == WordArtPresetKind.OceanWave
                ? Math.Sin(t * Math.PI * 2.0) * amplitude
                : -Math.Sin(t * Math.PI) * amplitude + baseShift;

            string ch = text[i].ToString();
            var cFt = new FormattedText(ch, CultureInfo.CurrentUICulture, FlowDirection.LeftToRight, tf, fontSizePx, fillBrush, 1.0);
            var charPt = new Point(curX, origin.Y + dy);

            if (hasShadow)
            {
                var sGeo = cFt.BuildGeometry(new Point(charPt.X + 2.5, charPt.Y + 2.5));
                dc.DrawGeometry(shadowBrush, null, sGeo);
            }

            var cGeo = cFt.BuildGeometry(charPt);
            dc.DrawGeometry(fillBrush, outlinePen, cGeo);
            curX += Math.Max(cFt.WidthIncludingTrailingWhitespace, fontSizePx * 0.28);
        }
    }

    public WordHitTestResult? HitTestPoint(Point pt)
    {
        if (PageData == null) return null;

        if (PageData.IsVerticalText)
        {
            return HitTestVertical(pt);
        }

        ParagraphLayout? closestPara = null;
        double bestDist = double.MaxValue;
        foreach (var blk in PageData.Blocks)
        {
            if (blk is ParagraphLayout p && p.Lines.Count > 0)
            {
                double dist = pt.Y < p.Y ? p.Y - pt.Y : (pt.Y > p.Y + p.Height ? pt.Y - (p.Y + p.Height) : 0);
                if (dist < bestDist)
                {
                    bestDist = dist;
                    closestPara = p;
                }
            }
        }

        if (closestPara == null) return null;

        LineLayout targetLine = closestPara.Lines[0];
        double lineDist = double.MaxValue;
        foreach (var ln in closestPara.Lines)
        {
            double d = pt.Y < ln.Y ? ln.Y - pt.Y : (pt.Y > ln.Y + ln.Height ? pt.Y - (ln.Y + ln.Height) : 0);
            if (d < lineDist)
            {
                lineDist = d;
                targetLine = ln;
            }
        }

        RunLayout? bestRun = null;
        double runDist = double.MaxValue;
        foreach (var r in targetLine.Runs)
        {
            if (r.SourceRunIndex < 0) continue;
            double d = pt.X < r.X ? r.X - pt.X : (pt.X > r.X + r.Width ? pt.X - (r.X + r.Width) : 0);
            if (d < runDist)
            {
                runDist = d;
                bestRun = r;
            }
        }

        if (bestRun == null)
        {
            return new WordHitTestResult(closestPara.SourceBlockIndex, 0, 0);
        }

        int charOffset = FindCharOffsetInRun(bestRun, pt.X);
        return new WordHitTestResult(closestPara.SourceBlockIndex, bestRun.SourceRunIndex, bestRun.SourceCharStart + charOffset);
    }

    private WordHitTestResult? HitTestVertical(Point pt)
    {
        if (PageData == null) return null;

        ParagraphLayout? bestPara = null;
        LineLayout? bestCol = null;
        double bestColDist = double.MaxValue;

        foreach (BlockLayout blk in PageData.Blocks)
        {
            if (blk is not ParagraphLayout p) continue;
            foreach (LineLayout col in p.Lines)
            {
                double d = pt.X < col.X ? col.X - pt.X : (pt.X > col.X + col.Width ? pt.X - (col.X + col.Width) : 0);
                if (d < bestColDist)
                {
                    bestColDist = d;
                    bestPara = p;
                    bestCol = col;
                }
            }
        }

        if (bestPara == null || bestCol == null) return null;

        RunLayout? bestRun = null;
        double bestRunDist = double.MaxValue;
        foreach (RunLayout r in bestCol.Runs)
        {
            if (r.SourceRunIndex < 0) continue;
            double d = pt.Y < r.Y ? r.Y - pt.Y : (pt.Y > r.Y + r.Height ? pt.Y - (r.Y + r.Height) : 0);
            if (d < bestRunDist)
            {
                bestRunDist = d;
                bestRun = r;
            }
        }

        if (bestRun == null)
        {
            return new WordHitTestResult(bestPara.SourceBlockIndex, 0, 0);
        }

        double adv = bestRun.CharAdvancePx > 0 ? bestRun.CharAdvancePx : Math.Max(10, bestRun.FontSizePt * PtToPx);
        int localOffset = Math.Clamp((int)Math.Round((pt.Y - bestRun.Y) / adv), 0, bestRun.Text.Length);
        return new WordHitTestResult(bestPara.SourceBlockIndex, bestRun.SourceRunIndex, bestRun.SourceCharStart + localOffset);
    }

    private static int FindCharOffsetInRun(RunLayout run, double clickX)
    {
        if (string.IsNullOrEmpty(run.Text) || clickX <= run.X) return 0;
        if (clickX >= run.X + run.Width) return run.Text.Length;

        var tf = new Typeface(
            new FontFamily(string.IsNullOrWhiteSpace(run.FontFamily) ? "Yu Gothic UI" : run.FontFamily),
            run.IsItalic ? FontStyles.Italic : FontStyles.Normal,
            run.IsBold ? FontWeights.Bold : FontWeights.Normal,
            FontStretches.Normal);
        double fontPx = Math.Max(1, run.FontSizePt * PtToPx);
        double relX = clickX - run.X;

        for (int i = 1; i <= run.Text.Length; i++)
        {
            var ft = new FormattedText(run.Text.Substring(0, i), CultureInfo.CurrentUICulture, FlowDirection.LeftToRight, tf, fontPx, Brushes.Black, 1.0);
            if (ft.WidthIncludingTrailingWhitespace >= relX)
            {
                return i;
            }
        }

        return run.Text.Length;
    }

    private static Color ParseColor(string? hex, Color fallback)
    {
        if (string.IsNullOrWhiteSpace(hex)) return fallback;
        string clean = hex.Trim().TrimStart('#');
        if (clean.Length != 6 && clean.Length != 8) return fallback;
        if (ColorCache.TryGetValue(clean, out var cached)) return cached;

        try
        {
            var c = (Color)ColorConverter.ConvertFromString("#" + clean);
            ColorCache[clean] = c;
            return c;
        }
        catch
        {
            return fallback;
        }
    }
}

using KanoAyuOffice.Core.Models;

namespace KanoAyuOffice.Core.Word.Layout;

public sealed class DocumentLayout
{
    public List<PageLayout> Pages { get; set; } = new();
}

public sealed class PageLayout
{
    public int PageNumber { get; set; } = 1;
    public int TotalPages { get; set; } = 1;
    public double Width { get; set; } = 793.7;
    public double Height { get; set; } = 1122.5;

    public double MarginLeft { get; set; } = 96.0;
    public double MarginTop { get; set; } = 96.0;
    public double MarginRight { get; set; } = 96.0;
    public double MarginBottom { get; set; } = 96.0;

    public string HeaderText { get; set; } = string.Empty;
    public string FooterText { get; set; } = string.Empty;

    public bool IsVerticalText { get; set; }
    public WordGridModeKind GridMode { get; set; } = WordGridModeKind.None;
    public string PageBackgroundHex { get; set; } = "FFFFFF";
    public bool HasPageBorder { get; set; }
    public string WatermarkText { get; set; } = string.Empty;

    public int GenkoCols { get; set; } = 20;
    public int GenkoRows { get; set; } = 20;
    public double GenkoCellPx { get; set; }
    public double GenkoRubyGapPx { get; set; }
    public double GenkoCenterGapPx { get; set; }
    public double GenkoOriginX { get; set; }
    public double GenkoOriginY { get; set; }

    public List<BlockLayout> Blocks { get; set; } = new();
}

public abstract class BlockLayout
{
    public double X { get; set; }
    public double Y { get; set; }
    public double Width { get; set; }
    public double Height { get; set; }
    public int SourceBlockIndex { get; set; } = -1;
}

public sealed class ParagraphLayout : BlockLayout
{
    public List<LineLayout> Lines { get; set; } = new();
    public TextAlignmentKind Alignment { get; set; } = TextAlignmentKind.Left;
    public string ShadingColorHex { get; set; } = string.Empty;
    public string BottomBorderColorHex { get; set; } = string.Empty;
}

public sealed class LineLayout
{
    public double X { get; set; }
    public double Y { get; set; }
    public double Width { get; set; }
    public double Height { get; set; }
    public double BaselineY { get; set; }
    public List<RunLayout> Runs { get; set; } = new();
}

public sealed class RunLayout
{
    public double X { get; set; }
    public double Y { get; set; }
    public double Width { get; set; }
    public double Height { get; set; }

    public string Text { get; set; } = string.Empty;
    public string FontFamily { get; set; } = "Calibri";
    public double FontSizePt { get; set; } = 11.0;
    public bool IsBold { get; set; }
    public bool IsItalic { get; set; }
    public UnderlineKind Underline { get; set; } = UnderlineKind.None;
    public bool IsStrikeThrough { get; set; }
    public string TextColorHex { get; set; } = "000000";
    public string HighlightColorHex { get; set; } = string.Empty;
    public VerticalScriptKind VerticalScript { get; set; } = VerticalScriptKind.Normal;
    public string HyperlinkUrl { get; set; } = string.Empty;
    public int SourceRunIndex { get; set; } = -1;
    public int SourceCharStart { get; set; }
    public bool IsVertical { get; set; }
    public double CharAdvancePx { get; set; }
}

public sealed class ShapeLayout : BlockLayout
{
    public ShapeTypeKind ShapeType { get; set; }
    public string FillColorHex { get; set; } = "FFFFFF";
    public string OutlineColorHex { get; set; } = "000000";
    public double OutlineWidthPt { get; set; } = 1.0;
    public string Text { get; set; } = string.Empty;
    public string TextColorHex { get; set; } = "000000";
    public double FontSizePt { get; set; } = 11.0;
}

public sealed class ImageLayout : BlockLayout
{
    public byte[] ImageData { get; set; } = Array.Empty<byte>();
    public string ContentType { get; set; } = "image/png";
}

public sealed class TableLayout : BlockLayout
{
    public int RowCount { get; set; }
    public int ColumnCount { get; set; }
    public List<List<CellLayout>> Rows { get; set; } = new();
}

public sealed class CellLayout
{
    public double X { get; set; }
    public double Y { get; set; }
    public double Width { get; set; }
    public double Height { get; set; }
    public string Text { get; set; } = string.Empty;
    public string BackgroundColorHex { get; set; } = "FFFFFF";
    public bool IsBold { get; set; }
    public int ColSpan { get; set; } = 1;
    public List<LineLayout> Lines { get; set; } = new();
    public WordTableBordersModel Borders { get; set; } = new();
}

public sealed class WordArtLayout : BlockLayout
{
    public string Text { get; set; } = string.Empty;
    public WordArtPresetKind Preset { get; set; } = WordArtPresetKind.Rainbow;
    public double FontSizePt { get; set; } = 32.0;
    public string FontFamily { get; set; } = "Yu Gothic UI";
    public string FillColorHex { get; set; } = "2563EB";
    public string OutlineColorHex { get; set; } = "1E3A8A";
    public double OutlineThicknessPt { get; set; } = 1.5;
    public bool HasShadow { get; set; } = true;
    public TextAlignmentKind Alignment { get; set; } = TextAlignmentKind.Center;
}

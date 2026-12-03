using KanoAyuOffice.Core.Excel;
using KanoAyuOffice.Core.Models;
using KanoAyuOffice.Core.VBA;

namespace KanoAyuOffice.Core.Word;

public enum HeadingLevelKind
{
    None,
    Heading1,
    Heading2,
    Heading3
}

public enum UnderlineKind
{
    None,
    Single,
    Double,
    Dotted
}

public enum VerticalScriptKind
{
    Normal,
    Superscript,
    Subscript
}

public enum LineSpacingRuleKind
{
    Auto,
    Exact,
    AtLeast
}

public sealed class WordRunModel
{
    public string Text { get; set; } = string.Empty;

    public string FontFamily { get; set; } = "Calibri";

    public string AsciiFontFamily { get; set; } = string.Empty;

    public string EastAsiaFontFamily { get; set; } = string.Empty;

    public double FontSizePt { get; set; } = 11.0;

    public bool IsBold { get; set; }

    public bool IsItalic { get; set; }

    public UnderlineKind Underline { get; set; } = UnderlineKind.None;

    public bool IsStrikeThrough { get; set; }

    public string TextColorHex { get; set; } = "000000";

    public string HighlightColorHex { get; set; } = string.Empty;

    public VerticalScriptKind VerticalScript { get; set; } = VerticalScriptKind.Normal;

    public string HyperlinkUrl { get; set; } = string.Empty;

    public bool IsTab { get; set; }

    public bool IsLineBreak { get; set; }

    public bool IsPageBreak { get; set; }

    public WordImageModel? InlineImage { get; set; }
}

public interface IWordBlockModel
{
}

public sealed class WordParagraphModel : IWordBlockModel
{
    public List<WordRunModel> Runs { get; set; } = new();

    public TextAlignmentKind Alignment { get; set; } = TextAlignmentKind.Left;

    public HeadingLevelKind HeadingLevel { get; set; } = HeadingLevelKind.None;

    public bool IsBullet { get; set; }

    public int ListLevel { get; set; }

    public string ListMarkerText { get; set; } = string.Empty;

    public string StyleId { get; set; } = string.Empty;

    public double IndentLeftPt { get; set; }

    public double IndentRightPt { get; set; }

    public double IndentFirstLinePt { get; set; }

    public double IndentHangingPt { get; set; }

    public double SpacingBeforePt { get; set; }

    public double SpacingAfterPt { get; set; } = 8.0;

    public double LineSpacingMultiplier { get; set; } = 1.15;

    public LineSpacingRuleKind LineSpacingRule { get; set; } = LineSpacingRuleKind.Auto;

    public bool PageBreakBefore { get; set; }

    public string ShadingColorHex { get; set; } = string.Empty;

    public string BottomBorderColorHex { get; set; } = string.Empty;

    public string FullText => string.Concat(Runs.Select(r => r.IsTab ? "\t" : (r.IsLineBreak ? "\n" : r.Text)));
}

public sealed class WordBorderSideModel
{
    public CellBorderStyleKind Style { get; set; } = CellBorderStyleKind.Thin;
    public string ColorHex { get; set; } = "BFBFBF";
    public double WidthPt { get; set; } = 0.5;
}

public sealed class WordTableBordersModel
{
    public WordBorderSideModel Top { get; set; } = new();
    public WordBorderSideModel Bottom { get; set; } = new();
    public WordBorderSideModel Left { get; set; } = new();
    public WordBorderSideModel Right { get; set; } = new();
}

public sealed class WordTableCellModel
{
    private string _legacyText = string.Empty;

    public List<WordParagraphModel> Paragraphs { get; set; } = new();

    public string Text
    {
        get => Paragraphs.Count > 0 ? string.Join("\n", Paragraphs.Select(p => p.FullText)) : _legacyText;
        set
        {
            _legacyText = value ?? string.Empty;
            Paragraphs.Clear();
            if (!string.IsNullOrEmpty(_legacyText))
            {
                var p = new WordParagraphModel { SpacingAfterPt = 2.0 };
                p.Runs.Add(new WordRunModel { Text = _legacyText, IsBold = IsBold, FontSizePt = 10.5 });
                Paragraphs.Add(p);
            }
        }
    }

    public string BackgroundColorHex { get; set; } = "FFFFFF";

    public bool IsBold { get; set; }

    public int ColSpan { get; set; } = 1;

    public int RowSpan { get; set; } = 1;

    public bool IsMergedContinuation { get; set; }

    public double WidthPt { get; set; }

    public WordTableBordersModel Borders { get; set; } = new();

    public VerticalAlignmentKind VerticalAlign { get; set; } = VerticalAlignmentKind.Top;
}

public sealed class WordTableModel : IWordBlockModel
{
    public int RowCount { get; set; }

    public int ColumnCount { get; set; }

    public List<List<WordTableCellModel>> Rows { get; set; } = new();

    public List<double> ColumnWidthsPt { get; set; } = new();

    public List<double> RowHeightsPt { get; set; } = new();

    public WordTableBordersModel Borders { get; set; } = new();
}

public enum ShapeTypeKind
{
    Rectangle,
    RoundedRectangle,
    Ellipse,
    Triangle,
    RightArrow,
    Line,
    TextBox
}

public sealed class WordShapeModel : IWordBlockModel
{
    public ShapeTypeKind ShapeType { get; set; } = ShapeTypeKind.Rectangle;
    public long WidthEmu { get; set; } = 914400L;
    public long HeightEmu { get; set; } = 914400L;
    public string FillColorHex { get; set; } = "FFFFFF";
    public string OutlineColorHex { get; set; } = "000000";
    public double OutlineWidthPt { get; set; } = 1.0;
    public string Text { get; set; } = string.Empty;
    public string TextColorHex { get; set; } = "000000";
    public double FontSizePt { get; set; } = 11.0;
    public bool IsFloating { get; set; }
    public double OffsetXPt { get; set; }
    public double OffsetYPt { get; set; }
}

public sealed class WordImageModel : IWordBlockModel
{
    public byte[] ImageData { get; set; } = Array.Empty<byte>();

    public string ContentType { get; set; } = "image/png";

    public long WidthEmu { get; set; } = 1828800L;

    public long HeightEmu { get; set; } = 1828800L;
}

public enum WordArtPresetKind
{
    Rainbow,
    Gold3D,
    NeonBlue,
    ArchWave,
    SilverOutline,
    FireSunset,
    EmeraldGlow,
    RoyalPurple,
    ClassicOutline,
    ShadowBlack,
    SakuraPink,
    OceanWave
}

public sealed class WordWordArtModel : IWordBlockModel
{
    public string Text { get; set; } = "WordArt";
    public WordArtPresetKind Preset { get; set; } = WordArtPresetKind.Rainbow;
    public double FontSizePt { get; set; } = 32.0;
    public string FontFamily { get; set; } = "Yu Gothic UI";
    public string FillColorHex { get; set; } = "2563EB";
    public string OutlineColorHex { get; set; } = "1E3A8A";
    public double OutlineThicknessPt { get; set; } = 1.5;
    public bool HasShadow { get; set; } = true;
    public TextAlignmentKind Alignment { get; set; } = TextAlignmentKind.Center;
}

public sealed class WordDocumentModel
{
    public List<IWordBlockModel> Blocks { get; set; } = new();

    public List<WordParagraphModel> Paragraphs { get; set; } = new();

    public List<WordTableModel> Tables { get; set; } = new();

    public List<WordImageModel> Images { get; set; } = new();

    public List<WordShapeModel> Shapes { get; set; } = new();

    public List<WordWordArtModel> WordArts { get; set; } = new();

    public List<VbaModuleModel> VbaModules { get; set; } = new();

    public byte[]? RawVbaProjectBytes { get; set; }

    public string Title { get; set; } = "新規ドキュメント";

    public string Author { get; set; } = string.Empty;

    public string DocumentPassword { get; set; } = string.Empty;

    public WordSectionModel Section { get; set; } = new();
}

public enum WordGridModeKind
{
    None,
    Squared5mm,
    Squared10mm,
    Genko20x20,
    Genko20x10
}

public sealed class WordSectionModel
{
    public double PageWidthPt { get; set; } = 595.3;
    public double PageHeightPt { get; set; } = 841.9;
    public double MarginTopPt { get; set; } = 72.0;
    public double MarginBottomPt { get; set; } = 72.0;
    public double MarginLeftPt { get; set; } = 72.0;
    public double MarginRightPt { get; set; } = 72.0;
    public bool IsLandscape { get; set; }
    public bool IsVerticalText { get; set; }
    public WordGridModeKind GridMode { get; set; } = WordGridModeKind.None;
    public string PageBackgroundHex { get; set; } = "FFFFFF";
    public bool HasPageBorder { get; set; }
    public string WatermarkText { get; set; } = string.Empty;
    public int ColumnCount { get; set; } = 1;
    public string HeaderText { get; set; } = string.Empty;
    public string FooterText { get; set; } = string.Empty;
    public string Orient { get; set; } = string.Empty;
}

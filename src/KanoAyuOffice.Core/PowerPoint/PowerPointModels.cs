using KanoAyuOffice.Core.Models;
using KanoAyuOffice.Core.VBA;

namespace KanoAyuOffice.Core.PowerPoint;

public enum AnimationTypeKind
{
    None,
    Fade,
    FlyIn,
    Zoom,
    Wipe
}

public enum SlideTransitionKind
{
    None,
    Fade,
    Push,
    Wipe,
    Split,
    Zoom
}

public enum SlideThemeKind
{
    ClassicOffice,
    DarkSlate,
    OceanBlue,
    WarmSunset,
    Emerald,
    Violet,
    MinimalGray,
    RoyalGold
}

public sealed class SlideRunModel
{
    public string Text { get; set; } = string.Empty;
    public string FontFamily { get; set; } = "Yu Gothic UI";
    public double FontSizePt { get; set; } = 18.0;
    public bool IsBold { get; set; }
    public bool IsItalic { get; set; }
    public bool IsUnderline { get; set; }
    public string TextColorHex { get; set; } = "000000";
}

public sealed class SlideParagraphModel
{
    public List<SlideRunModel> Runs { get; set; } = new();
    public TextAlignmentKind Alignment { get; set; } = TextAlignmentKind.Left;
    public bool IsBullet { get; set; }
    public string FullText => string.Concat(Runs.Select(r => r.Text));
}

public sealed class SlideTableModel
{
    public int RowCount { get; set; }
    public int ColumnCount { get; set; }
    public List<List<string>> Rows { get; set; } = new();
}

public sealed class SlideShapeModel
{
    public ShapeKind ShapeKind { get; set; } = ShapeKind.Rectangle;

    public string Text { get; set; } = string.Empty;

    public List<SlideParagraphModel> Paragraphs { get; set; } = new();

    public SlideTableModel? Table { get; set; }

    public double Left { get; set; } = 100.0;

    public double Top { get; set; } = 100.0;

    public double Width { get; set; } = 300.0;

    public double Height { get; set; } = 150.0;

    public string FillColorHex { get; set; } = "4472C4";

    public string GradientEndColorHex { get; set; } = string.Empty;

    public string OutlineColorHex { get; set; } = string.Empty;

    public double OutlineWidthPt { get; set; } = 1.0;

    public double RotationDeg { get; set; }

    public string TextColorHex { get; set; } = "FFFFFF";

    public double FontSizePt { get; set; } = 18.0;

    public bool IsBold { get; set; }

    public bool IsItalic { get; set; }

    public bool IsUnderline { get; set; }

    public TextAlignmentKind Alignment { get; set; } = TextAlignmentKind.Center;

    public byte[]? ImageData { get; set; }

    public AnimationTypeKind Animation { get; set; } = AnimationTypeKind.None;

    public double AnimationDurationSec { get; set; } = 0.5;

    public int AnimationOrder { get; set; }

    public KanoAyuOffice.Core.Word.WordArtPresetKind? WordArtPreset { get; set; }

    public string FontFamily { get; set; } = "Yu Gothic UI";

    public bool WordArtHasShadow { get; set; } = true;
}

public sealed class SlideModel
{
    public string Title { get; set; } = "新規スライド";

    public SlideLayoutKind Layout { get; set; } = SlideLayoutKind.TitleAndContent;

    public List<SlideShapeModel> Shapes { get; set; } = new();

    public string BackgroundColorHex { get; set; } = "FFFFFF";

    public string Notes { get; set; } = string.Empty;

    public SlideTransitionKind Transition { get; set; } = SlideTransitionKind.None;

    public double TransitionDurationSec { get; set; } = 0.4;
}

public sealed class PresentationModel
{
    public List<SlideModel> Slides { get; set; } = new();

    public string Title { get; set; } = "プレゼンテーション";

    public double SlideWidthPt { get; set; } = 720.0; // 960px

    public double SlideHeightPt { get; set; } = 405.0; // 540px

    public SlideThemeKind ThemeKind { get; set; } = SlideThemeKind.ClassicOffice;

    public List<VbaModuleModel> VbaModules { get; set; } = new();

    public byte[]? RawVbaProjectBytes { get; set; }

    public string DocumentPassword { get; set; } = string.Empty;

    public PresentationModel()
    {
        var slide1 = new SlideModel
        {
            Title = "タイトル スライド",
            Layout = SlideLayoutKind.TitleSlide
        };

        slide1.Shapes.Add(new SlideShapeModel
        {
            ShapeKind = ShapeKind.TextBox,
            Text = "KanoAyuOffice Presentation",
            Left = 100,
            Top = 150,
            Width = 760,
            Height = 100,
            FillColorHex = "Transparent",
            TextColorHex = "1F497D",
            FontSizePt = 36,
            IsBold = true
        });

        slide1.Shapes.Add(new SlideShapeModel
        {
            ShapeKind = ShapeKind.TextBox,
            Text = "サブタイトルを入力してください",
            Left = 100,
            Top = 270,
            Width = 760,
            Height = 60,
            FillColorHex = "Transparent",
            TextColorHex = "595959",
            FontSizePt = 20
        });

        Slides.Add(slide1);
    }
}

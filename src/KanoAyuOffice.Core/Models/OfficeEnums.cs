namespace KanoAyuOffice.Core.Models;

public enum DocumentKind
{
    WordDocument,
    ExcelWorkbook,
    PowerPointPresentation
}

public enum OfficeChartKind
{
    Column,
    Bar,
    Line,
    Pie,
    Scatter,
    Area
}

public enum SlideLayoutKind
{
    TitleSlide,
    TitleAndContent,
    TwoContent,
    Blank
}

public enum ShapeKind
{
    Rectangle,
    RoundedRectangle,
    Ellipse,
    RightArrow,
    TextBox,
    LeftArrow,
    UpArrow,
    DownArrow,
    Triangle,
    Diamond,
    Pentagon,
    Hexagon,
    Star5,
    Line,
    Callout
}

public enum TextAlignmentKind
{
    Left,
    Center,
    Right,
    Justify
}

public enum PivotSummaryKind
{
    Sum,
    Average,
    Count,
    Max,
    Min
}

public enum CellDataTypeKind
{
    String,
    Number,
    Formula,
    Date,
    Boolean
}

public enum SaveResultKind
{
    Success,
    FileNotFound,
    InvalidFormat,
    IoError
}

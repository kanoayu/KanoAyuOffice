using KanoAyuOffice.Core.Models;
using KanoAyuOffice.Core.VBA;

namespace KanoAyuOffice.Core.Excel;

public enum CellBorderStyleKind
{
    None,
    Thin,
    Medium,
    Thick,
    Double,
    Dashed,
    Dotted
}

public enum VerticalAlignmentKind
{
    Top,
    Middle,
    Bottom
}

public sealed class CellBorderSideModel
{
    public CellBorderStyleKind Style { get; set; } = CellBorderStyleKind.None;
    public string ColorHex { get; set; } = "000000";

    public CellBorderSideModel Clone() => new() { Style = Style, ColorHex = ColorHex };
}

public sealed class CellBordersModel
{
    public CellBorderSideModel Left { get; set; } = new();
    public CellBorderSideModel Right { get; set; } = new();
    public CellBorderSideModel Top { get; set; } = new();
    public CellBorderSideModel Bottom { get; set; } = new();

    public bool HasAny =>
        Left.Style != CellBorderStyleKind.None ||
        Right.Style != CellBorderStyleKind.None ||
        Top.Style != CellBorderStyleKind.None ||
        Bottom.Style != CellBorderStyleKind.None;

    public CellBordersModel Clone() => new()
    {
        Left = Left.Clone(),
        Right = Right.Clone(),
        Top = Top.Clone(),
        Bottom = Bottom.Clone()
    };
}

public sealed class SpreadsheetCellModel
{
    public int Row { get; set; }

    public int Column { get; set; }

    public string Value { get; set; } = string.Empty;

    public string Formula { get; set; } = string.Empty;

    public CellDataTypeKind DataType { get; set; } = CellDataTypeKind.String;

    public bool IsBold { get; set; }

    public bool IsItalic { get; set; }

    public bool IsUnderline { get; set; }

    public bool IsStrikeThrough { get; set; }

    public string FontFamily { get; set; } = "Calibri";

    public double FontSizePt { get; set; } = 11.0;

    public string BorderStyle { get; set; } = string.Empty;

    public CellBordersModel Borders { get; set; } = new();

    public string NumberFormat { get; set; } = string.Empty;

    public bool IsMergedOrigin { get; set; }

    public bool IsMergedChild { get; set; }

    public int MergeAcross { get; set; }

    public int MergeDown { get; set; }

    public string BackgroundColorHex { get; set; } = string.Empty;

    public string TextColorHex { get; set; } = string.Empty;

    public TextAlignmentKind Alignment { get; set; } = TextAlignmentKind.Left;

    public VerticalAlignmentKind VerticalAlignment { get; set; } = VerticalAlignmentKind.Middle;

    public bool WrapText { get; set; }

    public string Comment { get; set; } = string.Empty;

    public string HyperlinkUrl { get; set; } = string.Empty;

    public string SpillOwnerKey { get; set; } = string.Empty;

    public string DisplayText => !string.IsNullOrEmpty(Formula) ? Value : Value;
}

public sealed class SpreadsheetChartModel
{
    public string Title { get; set; } = "Chart";

    public OfficeChartKind ChartKind { get; set; } = OfficeChartKind.Column;

    public string SourceRange { get; set; } = "A1:B5";

    public int CategoryColumn { get; set; } = 1;

    public int ValueColumn { get; set; } = 2;

    public int StartRow { get; set; } = 1;

    public int EndRow { get; set; } = 5;

    public int PositionColumn { get; set; } = 4;

    public int PositionRow { get; set; } = 2;

    public double Width { get; set; } = 400.0;

    public double Height { get; set; } = 260.0;
}

/// <summary>
/// DrawingML anchored shape or image inside an Excel worksheet.
/// </summary>
public sealed class SpreadsheetShapeModel
{
    public int FromRow { get; set; } = 1;

    public int FromCol { get; set; } = 1;

    public long FromRowOffsetEmu { get; set; }

    public long FromColOffsetEmu { get; set; }

    public int ToRow { get; set; } = 2;

    public int ToCol { get; set; } = 2;

    public long ToRowOffsetEmu { get; set; }

    public long ToColOffsetEmu { get; set; }

    public string PresetGeometry { get; set; } = "rect";

    public bool HasFill { get; set; }

    public string FillColorHex { get; set; } = "FFFFFF";

    public bool HasOutline { get; set; } = true;

    public string OutlineColorHex { get; set; } = "000000";

    public double OutlineWidthPt { get; set; } = 1.0;

    public string Text { get; set; } = string.Empty;

    public string TextColorHex { get; set; } = "000000";

    public double FontSizePt { get; set; } = 11.0;

    public bool IsBold { get; set; }

    public bool IsItalic { get; set; }

    public string FontFamily { get; set; } = "Yu Gothic UI";

    public TextAlignmentKind TextAlignment { get; set; } = TextAlignmentKind.Center;

    public double RelX { get; set; }

    public double RelY { get; set; }

    public double RelW { get; set; } = 1.0;

    public double RelH { get; set; } = 1.0;

    public byte[]? ImageData { get; set; }
}

public sealed class SpreadsheetPivotModel
{
    public string Name { get; set; } = "PivotTable1";

    public string SourceSheet { get; set; } = "Sheet1";

    public string SourceRange { get; set; } = "A1:C10";

    public int RowFieldColumn { get; set; } = 1;

    public int ValueFieldColumn { get; set; } = 2;

    public PivotSummaryKind SummaryKind { get; set; } = PivotSummaryKind.Sum;

    public string TargetSheet { get; set; } = "Pivot_Sheet1";
}

public sealed class SpreadsheetWorksheetModel
{
    public string Name { get; set; } = "Sheet1";

    public Dictionary<string, SpreadsheetCellModel> Cells { get; set; } = new();

    public List<SpreadsheetChartModel> Charts { get; set; } = new();

    public List<SpreadsheetPivotModel> PivotTables { get; set; } = new();

    public Dictionary<int, double> ColumnWidths { get; set; } = new();

    public Dictionary<int, double> RowHeights { get; set; } = new();

    public HashSet<int> HiddenColumns { get; set; } = new();

    public HashSet<int> HiddenRows { get; set; } = new();

    public List<SpreadsheetShapeModel> Shapes { get; set; } = new();

    public string SheetViewMode { get; set; } = "normal";

    public int ZoomScalePercent { get; set; } = 100;

    public double DefaultColumnWidth { get; set; } = 8.43;

    public double DefaultRowHeightPt { get; set; } = 15.0;

    public string PrintArea { get; set; } = string.Empty;

    public int PageScalePercent { get; set; } = 100;

    public bool IsLandscape { get; set; }

    public List<int> ManualRowBreaks { get; set; } = new();

    public List<int> ManualColBreaks { get; set; } = new();

    public List<string> MergedRanges { get; set; } = new();

    public Dictionary<string, (int EndRow, int EndCol)> SpillRanges { get; set; } = new();

    public int FreezeRow { get; set; }

    public int FreezeColumn { get; set; }

    public string AutoFilterRange { get; set; } = string.Empty;

    public bool ShowGridLines { get; set; } = true;

    public string TabColorHex { get; set; } = string.Empty;

    public List<ConditionalFormattingRuleModel> ConditionalFormattingRules { get; set; } = new();

    public List<DataValidationModel> DataValidations { get; set; } = new();

    public int MaxRow { get; set; } = 50;

    public int MaxColumn { get; set; } = 15;

    public SpreadsheetCellModel GetCell(int row, int col)
    {
        var key = $"{row}:{col}";
        if (Cells.TryGetValue(key, out var cell))
        {
            return cell;
        }

        cell = new SpreadsheetCellModel { Row = row, Column = col };
        Cells[key] = cell;
        return cell;
    }

    public SpreadsheetCellModel? TryGetCell(int row, int col)
    {
        Cells.TryGetValue($"{row}:{col}", out var cell);
        return cell;
    }

    public void SetCellValue(int row, int col, string val, string formula = "")
    {
        var cell = GetCell(row, col);
        cell.Value = val;
        cell.Formula = formula;
    }
}

public sealed class SpreadsheetWorkbookModel
{
    public List<SpreadsheetWorksheetModel> Worksheets { get; set; } = new();

    public int ActiveSheetIndex { get; set; }

    public Dictionary<string, string> DefinedNames { get; set; } = new(StringComparer.OrdinalIgnoreCase);

    public List<VbaModuleModel> VbaModules { get; set; } = new();

    public byte[]? RawVbaProjectBytes { get; set; }

    public string DocumentPassword { get; set; } = string.Empty;

    public SpreadsheetWorksheetModel ActiveSheet =>
        Worksheets.Count > 0 && ActiveSheetIndex >= 0 && ActiveSheetIndex < Worksheets.Count
            ? Worksheets[ActiveSheetIndex]
            : Worksheets.FirstOrDefault() ?? new SpreadsheetWorksheetModel();

    public SpreadsheetWorkbookModel()
    {
        Worksheets.Add(new SpreadsheetWorksheetModel { Name = "Sheet1" });
    }
}

public enum ConditionalFormattingRuleKind
{
    GreaterThan,
    LessThan,
    Equal,
    Between,
    DataBar,
    ColorScale
}

public sealed class ConditionalFormattingRuleModel
{
    public ConditionalFormattingRuleKind RuleKind { get; set; } = ConditionalFormattingRuleKind.GreaterThan;
    public double Value1 { get; set; }
    public double Value2 { get; set; }
    public string FillColorHex { get; set; } = "FFC7CE";
    public string TextColorHex { get; set; } = "9C0006";
    public int ColumnIndex { get; set; } = -1;
}

public sealed class DataValidationModel
{
    public int ColumnIndex { get; set; } = -1;
    public List<string> AllowedValues { get; set; } = new();
    public string PromptMessage { get; set; } = string.Empty;
}

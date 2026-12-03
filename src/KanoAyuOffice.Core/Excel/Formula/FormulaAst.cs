namespace KanoAyuOffice.Core.Excel.Formula;

public abstract class FormulaExpr { }

public sealed class FormulaLiteralExpr : FormulaExpr
{
    public FormulaValue Value { get; init; } = FormulaValue.Blank;
}

public sealed class FormulaArrayExpr : FormulaExpr
{
    public List<List<FormulaExpr>> Rows { get; init; } = new();
}

public sealed class FormulaNameExpr : FormulaExpr
{
    public string Name { get; init; } = string.Empty;
}

public sealed class FormulaRefExpr : FormulaExpr
{
    public string? SheetName { get; init; }
    public string? EndSheetName { get; init; }
    public string StartRef { get; init; } = string.Empty;
    public string? EndRef { get; init; }
    public bool IsSpillRef { get; init; }
}

public sealed class FormulaRangeOpExpr : FormulaExpr
{
    public FormulaExpr Left { get; init; } = null!;
    public FormulaExpr Right { get; init; } = null!;
}

public sealed class FormulaUnaryExpr : FormulaExpr
{
    public string Operator { get; init; } = string.Empty;
    public FormulaExpr Operand { get; init; } = null!;
    public bool IsPostfix { get; init; }
}

public sealed class FormulaBinaryExpr : FormulaExpr
{
    public FormulaExpr Left { get; init; } = null!;
    public string Operator { get; init; } = string.Empty;
    public FormulaExpr Right { get; init; } = null!;
}

public sealed class FormulaCallExpr : FormulaExpr
{
    public string FunctionName { get; init; } = string.Empty;
    public List<FormulaExpr> Arguments { get; init; } = new();
}

public sealed class FormulaInvokeExpr : FormulaExpr
{
    public FormulaExpr Target { get; init; } = null!;
    public List<FormulaExpr> Arguments { get; init; } = new();
}

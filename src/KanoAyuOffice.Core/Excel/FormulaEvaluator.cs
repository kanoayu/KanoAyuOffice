using System.Text.RegularExpressions;
using KanoAyuOffice.Core.Excel.Formula;

namespace KanoAyuOffice.Core.Excel;

public static class FormulaEvaluator
{
    public static string Evaluate(string formula, SpreadsheetWorksheetModel sheet)
    {
        return Evaluate(formula, sheet, null, 1, 1);
    }

    public static string Evaluate(
        string formula,
        SpreadsheetWorksheetModel sheet,
        SpreadsheetWorkbookModel? workbook,
        int row = 1,
        int col = 1)
    {
        if (string.IsNullOrWhiteSpace(formula))
        {
            return string.Empty;
        }

        try
        {
            var val = CalculationEngine.EvaluateFormulaValue(formula, sheet, workbook, row, col);
            if (val.Kind == FormulaValueKind.RangeRef)
            {
                var ctx = new FormulaContext(sheet, workbook) { CurrentRow = row, CurrentCol = col };
                val = FunctionRegistry.ToScalar(val, ctx);
            }

            return val.ToResultString();
        }
        catch
        {
            return "#VALUE!";
        }
    }

    public static FormulaValue EvaluateValue(
        string formula,
        SpreadsheetWorksheetModel sheet,
        SpreadsheetWorkbookModel? workbook = null,
        int row = 1,
        int col = 1)
    {
        return CalculationEngine.EvaluateFormulaValue(formula, sheet, workbook, row, col);
    }

    public static void RecalculateSheet(SpreadsheetWorksheetModel sheet, SpreadsheetWorkbookModel? workbook = null)
    {
        CalculationEngine.RecalculateWorksheet(sheet, workbook);
    }

    public static void RecalculateWorkbook(SpreadsheetWorkbookModel workbook)
    {
        CalculationEngine.RecalculateWorkbook(workbook);
    }

    public static (int Row, int Col) ParseCellReference(string cellRef)
    {
        if (string.IsNullOrWhiteSpace(cellRef))
        {
            return (1, 1);
        }

        var clean = cellRef.Replace("$", string.Empty).Trim();
        var match = Regex.Match(clean, @"^([A-Za-z]+)([0-9]+)$");
        if (!match.Success)
        {
            return (1, 1);
        }

        var colStr = match.Groups[1].Value.ToUpperInvariant();
        var row = int.Parse(match.Groups[2].Value);

        var col = 0;
        foreach (var ch in colStr)
        {
            col = col * 26 + (ch - 'A' + 1);
        }

        return (Math.Max(1, row), Math.Max(1, col));
    }

    public static string ToCellReference(int row, int col)
    {
        var colStr = string.Empty;
        var c = col;
        while (c > 0)
        {
            var mod = (c - 1) % 26;
            colStr = (char)('A' + mod) + colStr;
            c = (c - 1) / 26;
        }

        return $"{colStr}{row}";
    }
}

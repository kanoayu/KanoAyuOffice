using System;
using System.Collections.Generic;
using KanoAyuOffice.Core.Excel;
using KanoAyuOffice.Core.PowerPoint;
using KanoAyuOffice.Core.Word;

namespace KanoAyuOffice.Core.VBA;

public class VbaRuntimeException : Exception
{
    public VbaRuntimeException(string message) : base(message) { }
}

public sealed class VbaRuntime
{
    public SpreadsheetWorkbookModel? Workbook { get; set; }
    public WordDocumentModel? WordDocument { get; set; }
    public PresentationModel? Presentation { get; set; }

    public Action<string>? OnDebugPrint { get; set; }
    public Func<string, string, string>? OnMsgBox { get; set; }
    public Func<string, string>? OnInputBox { get; set; }

    public VbaErrObject Err { get; } = new();
    public VbaApplication Application { get; }
    public VbaRange? ActiveRange { get; set; }

    public VbaRuntime()
    {
        Application = new VbaApplication(this);
    }

    public void DebugPrint(string text)
    {
        OnDebugPrint?.Invoke(text);
    }

    public VbaRange? GetActiveRange()
    {
        if (ActiveRange != null) return ActiveRange;
        var ws = Workbook?.ActiveSheet;
        return ws != null ? new VbaRange(this, ws, 1, 1, 1, 1) : null;
    }

    public VbaRange? GetRange(string cellRef, SpreadsheetWorksheetModel? sheet = null)
    {
        if (Workbook == null) return null;
        SpreadsheetWorksheetModel targetSheet = sheet ?? Workbook.ActiveSheet;
        string refPart = cellRef.Trim();

        int bang = refPart.IndexOf('!');
        if (bang > 0)
        {
            string sName = refPart.Substring(0, bang).Trim('\'', '"');
            refPart = refPart.Substring(bang + 1);
            targetSheet = GetWorksheet(sName) ?? targetSheet;
        }

        int colon = refPart.IndexOf(':');
        if (colon > 0)
        {
            string p1 = refPart.Substring(0, colon).Replace("$", "");
            string p2 = refPart.Substring(colon + 1).Replace("$", "");
            var (r1, c1) = FormulaEvaluator.ParseCellReference(p1);
            var (r2, c2) = FormulaEvaluator.ParseCellReference(p2);
            return new VbaRange(this, targetSheet, r1, c1, r2, c2);
        }

        var (row, col) = FormulaEvaluator.ParseCellReference(refPart.Replace("$", ""));
        return new VbaRange(this, targetSheet, row, col, row, col);
    }

    public VbaRange? GetRangeFromArgs(object? arg1, object? arg2, SpreadsheetWorksheetModel? sheet = null)
    {
        SpreadsheetWorksheetModel? targetSheet = sheet ?? Workbook?.ActiveSheet;
        if (targetSheet == null) return null;

        var r1 = ResolveCornerRange(arg1, targetSheet);
        var r2 = ResolveCornerRange(arg2, targetSheet);
        if (r1 == null || r2 == null) return null;

        return new VbaRange(
            this,
            r1.Sheet,
            Math.Min(r1.StartRow, r2.StartRow),
            Math.Min(r1.StartCol, r2.StartCol),
            Math.Max(r1.EndRow, r2.EndRow),
            Math.Max(r1.EndCol, r2.EndCol));
    }

    private VbaRange? ResolveCornerRange(object? arg, SpreadsheetWorksheetModel sheet)
    {
        if (arg is VbaRange vr) return vr;
        return GetRange(VbaValueHelper.ToStr(arg), sheet);
    }

    public VbaRange? GetCells(int row, int col, SpreadsheetWorksheetModel? sheet = null)
    {
        var ws = sheet ?? Workbook?.ActiveSheet;
        return ws != null ? new VbaRange(this, ws, Math.Max(1, row), Math.Max(1, col), Math.Max(1, row), Math.Max(1, col)) : null;
    }

    public VbaRange? GetAllCellsRange(SpreadsheetWorksheetModel? sheet = null)
    {
        var ws = sheet ?? Workbook?.ActiveSheet;
        return ws != null ? new VbaRange(this, ws, 1, 1, Math.Max(1, ws.MaxRow), Math.Max(1, ws.MaxColumn)) : null;
    }

    public SpreadsheetWorksheetModel? GetActiveSheet() => Workbook?.ActiveSheet;

    public SpreadsheetWorksheetModel? GetWorksheet(string name)
    {
        if (Workbook == null) return null;
        foreach (var ws in Workbook.Worksheets)
        {
            if (string.Equals(ws.Name, name, StringComparison.OrdinalIgnoreCase))
            {
                return ws;
            }
        }

        return null;
    }

    public object? EvaluateExcelFormula(string expr)
    {
        if (Workbook == null) return null;
        string trimmed = expr.Trim();
        if (System.Text.RegularExpressions.Regex.IsMatch(trimmed, @"^(\$?[A-Za-z]{1,3}\$?\d+)(:\$?[A-Za-z]{1,3}\$?\d+)?$"))
        {
            return GetRange(trimmed);
        }

        string formula = trimmed.StartsWith('=') ? trimmed : "=" + trimmed;
        string res = FormulaEvaluator.Evaluate(formula, Workbook.ActiveSheet, Workbook);
        if (double.TryParse(res, System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out double d))
        {
            return d;
        }

        return res;
    }

    public object? CallBuiltin(string name, List<object?> args) => VbaBuiltins.Invoke(name, args, this);
    public bool IsBuiltin(string name) => VbaBuiltins.IsBuiltin(name);
}

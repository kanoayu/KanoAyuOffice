namespace KanoAyuOffice.Core.Excel.Formula;

public sealed class FormulaContext
{
    public SpreadsheetWorkbookModel? Workbook { get; init; }
    public SpreadsheetWorksheetModel ActiveSheet { get; init; }
    public int CurrentRow { get; init; } = 1;
    public int CurrentCol { get; init; } = 1;
    public bool ForceRecalcReferencedCells { get; init; }
    public HashSet<string> EvaluatingCells { get; } = new(StringComparer.OrdinalIgnoreCase);
    public Dictionary<string, FormulaValue> EvalCache { get; } = new(StringComparer.OrdinalIgnoreCase);
    public Stack<Dictionary<string, FormulaValue>> LocalScopes { get; } = new();
    public Func<string, List<FormulaValue>, FormulaValue?>? UdfResolver { get; set; }

    public FormulaContext(SpreadsheetWorksheetModel activeSheet, SpreadsheetWorkbookModel? workbook = null)
    {
        ActiveSheet = activeSheet;
        Workbook = workbook;
    }

    public SpreadsheetWorksheetModel? ResolveSheet(string? sheetName)
    {
        if (string.IsNullOrWhiteSpace(sheetName))
        {
            return ActiveSheet;
        }

        if (sheetName.Equals(ActiveSheet.Name, StringComparison.OrdinalIgnoreCase))
        {
            return ActiveSheet;
        }

        if (Workbook == null)
        {
            return null;
        }

        return Workbook.Worksheets.FirstOrDefault(w => w.Name.Equals(sheetName, StringComparison.OrdinalIgnoreCase));
    }

    public List<SpreadsheetWorksheetModel> ResolveSheetRange(string? startSheet, string? endSheet)
    {
        if (string.IsNullOrEmpty(endSheet) || Workbook == null)
        {
            var single = ResolveSheet(startSheet);
            return single != null ? new List<SpreadsheetWorksheetModel> { single } : new List<SpreadsheetWorksheetModel>();
        }

        int i1 = Workbook.Worksheets.FindIndex(w => w.Name.Equals(startSheet, StringComparison.OrdinalIgnoreCase));
        int i2 = Workbook.Worksheets.FindIndex(w => w.Name.Equals(endSheet, StringComparison.OrdinalIgnoreCase));
        if (i1 < 0 || i2 < 0)
        {
            return new List<SpreadsheetWorksheetModel>();
        }

        int lo = Math.Min(i1, i2);
        int hi = Math.Max(i1, i2);
        var list = new List<SpreadsheetWorksheetModel>();
        for (int i = lo; i <= hi; i++)
        {
            list.Add(Workbook.Worksheets[i]);
        }

        return list;
    }

    public bool TryGetLocal(string name, out FormulaValue val)
    {
        foreach (var scope in LocalScopes)
        {
            if (scope.TryGetValue(name, out var found))
            {
                val = found;
                return true;
            }
        }

        val = FormulaValue.Blank;
        return false;
    }
}

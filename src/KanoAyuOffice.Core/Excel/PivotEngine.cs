using System.Globalization;
using KanoAyuOffice.Core.Models;

namespace KanoAyuOffice.Core.Excel;

public sealed class PivotTableResult
{
    public string Title { get; set; } = string.Empty;

    public List<string> Headers { get; set; } = new();

    public List<List<string>> Rows { get; set; } = new();

    public string TotalSummary { get; set; } = string.Empty;
}

public static class PivotEngine
{
    public static PivotTableResult GeneratePivot(SpreadsheetWorksheetModel sheet, SpreadsheetPivotModel pivot)
    {
        var result = new PivotTableResult
        {
            Title = $"{pivot.Name} ({pivot.SummaryKind})"
        };

        var rangeParts = pivot.SourceRange.Split(':');
        if (rangeParts.Length != 2)
        {
            return result;
        }

        var (startRow, startCol) = FormulaEvaluator.ParseCellReference(rangeParts[0]);
        var (endRow, endCol) = FormulaEvaluator.ParseCellReference(rangeParts[1]);

        var rowHeader = sheet.GetCell(startRow, pivot.RowFieldColumn).Value;
        var valHeader = sheet.GetCell(startRow, pivot.ValueFieldColumn).Value;

        result.Headers.Add(string.IsNullOrWhiteSpace(rowHeader) ? "行ラベル" : rowHeader);
        result.Headers.Add($"{pivot.SummaryKind} / {(string.IsNullOrWhiteSpace(valHeader) ? "集計値" : valHeader)}");

        var groupedData = new Dictionary<string, List<double>>();

        for (var r = startRow + 1; r <= endRow; r++)
        {
            var rowKey = sheet.GetCell(r, pivot.RowFieldColumn).Value.Trim();
            if (string.IsNullOrEmpty(rowKey))
            {
                continue;
            }

            var valStr = sheet.GetCell(r, pivot.ValueFieldColumn).Value;
            double.TryParse(valStr, NumberStyles.Any, CultureInfo.InvariantCulture, out var num);

            if (!groupedData.TryGetValue(rowKey, out var list))
            {
                list = new List<double>();
                groupedData[rowKey] = list;
            }

            list.Add(num);
        }

        var grandTotalValues = new List<double>();

        foreach (var kvp in groupedData.OrderBy(k => k.Key))
        {
            var aggregated = ComputeAggregation(kvp.Value, pivot.SummaryKind);
            grandTotalValues.AddRange(kvp.Value);

            result.Rows.Add(new List<string>
            {
                kvp.Key,
                aggregated.ToString("N2", CultureInfo.InvariantCulture)
            });
        }

        var total = ComputeAggregation(grandTotalValues, pivot.SummaryKind);
        result.TotalSummary = total.ToString("N2", CultureInfo.InvariantCulture);

        return result;
    }

    public static SpreadsheetWorksheetModel CreatePivotSheet(SpreadsheetWorksheetModel sourceSheet, SpreadsheetPivotModel pivot)
    {
        var pivotResult = GeneratePivot(sourceSheet, pivot);
        var targetSheet = new SpreadsheetWorksheetModel
        {
            Name = string.IsNullOrWhiteSpace(pivot.TargetSheet) ? $"Pivot_{sourceSheet.Name}" : pivot.TargetSheet
        };

        targetSheet.SetCellValue(1, 1, pivotResult.Title);
        targetSheet.GetCell(1, 1).IsBold = true;

        for (var c = 0; c < pivotResult.Headers.Count; c++)
        {
            var cell = targetSheet.GetCell(3, c + 1);
            cell.Value = pivotResult.Headers[c];
            cell.IsBold = true;
            cell.BackgroundColorHex = "E0E8F5";
        }

        var currentRow = 4;
        foreach (var rData in pivotResult.Rows)
        {
            for (var c = 0; c < rData.Count; c++)
            {
                targetSheet.SetCellValue(currentRow, c + 1, rData[c]);
            }
            currentRow++;
        }

        var totalLabelCell = targetSheet.GetCell(currentRow, 1);
        totalLabelCell.Value = "総計";
        totalLabelCell.IsBold = true;

        var totalValCell = targetSheet.GetCell(currentRow, 2);
        totalValCell.Value = pivotResult.TotalSummary;
        totalValCell.IsBold = true;
        totalValCell.BackgroundColorHex = "D0E0F0";

        return targetSheet;
    }

    private static double ComputeAggregation(List<double> numbers, PivotSummaryKind kind)
    {
        if (numbers.Count == 0)
        {
            return 0.0;
        }

        return kind switch
        {
            PivotSummaryKind.Sum => numbers.Sum(),
            PivotSummaryKind.Average => numbers.Average(),
            PivotSummaryKind.Count => numbers.Count,
            PivotSummaryKind.Max => numbers.Max(),
            PivotSummaryKind.Min => numbers.Min(),
            _ => numbers.Sum()
        };
    }
}

using System.IO;
using System.Text;
using KanoAyuOffice.Core.Common;

namespace KanoAyuOffice.Core.Excel;

public sealed class CsvService
{
    public SpreadsheetWorkbookModel LoadWorkbook(string filePath, char delimiter = ',')
    {
        var model = new SpreadsheetWorkbookModel();
        model.Worksheets.Clear();

        var ws = new SpreadsheetWorksheetModel { Name = Path.GetFileNameWithoutExtension(filePath) };
        if (File.Exists(filePath))
        {
            string raw = EncodingInit.DecodeAuto(File.ReadAllBytes(filePath));
            var rows = ParseCsvRows(raw, delimiter);
            for (int r = 0; r < rows.Count; r++)
            {
                for (int c = 0; c < rows[r].Count; c++)
                {
                    if (!string.IsNullOrEmpty(rows[r][c]))
                    {
                        ws.SetCellValue(r + 1, c + 1, rows[r][c]);
                    }
                }
            }

            ws.MaxRow = Math.Max(50, rows.Count + 5);
            ws.MaxColumn = Math.Max(15, rows.Select(x => x.Count).DefaultIfEmpty(15).Max() + 2);
        }

        model.Worksheets.Add(ws);
        return model;
    }

    public void SaveWorkbook(SpreadsheetWorkbookModel model, string filePath, char delimiter = ',')
    {
        var ws = model.ActiveSheet;
        int maxR = ws.Cells.Values.Select(c => c.Row).DefaultIfEmpty(1).Max();
        int maxC = ws.Cells.Values.Select(c => c.Column).DefaultIfEmpty(1).Max();

        var sb = new StringBuilder();
        for (int r = 1; r <= maxR; r++)
        {
            var fields = new List<string>(maxC);
            for (int c = 1; c <= maxC; c++)
            {
                string val = ws.TryGetCell(r, c)?.Value ?? string.Empty;
                if (val.Contains(delimiter) || val.Contains('"') || val.Contains('\n') || val.Contains('\r'))
                {
                    val = "\"" + val.Replace("\"", "\"\"") + "\"";
                }

                fields.Add(val);
            }

            sb.AppendLine(string.Join(delimiter, fields));
        }

        File.WriteAllText(filePath, sb.ToString(), new UTF8Encoding(true));
    }

    private static List<List<string>> ParseCsvRows(string text, char delim)
    {
        var rows = new List<List<string>>();
        var row = new List<string>();
        var field = new StringBuilder();
        bool inQuotes = false;

        for (int i = 0; i < text.Length; i++)
        {
            char c = text[i];
            if (inQuotes)
            {
                if (c == '"' && i + 1 < text.Length && text[i + 1] == '"')
                {
                    field.Append('"');
                    i++;
                }
                else if (c == '"')
                {
                    inQuotes = false;
                }
                else
                {
                    field.Append(c);
                }

                continue;
            }

            if (c == '"')
            {
                inQuotes = true;
            }
            else if (c == delim)
            {
                row.Add(field.ToString());
                field.Clear();
            }
            else if (c == '\r' || c == '\n')
            {
                if (c == '\r' && i + 1 < text.Length && text[i + 1] == '\n') i++;
                row.Add(field.ToString());
                field.Clear();
                rows.Add(row);
                row = new List<string>();
            }
            else
            {
                field.Append(c);
            }
        }

        if (field.Length > 0 || row.Count > 0)
        {
            row.Add(field.ToString());
            rows.Add(row);
        }

        return rows;
    }
}

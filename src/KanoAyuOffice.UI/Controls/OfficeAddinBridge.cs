using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.Json;
using System.Threading.Tasks;
using KanoAyuOffice.Core.Addins;
using KanoAyuOffice.Core.Excel;
using KanoAyuOffice.Core.Models;
using KanoAyuOffice.Core.PowerPoint;
using KanoAyuOffice.Core.Word;

namespace KanoAyuOffice.UI.Controls;

public interface IOfficeAddinBridge
{
    OfficeHostKind HostKind { get; }
    Task<object?> HandleRpcAsync(string method, JsonElement args);
}

/// <summary>
/// Office.js RPC bridge exposing Word document HTML, paragraphs, and insertion APIs to hosted Web Add-ins.
/// </summary>
public sealed class WordAddinBridge : IOfficeAddinBridge
{
    private readonly Func<WordDocumentModel> _docGetter;
    private readonly Func<int> _activeBlockGetter;
    private readonly Action _onMutated;

    public OfficeHostKind HostKind => OfficeHostKind.Word;

    public WordAddinBridge(Func<WordDocumentModel> docGetter, Func<int> activeBlockGetter, Action onMutated)
    {
        _docGetter = docGetter;
        _activeBlockGetter = activeBlockGetter;
        _onMutated = onMutated;
    }

    public Task<object?> HandleRpcAsync(string method, JsonElement args)
    {
        WordDocumentModel doc = _docGetter();
        switch (method)
        {
            case "word.getDocumentData":
                bool selOnly = args.TryGetProperty("scope", out var scEl) && scEl.GetString() == "selection";
                int? singleIdx = selOnly ? _activeBlockGetter() : null;
                var opts = new WordPressCopyOptions { ShiftHeadingsToH2 = false, RemoveEmptyBlocks = false, Format = WordPressOutputFormat.CleanHtml };
                WordPressCopyResult conv = WordPressCopyService.ConvertDocument(doc, opts, singleIdx);

                IEnumerable<WordParagraphModel> paras = selOnly && singleIdx.HasValue && singleIdx.Value >= 0 && singleIdx.Value < doc.Blocks.Count && doc.Blocks[singleIdx.Value] is WordParagraphModel sp
                    ? new[] { sp }
                    : doc.Paragraphs;

                var meta = paras.Select(p => new
                {
                    text = p.FullText,
                    style = string.IsNullOrEmpty(p.StyleId) ? p.HeadingLevel.ToString() : p.StyleId,
                    styleBuiltIn = p.HeadingLevel.ToString(),
                    outlineLevel = p.HeadingLevel == HeadingLevelKind.Heading1 ? 1 : (p.HeadingLevel == HeadingLevelKind.Heading2 ? 2 : (p.HeadingLevel == HeadingLevelKind.Heading3 ? 3 : 9)),
                    alignment = p.Alignment.ToString(),
                    isListItem = p.IsBullet,
                    fontSize = p.Runs.FirstOrDefault()?.FontSizePt ?? 11.0,
                    fontBold = p.Runs.FirstOrDefault()?.IsBold ?? false
                }).ToList();

                return Task.FromResult<object?>(new { html = conv.HtmlContent ?? string.Empty, text = conv.PlainContent, paragraphs = meta });

            case "word.insertText":
                string txt = args.TryGetProperty("text", out var tEl) ? tEl.GetString() ?? string.Empty : string.Empty;
                var newPara = new WordParagraphModel();
                newPara.Runs.Add(new WordRunModel { Text = txt, FontFamily = "Yu Gothic UI", FontSizePt = 11 });
                doc.Paragraphs.Add(newPara);
                doc.Blocks.Add(newPara);
                _onMutated();
                return Task.FromResult<object?>(new { ok = true });

            case "word.replaceSelection":
                string rTxt = args.TryGetProperty("text", out var rtEl) ? rtEl.GetString() ?? string.Empty : string.Empty;
                int bIdx = _activeBlockGetter();
                if (bIdx >= 0 && bIdx < doc.Blocks.Count && doc.Blocks[bIdx] is WordParagraphModel targetPara)
                {
                    targetPara.Runs.Clear();
                    targetPara.Runs.Add(new WordRunModel { Text = rTxt, FontFamily = "Yu Gothic UI", FontSizePt = 11 });
                    _onMutated();
                }
                return Task.FromResult<object?>(new { ok = true });

            default:
                return Task.FromResult<object?>(new { ok = true });
        }
    }
}

/// <summary>
/// Office.js RPC bridge exposing Excel workbook ranges, values, formulas, and styling APIs to hosted Web Add-ins.
/// </summary>
public sealed class ExcelAddinBridge : IOfficeAddinBridge
{
    private readonly Func<SpreadsheetWorkbookModel> _wbGetter;
    private readonly Func<(int R1, int C1, int R2, int C2)> _selectionGetter;
    private readonly Action _onMutated;

    public OfficeHostKind HostKind => OfficeHostKind.Excel;

    public ExcelAddinBridge(Func<SpreadsheetWorkbookModel> wbGetter, Func<(int, int, int, int)> selectionGetter, Action onMutated)
    {
        _wbGetter = wbGetter;
        _selectionGetter = selectionGetter;
        _onMutated = onMutated;
    }

    public Task<object?> HandleRpcAsync(string method, JsonElement args)
    {
        SpreadsheetWorkbookModel wb = _wbGetter();
        SpreadsheetWorksheetModel ws = wb.ActiveSheet;
        var (sr1, sc1, sr2, sc2) = ResolveRange(args);

        switch (method)
        {
            case "excel.getRange":
                var rows = new List<List<string>>();
                var formulas = new List<List<string>>();
                for (int r = sr1; r <= sr2; r++)
                {
                    var rv = new List<string>();
                    var rf = new List<string>();
                    for (int c = sc1; c <= sc2; c++)
                    {
                        SpreadsheetCellModel? cell = ws.TryGetCell(r, c);
                        rv.Add(cell?.Value ?? string.Empty);
                        rf.Add(cell?.Formula ?? string.Empty);
                    }
                    rows.Add(rv);
                    formulas.Add(rf);
                }

                string addr = $"{FormulaEvaluator.ToCellReference(sr1, sc1)}:{FormulaEvaluator.ToCellReference(sr2, sc2)}";
                return Task.FromResult<object?>(new { address = addr, sheetName = ws.Name, values = rows, formulas });

            case "excel.setRange":
                if (args.TryGetProperty("values", out var valsEl) && valsEl.ValueKind == JsonValueKind.Array)
                {
                    int rOffset = 0;
                    foreach (JsonElement rowEl in valsEl.EnumerateArray())
                    {
                        if (rowEl.ValueKind != JsonValueKind.Array) continue;
                        int cOffset = 0;
                        foreach (JsonElement cellEl in rowEl.EnumerateArray())
                        {
                            string s = cellEl.ToString();
                            ws.SetCellValue(sr1 + rOffset, sc1 + cOffset, s.StartsWith('=') ? string.Empty : s, s.StartsWith('=') ? s : string.Empty);
                            cOffset++;
                        }
                        rOffset++;
                    }
                }

                if (args.TryGetProperty("fillColor", out var fcEl) && fcEl.GetString() is string fc)
                {
                    string hex = fc.TrimStart('#');
                    for (int r = sr1; r <= sr2; r++)
                    {
                        for (int c = sc1; c <= sc2; c++) ws.GetCell(r, c).BackgroundColorHex = hex;
                    }
                }

                FormulaEvaluator.RecalculateSheet(ws, wb);
                _onMutated();
                return Task.FromResult<object?>(new { ok = true });

            default:
                return Task.FromResult<object?>(new { ok = true });
        }
    }

    private (int R1, int C1, int R2, int C2) ResolveRange(JsonElement args)
    {
        if (args.TryGetProperty("address", out var addrEl) && addrEl.GetString() is string addr && !string.IsNullOrWhiteSpace(addr))
        {
            string[] parts = addr.Split(':');
            var (r1, c1) = FormulaEvaluator.ParseCellReference(parts[0]);
            var (r2, c2) = parts.Length > 1 ? FormulaEvaluator.ParseCellReference(parts[1]) : (r1, c1);
            return (Math.Min(r1, r2), Math.Min(c1, c2), Math.Max(r1, r2), Math.Max(c1, c2));
        }

        return _selectionGetter();
    }
}

/// <summary>
/// Office.js RPC bridge exposing PowerPoint slide listing and slide creation APIs to hosted Web Add-ins.
/// </summary>
public sealed class SlideAddinBridge : IOfficeAddinBridge
{
    private readonly Func<PresentationModel> _presGetter;
    private readonly Func<int> _activeSlideGetter;
    private readonly Action _onMutated;

    public OfficeHostKind HostKind => OfficeHostKind.PowerPoint;

    public SlideAddinBridge(Func<PresentationModel> presGetter, Func<int> activeSlideGetter, Action onMutated)
    {
        _presGetter = presGetter;
        _activeSlideGetter = activeSlideGetter;
        _onMutated = onMutated;
    }

    public Task<object?> HandleRpcAsync(string method, JsonElement args)
    {
        PresentationModel pres = _presGetter();
        switch (method)
        {
            case "ppt.getSlides":
                var slides = pres.Slides.Select((s, i) => new { index = i + 1, title = s.Title, shapeCount = s.Shapes.Count }).ToList();
                return Task.FromResult<object?>(new { activeIndex = _activeSlideGetter() + 1, slides });

            case "ppt.addSlide":
                string title = args.TryGetProperty("title", out var tEl) ? tEl.GetString() ?? "新規スライド" : "新規スライド";
                var ns = new SlideModel { Title = title };
                ns.Shapes.Add(new SlideShapeModel
                {
                    ShapeKind = ShapeKind.TextBox,
                    Text = title,
                    Left = 60,
                    Top = 40,
                    Width = 840,
                    Height = 70,
                    FillColorHex = "Transparent",
                    TextColorHex = "1E293B",
                    FontSizePt = 32,
                    IsBold = true
                });
                pres.Slides.Add(ns);
                _onMutated();
                return Task.FromResult<object?>(new { ok = true, count = pres.Slides.Count });

            default:
                return Task.FromResult<object?>(new { ok = true });
        }
    }
}

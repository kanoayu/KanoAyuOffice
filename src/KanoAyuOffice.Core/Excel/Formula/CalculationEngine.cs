using System.Collections.Concurrent;
using System.Text.RegularExpressions;

namespace KanoAyuOffice.Core.Excel.Formula;

public static class CalculationEngine
{
    private static readonly ConcurrentDictionary<string, FormulaExpr> AstCache = new(StringComparer.Ordinal);

    public static FormulaExpr ParseFormula(string formula)
    {
        string clean = formula.Trim();
        if (clean.StartsWith('='))
        {
            clean = clean.Substring(1).Trim();
        }

        return AstCache.GetOrAdd(clean, key =>
        {
            var tokens = new FormulaLexer(key).Tokenize();
            return new FormulaParser(tokens).Parse();
        });
    }

    public static FormulaValue EvaluateFormulaValue(
        string formula,
        SpreadsheetWorksheetModel sheet,
        SpreadsheetWorkbookModel? workbook = null,
        int row = 1,
        int col = 1,
        bool forceRecalcRefs = false)
    {
        if (string.IsNullOrWhiteSpace(formula))
        {
            return FormulaValue.Blank;
        }

        var expr = ParseFormula(formula);
        var ctx = new FormulaContext(sheet, workbook)
        {
            CurrentRow = row,
            CurrentCol = col,
            ForceRecalcReferencedCells = forceRecalcRefs
        };
        AttachUdfResolver(ctx);

        return EvaluateExpr(expr, ctx);
    }

    public static void RecalculateWorkbook(SpreadsheetWorkbookModel workbook)
    {
        foreach (var sheet in workbook.Worksheets)
        {
            RecalculateWorksheet(sheet, workbook);
        }
    }

    public static void RecalculateWorksheet(SpreadsheetWorksheetModel sheet, SpreadsheetWorkbookModel? workbook = null)
    {
        ClearSpillChildren(sheet);
        var ctx = new FormulaContext(sheet, workbook) { ForceRecalcReferencedCells = true };
        AttachUdfResolver(ctx);

        var formulaCells = sheet.Cells.Values
            .Where(c => !string.IsNullOrWhiteSpace(c.Formula))
            .OrderBy(c => c.Row)
            .ThenBy(c => c.Column)
            .ToList();

        foreach (var cell in formulaCells)
        {
            string key = $"{sheet.Name}!{cell.Row}:{cell.Column}";
            ctx.EvaluatingCells.Clear();
            ctx.EvaluatingCells.Add(key);

            var cellCtx = new FormulaContext(sheet, workbook)
            {
                CurrentRow = cell.Row,
                CurrentCol = cell.Column,
                ForceRecalcReferencedCells = true,
                UdfResolver = ctx.UdfResolver
            };
            foreach (var kv in ctx.EvalCache) cellCtx.EvalCache[kv.Key] = kv.Value;

            var expr = ParseFormula(cell.Formula);
            var val = EvaluateExpr(expr, cellCtx);
            ctx.EvalCache[key] = val;

            if (val.Kind == FormulaValueKind.RangeRef)
            {
                val = FunctionRegistry.ToScalar(val, cellCtx);
            }

            if (val.Kind == FormulaValueKind.Array && val.ArrayValue != null)
            {
                ApplySpillResult(sheet, cell, val.ArrayValue);
            }
            else
            {
                cell.Value = val.ToResultString();
            }
        }
    }

    private static void ClearSpillChildren(SpreadsheetWorksheetModel sheet)
    {
        sheet.SpillRanges.Clear();
        foreach (var cell in sheet.Cells.Values)
        {
            if (!string.IsNullOrEmpty(cell.SpillOwnerKey))
            {
                cell.Value = string.Empty;
                cell.SpillOwnerKey = string.Empty;
            }
        }
    }

    private static void ApplySpillResult(SpreadsheetWorksheetModel sheet, SpreadsheetCellModel origin, FormulaValue[,] arr)
    {
        int rows = arr.GetLength(0);
        int cols = arr.GetLength(1);
        if (rows == 0 || cols == 0)
        {
            origin.Value = string.Empty;
            return;
        }

        if (rows == 1 && cols == 1)
        {
            origin.Value = arr[0, 0].ToResultString();
            return;
        }

        string ownerKey = $"{origin.Row}:{origin.Column}";
        for (int dr = 0; dr < rows; dr++)
        {
            for (int dc = 0; dc < cols; dc++)
            {
                if (dr == 0 && dc == 0) continue;
                var existing = sheet.TryGetCell(origin.Row + dr, origin.Column + dc);
                if (existing != null && (!string.IsNullOrEmpty(existing.Value) || !string.IsNullOrEmpty(existing.Formula)))
                {
                    origin.Value = FormulaValue.ErrorToString(FormulaErrorKind.Spill);
                    return;
                }
            }
        }

        for (int dr = 0; dr < rows; dr++)
        {
            for (int dc = 0; dc < cols; dc++)
            {
                var target = sheet.GetCell(origin.Row + dr, origin.Column + dc);
                target.Value = arr[dr, dc].ToResultString();
                if (dr != 0 || dc != 0)
                {
                    target.SpillOwnerKey = ownerKey;
                }
            }
        }

        sheet.SpillRanges[ownerKey] = (origin.Row + rows - 1, origin.Column + cols - 1);
    }

    private static void AttachUdfResolver(FormulaContext ctx)
    {
        var allModules = new List<VBA.VbaModuleModel>();
        if (ctx.Workbook != null && ctx.Workbook.VbaModules.Count > 0)
        {
            allModules.AddRange(ctx.Workbook.VbaModules);
        }

        var addinModules = Addins.OfficeAddinManager.GetEnabledVbaModules(Addins.OfficeHostKind.Excel);
        if (addinModules.Count > 0)
        {
            allModules.AddRange(addinModules);
        }

        if (allModules.Count == 0)
        {
            return;
        }

        string combinedCode = string.Join("\n", allModules.Select(m => m.Code));
        ctx.UdfResolver = (funcName, argVals) =>
        {
            try
            {
                object?[] rawArgs = argVals.Select(v => v.Kind switch
                {
                    FormulaValueKind.Number => (object?)v.NumberValue,
                    FormulaValueKind.Bool => v.BoolValue,
                    FormulaValueKind.Blank => string.Empty,
                    _ => v.AsString()
                }).ToArray();

                object? res = VBA.VbaEditorService.TryExecuteFunction(combinedCode, funcName, ctx.Workbook ?? new SpreadsheetWorkbookModel(), rawArgs);
                if (res == null) return null;
                if (res is double d) return FormulaValue.FromNumber(d);
                if (res is int i) return FormulaValue.FromNumber(i);
                if (res is long l) return FormulaValue.FromNumber(l);
                if (res is float f) return FormulaValue.FromNumber(f);
                if (res is decimal dec) return FormulaValue.FromNumber((double)dec);
                if (res is bool b) return FormulaValue.FromBool(b);
                return FormulaValue.ParseCellRaw(res.ToString());
            }
            catch
            {
                return null;
            }
        };
    }

    public static FormulaValue EvaluateExpr(FormulaExpr expr, FormulaContext ctx)
    {
        switch (expr)
        {
            case FormulaLiteralExpr lit:
                return lit.Value;

            case FormulaArrayExpr arr:
                return EvalArrayLiteral(arr, ctx);

            case FormulaNameExpr nameExpr:
                return EvalName(nameExpr.Name, ctx);

            case FormulaRefExpr refExpr:
                return EvalRefExpr(refExpr, ctx);

            case FormulaRangeOpExpr rangeOp:
                return EvalRangeOp(rangeOp, ctx);

            case FormulaUnaryExpr un:
                return EvalUnary(un, ctx);

            case FormulaBinaryExpr bin:
                return EvalBinary(bin, ctx);

            case FormulaCallExpr call:
                return EvalCall(call, ctx);

            case FormulaInvokeExpr inv:
                return EvalInvoke(inv, ctx);

            default:
                return FormulaValue.FromError(FormulaErrorKind.Value);
        }
    }

    private static FormulaValue EvalArrayLiteral(FormulaArrayExpr arrExpr, FormulaContext ctx)
    {
        int rows = arrExpr.Rows.Count;
        int cols = rows > 0 ? arrExpr.Rows.Max(r => r.Count) : 0;
        if (rows == 0 || cols == 0)
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        var result = new FormulaValue[rows, cols];
        for (int r = 0; r < rows; r++)
        {
            for (int c = 0; c < cols; c++)
            {
                result[r, c] = c < arrExpr.Rows[r].Count
                    ? FunctionRegistry.ToScalar(EvaluateExpr(arrExpr.Rows[r][c], ctx), ctx)
                    : FormulaValue.FromError(FormulaErrorKind.NA);
            }
        }

        return FormulaValue.FromArray(result);
    }

    private static FormulaValue EvalName(string name, FormulaContext ctx)
    {
        if (ctx.TryGetLocal(name, out var localVal))
        {
            return localVal;
        }

        if (ctx.Workbook != null && ctx.Workbook.DefinedNames.TryGetValue(name, out var defFormula))
        {
            string clean = defFormula.StartsWith('=') ? defFormula.Substring(1) : defFormula;
            if (!ctx.EvaluatingCells.Add($"NAME:{name}"))
            {
                return FormulaValue.FromError(FormulaErrorKind.Ref);
            }

            try
            {
                return EvaluateExpr(ParseFormula(clean), ctx);
            }
            finally
            {
                ctx.EvaluatingCells.Remove($"NAME:{name}");
            }
        }

        return FormulaValue.FromError(FormulaErrorKind.Name);
    }

    private static FormulaValue EvalRefExpr(FormulaRefExpr refExpr, FormulaContext ctx)
    {
        var targetSheet = ctx.ResolveSheet(refExpr.SheetName);
        if (targetSheet == null)
        {
            return FormulaValue.FromError(FormulaErrorKind.Ref);
        }

        var (r1, c1, isColOnly1, isRowOnly1) = ParseFlexibleRef(refExpr.StartRef);
        int r2 = r1;
        int c2 = c1;

        if (!string.IsNullOrEmpty(refExpr.EndRef))
        {
            var (er, ec, isColOnly2, isRowOnly2) = ParseFlexibleRef(refExpr.EndRef);
            if (isColOnly1 && isColOnly2)
            {
                r1 = 1;
                r2 = Math.Max(targetSheet.MaxRow, targetSheet.Cells.Values.Select(x => x.Row).DefaultIfEmpty(1).Max());
                c2 = ec;
            }
            else if (isRowOnly1 && isRowOnly2)
            {
                c1 = 1;
                c2 = Math.Max(targetSheet.MaxColumn, targetSheet.Cells.Values.Select(x => x.Column).DefaultIfEmpty(1).Max());
                r2 = er;
            }
            else
            {
                r2 = er;
                c2 = ec;
            }
        }
        else if (refExpr.IsSpillRef)
        {
            string key = $"{r1}:{c1}";
            if (targetSheet.SpillRanges.TryGetValue(key, out var spillEnd))
            {
                r2 = spillEnd.EndRow;
                c2 = spillEnd.EndCol;
            }
        }

        var range = new FormulaRangeAddress(
            refExpr.SheetName,
            refExpr.EndSheetName,
            Math.Min(r1, r2),
            Math.Min(c1, c2),
            Math.Max(r1, r2),
            Math.Max(c1, c2));

        return FormulaValue.FromRange(range);
    }

    private static FormulaValue EvalRangeOp(FormulaRangeOpExpr op, FormulaContext ctx)
    {
        var l = EvaluateExpr(op.Left, ctx);
        var r = EvaluateExpr(op.Right, ctx);
        if (l.Kind == FormulaValueKind.RangeRef && r.Kind == FormulaValueKind.RangeRef)
        {
            var lr = l.RangeValue;
            var rr = r.RangeValue;
            return FormulaValue.FromRange(new FormulaRangeAddress(
                lr.SheetName ?? rr.SheetName,
                lr.EndSheetName ?? rr.EndSheetName,
                Math.Min(lr.StartRow, rr.StartRow),
                Math.Min(lr.StartCol, rr.StartCol),
                Math.Max(lr.EndRow, rr.EndRow),
                Math.Max(lr.EndCol, rr.EndCol)));
        }

        return FormulaValue.FromError(FormulaErrorKind.Ref);
    }

    private static FormulaValue EvalUnary(FormulaUnaryExpr un, FormulaContext ctx)
    {
        var operand = EvaluateExpr(un.Operand, ctx);
        if (operand.Kind == FormulaValueKind.Array || (operand.Kind == FormulaValueKind.RangeRef && !operand.RangeValue.IsSingleCell))
        {
            var arr = FunctionRegistry.ToArray(operand, ctx);
            return MapArray1(arr, v => ApplyUnaryScalar(un.Operator, v));
        }

        return ApplyUnaryScalar(un.Operator, FunctionRegistry.ToScalar(operand, ctx));
    }

    private static FormulaValue ApplyUnaryScalar(string op, FormulaValue val)
    {
        if (val.Kind == FormulaValueKind.Error) return val;
        if (!val.TryGetNumber(out double d)) return FormulaValue.FromError(FormulaErrorKind.Value);

        return op switch
        {
            "+" => FormulaValue.FromNumber(d),
            "-" => FormulaValue.FromNumber(-d),
            "%" => FormulaValue.FromNumber(d / 100.0, FormulaDisplayHint.Percent),
            _ => FormulaValue.FromError(FormulaErrorKind.Value)
        };
    }

    private static FormulaValue EvalBinary(FormulaBinaryExpr bin, FormulaContext ctx)
    {
        var left = EvaluateExpr(bin.Left, ctx);
        var right = EvaluateExpr(bin.Right, ctx);

        bool lIsArr = left.Kind == FormulaValueKind.Array || (left.Kind == FormulaValueKind.RangeRef && !left.RangeValue.IsSingleCell);
        bool rIsArr = right.Kind == FormulaValueKind.Array || (right.Kind == FormulaValueKind.RangeRef && !right.RangeValue.IsSingleCell);

        if (lIsArr || rIsArr)
        {
            var arrL = FunctionRegistry.ToArray(left, ctx);
            var arrR = FunctionRegistry.ToArray(right, ctx);
            int rows = Math.Max(arrL.GetLength(0), arrR.GetLength(0));
            int cols = Math.Max(arrL.GetLength(1), arrR.GetLength(1));
            var result = new FormulaValue[rows, cols];

            for (int r = 0; r < rows; r++)
            {
                for (int c = 0; c < cols; c++)
                {
                    int lr = arrL.GetLength(0) == 1 ? 0 : r;
                    int lc = arrL.GetLength(1) == 1 ? 0 : c;
                    int rr = arrR.GetLength(0) == 1 ? 0 : r;
                    int rc = arrR.GetLength(1) == 1 ? 0 : c;
                    if (lr >= arrL.GetLength(0) || lc >= arrL.GetLength(1) || rr >= arrR.GetLength(0) || rc >= arrR.GetLength(1))
                    {
                        result[r, c] = FormulaValue.FromError(FormulaErrorKind.NA);
                        continue;
                    }

                    result[r, c] = ApplyBinaryScalar(bin.Operator, arrL[lr, lc], arrR[rr, rc]);
                }
            }

            return FormulaValue.FromArray(result);
        }

        return ApplyBinaryScalar(bin.Operator, FunctionRegistry.ToScalar(left, ctx), FunctionRegistry.ToScalar(right, ctx));
    }

    private static FormulaValue ApplyBinaryScalar(string op, FormulaValue l, FormulaValue r)
    {
        if (l.Kind == FormulaValueKind.Error) return l;
        if (r.Kind == FormulaValueKind.Error) return r;

        if (op == "&")
        {
            return FormulaValue.FromText(l.AsString() + r.AsString());
        }

        if (op is "=" or "<>" or "<" or ">" or "<=" or ">=")
        {
            int cmp = FormulaValue.Compare(l, r);
            bool res = op switch
            {
                "=" => cmp == 0,
                "<>" => cmp != 0,
                "<" => cmp < 0,
                ">" => cmp > 0,
                "<=" => cmp <= 0,
                ">=" => cmp >= 0,
                _ => false
            };
            return FormulaValue.FromBool(res);
        }

        if (!l.TryGetNumber(out double ln) || !r.TryGetNumber(out double rn))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        return op switch
        {
            "+" => FormulaValue.FromNumber(ln + rn),
            "-" => FormulaValue.FromNumber(ln - rn),
            "*" => FormulaValue.FromNumber(ln * rn),
            "/" => Math.Abs(rn) < 1e-15 ? FormulaValue.FromError(FormulaErrorKind.Div0) : FormulaValue.FromNumber(ln / rn),
            "^" => FormulaValue.FromNumber(Math.Pow(ln, rn)),
            _ => FormulaValue.FromError(FormulaErrorKind.Value)
        };
    }

    private static FormulaValue EvalCall(FormulaCallExpr call, FormulaContext ctx)
    {
        if (ctx.TryGetLocal(call.FunctionName, out var localVal) && localVal.Kind == FormulaValueKind.Lambda && localVal.LambdaValue != null)
        {
            var evalArgs = call.Arguments.Select(a => EvaluateExpr(a, ctx)).ToList();
            return FunctionRegistry.InvokeLambda(localVal.LambdaValue, evalArgs, ctx);
        }

        if (FunctionRegistry.TryGetHandler(call.FunctionName, out var handler) && handler != null)
        {
            return handler(call.Arguments, ctx);
        }

        if (ctx.UdfResolver != null)
        {
            var evalArgs = call.Arguments.Select(a => FunctionRegistry.ToScalar(EvaluateExpr(a, ctx), ctx)).ToList();
            var udfResult = ctx.UdfResolver(call.FunctionName, evalArgs);
            if (udfResult != null)
            {
                return udfResult;
            }
        }

        return FormulaValue.FromError(FormulaErrorKind.Name);
    }

    private static FormulaValue EvalInvoke(FormulaInvokeExpr inv, FormulaContext ctx)
    {
        var target = EvaluateExpr(inv.Target, ctx);
        if (target.Kind == FormulaValueKind.Lambda && target.LambdaValue != null)
        {
            var evalArgs = inv.Arguments.Select(a => EvaluateExpr(a, ctx)).ToList();
            return FunctionRegistry.InvokeLambda(target.LambdaValue, evalArgs, ctx);
        }

        return FormulaValue.FromError(FormulaErrorKind.Value);
    }

    public static FormulaValue GetCellValue(SpreadsheetWorksheetModel ws, int row, int col, FormulaContext ctx)
    {
        var cell = ws.TryGetCell(row, col);
        if (cell == null)
        {
            return FormulaValue.Blank;
        }

        if (!string.IsNullOrEmpty(cell.Value) && !ctx.ForceRecalcReferencedCells)
        {
            return FormulaValue.ParseCellRaw(cell.Value);
        }

        if (!string.IsNullOrEmpty(cell.Formula))
        {
            string cacheKey = $"{ws.Name}!{row}:{col}";
            if (ctx.EvalCache.TryGetValue(cacheKey, out var cached))
            {
                return cached;
            }

            if (!ctx.EvaluatingCells.Add(cacheKey))
            {
                return FormulaValue.FromError(FormulaErrorKind.Ref);
            }

            try
            {
                var subCtx = new FormulaContext(ws, ctx.Workbook)
                {
                    CurrentRow = row,
                    CurrentCol = col,
                    ForceRecalcReferencedCells = ctx.ForceRecalcReferencedCells,
                    UdfResolver = ctx.UdfResolver
                };
                foreach (var k in ctx.EvaluatingCells) subCtx.EvaluatingCells.Add(k);
                foreach (var kv in ctx.EvalCache) subCtx.EvalCache[kv.Key] = kv.Value;

                var val = EvaluateExpr(ParseFormula(cell.Formula), subCtx);
                var scalar = FunctionRegistry.ToScalar(val, subCtx);
                ctx.EvalCache[cacheKey] = scalar;
                return scalar;
            }
            finally
            {
                ctx.EvaluatingCells.Remove(cacheKey);
            }
        }

        return FormulaValue.ParseCellRaw(cell.Value);
    }

    public static FormulaValue[,] ResolveRangeToArray(FormulaRangeAddress range, FormulaContext ctx)
    {
        var ws = ctx.ResolveSheet(range.SheetName);
        if (ws == null)
        {
            return new[,] { { FormulaValue.FromError(FormulaErrorKind.Ref) } };
        }

        int r1 = Math.Min(range.StartRow, range.EndRow);
        int r2 = Math.Max(range.StartRow, range.EndRow);
        int c1 = Math.Min(range.StartCol, range.EndCol);
        int c2 = Math.Max(range.StartCol, range.EndCol);

        int rows = Math.Max(1, r2 - r1 + 1);
        int cols = Math.Max(1, c2 - c1 + 1);
        var arr = new FormulaValue[rows, cols];

        for (int r = 0; r < rows; r++)
        {
            for (int c = 0; c < cols; c++)
            {
                arr[r, c] = GetCellValue(ws, r1 + r, c1 + c, ctx);
            }
        }

        return arr;
    }

    private static FormulaValue MapArray1(FormulaValue[,] arr, Func<FormulaValue, FormulaValue> mapper)
    {
        int rows = arr.GetLength(0);
        int cols = arr.GetLength(1);
        var res = new FormulaValue[rows, cols];
        for (int r = 0; r < rows; r++)
        {
            for (int c = 0; c < cols; c++)
            {
                res[r, c] = mapper(arr[r, c]);
            }
        }

        return FormulaValue.FromArray(res);
    }

    private static (int Row, int Col, bool IsColOnly, bool IsRowOnly) ParseFlexibleRef(string token)
    {
        string clean = token.Replace("$", string.Empty).Trim();
        if (Regex.IsMatch(clean, @"^[A-Za-z]{1,3}$"))
        {
            return (1, ColumnLettersToIndex(clean), true, false);
        }

        if (int.TryParse(clean, out int rowOnly))
        {
            return (Math.Max(1, rowOnly), 1, false, true);
        }

        var m = Regex.Match(clean, @"^([A-Za-z]+)([0-9]+)$");
        if (!m.Success)
        {
            return (1, 1, false, false);
        }

        int col = ColumnLettersToIndex(m.Groups[1].Value);
        int row = int.Parse(m.Groups[2].Value);
        return (Math.Max(1, row), Math.Max(1, col), false, false);
    }

    public static int ColumnLettersToIndex(string colStr)
    {
        int col = 0;
        foreach (char ch in colStr.ToUpperInvariant())
        {
            col = col * 26 + (ch - 'A' + 1);
        }

        return Math.Max(1, col);
    }
}

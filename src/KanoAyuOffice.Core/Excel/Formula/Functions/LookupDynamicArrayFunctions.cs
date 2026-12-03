using System.Text.RegularExpressions;

namespace KanoAyuOffice.Core.Excel.Formula.Functions;

public static class LookupDynamicArrayFunctions
{
    public static void RegisterAll()
    {
        FunctionRegistry.Register("XLOOKUP", EvalXLookup);
        FunctionRegistry.Register("XMATCH", EvalXMatch);
        FunctionRegistry.Register("VLOOKUP", EvalVLookup);
        FunctionRegistry.Register("HLOOKUP", EvalHLookup);
        FunctionRegistry.Register("LOOKUP", EvalLookup);
        FunctionRegistry.Register("INDEX", EvalIndex);
        FunctionRegistry.Register("MATCH", EvalMatch);
        FunctionRegistry.Register("OFFSET", EvalOffset);
        FunctionRegistry.Register("INDIRECT", EvalIndirect);
        FunctionRegistry.RegisterLazy("CHOOSE", EvalChoose);
        FunctionRegistry.Register("ROW", EvalRow);
        FunctionRegistry.Register("ROWS", EvalRows);
        FunctionRegistry.Register("COLUMN", EvalColumn);
        FunctionRegistry.Register("COLUMNS", EvalColumns);
        FunctionRegistry.Register("ADDRESS", EvalAddress);
        FunctionRegistry.Register("TRANSPOSE", EvalTranspose);
        FunctionRegistry.Register("AREAS", EvalAreas);
        FunctionRegistry.Register("FORMULATEXT", EvalFormulaText);
        FunctionRegistry.Register("HYPERLINK", EvalHyperlink);

        FunctionRegistry.Register("FILTER", EvalFilter);
        FunctionRegistry.Register("SORT", EvalSort);
        FunctionRegistry.Register("SORTBY", EvalSortBy);
        FunctionRegistry.Register("UNIQUE", EvalUnique);
        FunctionRegistry.Register("SEQUENCE", EvalSequence);
        FunctionRegistry.Register("RANDARRAY", EvalRandArray);
        FunctionRegistry.Register("VSTACK", EvalVStack);
        FunctionRegistry.Register("HSTACK", EvalHStack);
        FunctionRegistry.Register("TOROW", (a, c) => EvalToLinear(a, c, true));
        FunctionRegistry.Register("TOCOL", (a, c) => EvalToLinear(a, c, false));
        FunctionRegistry.Register("WRAPROWS", (a, c) => EvalWrap(a, c, true));
        FunctionRegistry.Register("WRAPCOLS", (a, c) => EvalWrap(a, c, false));
        FunctionRegistry.Register("TAKE", EvalTake);
        FunctionRegistry.Register("DROP", EvalDrop);
        FunctionRegistry.Register("CHOOSEROWS", (a, c) => EvalChooseSlices(a, c, true));
        FunctionRegistry.Register("CHOOSECOLS", (a, c) => EvalChooseSlices(a, c, false));
        FunctionRegistry.Register("EXPAND", EvalExpand);
        FunctionRegistry.Register("GROUPBY", EvalGroupBy);
        FunctionRegistry.Register("PIVOTBY", EvalPivotBy);
        FunctionRegistry.Register("PERCENTOF", EvalPercentOf);

        FunctionRegistry.Register("TEXTBEFORE", (a, c) => EvalTextBeforeAfter(a, c, true));
        FunctionRegistry.Register("TEXTAFTER", (a, c) => EvalTextBeforeAfter(a, c, false));
        FunctionRegistry.Register("TEXTSPLIT", EvalTextSplit);
        FunctionRegistry.Register("REGEXEXTRACT", EvalRegexExtract);
        FunctionRegistry.Register("REGEXREPLACE", EvalRegexReplace);
        FunctionRegistry.Register("REGEXTEST", EvalRegexTest);
    }

    private static bool MatchValues(FormulaValue item, FormulaValue lookup, int matchMode)
    {
        if (matchMode == 2)
        {
            return FormulaValue.MatchWildcard(item.AsString(), lookup.AsString());
        }

        return FormulaValue.Compare(item, lookup) == 0;
    }

    private static int FindMatchIndex(List<FormulaValue> items, FormulaValue lookup, int matchMode, int searchMode)
    {
        if (matchMode == 0 || matchMode == 2)
        {
            if (searchMode == -1)
            {
                for (int i = items.Count - 1; i >= 0; i--)
                {
                    if (MatchValues(items[i], lookup, matchMode)) return i;
                }

                return -1;
            }

            for (int i = 0; i < items.Count; i++)
            {
                if (MatchValues(items[i], lookup, matchMode)) return i;
            }

            return -1;
        }

        int bestIdx = -1;
        for (int i = 0; i < items.Count; i++)
        {
            int cmp = FormulaValue.Compare(items[i], lookup);
            if (cmp == 0) return i;
            if (matchMode == -1 && cmp < 0)
            {
                if (bestIdx == -1 || FormulaValue.Compare(items[i], items[bestIdx]) > 0) bestIdx = i;
            }
            else if (matchMode == 1 && cmp > 0)
            {
                if (bestIdx == -1 || FormulaValue.Compare(items[i], items[bestIdx]) < 0) bestIdx = i;
            }
        }

        return bestIdx;
    }

    private static List<FormulaValue> ExtractVector(FormulaValue[,] arr)
    {
        var list = new List<FormulaValue>();
        int rows = arr.GetLength(0);
        int cols = arr.GetLength(1);
        for (int r = 0; r < rows; r++)
        {
            for (int c = 0; c < cols; c++) list.Add(arr[r, c]);
        }

        return list;
    }

    private static FormulaValue EvalXLookup(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 3) return FormulaValue.FromError(FormulaErrorKind.Value);
        var lookup = FunctionRegistry.ToScalar(args[0], ctx);
        var lookupArr = FunctionRegistry.ToArray(args[1], ctx);
        var returnArr = FunctionRegistry.ToArray(args[2], ctx);
        var notFound = args.Count >= 4 && !args[3].IsOmitted ? args[3] : FormulaValue.FromError(FormulaErrorKind.NA);
        int matchMode = args.Count >= 5 && !args[4].IsOmitted && FunctionRegistry.ToScalar(args[4], ctx).TryGetNumber(out double mm) ? (int)mm : 0;
        int searchMode = args.Count >= 6 && !args[5].IsOmitted && FunctionRegistry.ToScalar(args[5], ctx).TryGetNumber(out double sm) ? (int)sm : 1;

        bool vertical = lookupArr.GetLength(0) >= lookupArr.GetLength(1);
        var vec = ExtractVector(lookupArr);
        int idx = FindMatchIndex(vec, lookup, matchMode, searchMode);
        if (idx < 0) return notFound;

        if (vertical)
        {
            if (idx >= returnArr.GetLength(0)) return FormulaValue.FromError(FormulaErrorKind.Ref);
            int cols = returnArr.GetLength(1);
            if (cols == 1) return returnArr[idx, 0];
            var row = new FormulaValue[1, cols];
            for (int c = 0; c < cols; c++) row[0, c] = returnArr[idx, c];
            return FormulaValue.FromArray(row);
        }

        if (idx >= returnArr.GetLength(1)) return FormulaValue.FromError(FormulaErrorKind.Ref);
        int rows = returnArr.GetLength(0);
        if (rows == 1) return returnArr[0, idx];
        var col = new FormulaValue[rows, 1];
        for (int r = 0; r < rows; r++) col[r, 0] = returnArr[r, idx];
        return FormulaValue.FromArray(col);
    }

    private static FormulaValue EvalXMatch(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        var lookup = FunctionRegistry.ToScalar(args[0], ctx);
        var vec = ExtractVector(FunctionRegistry.ToArray(args[1], ctx));
        int matchMode = args.Count >= 3 && !args[2].IsOmitted && FunctionRegistry.ToScalar(args[2], ctx).TryGetNumber(out double mm) ? (int)mm : 0;
        int searchMode = args.Count >= 4 && !args[3].IsOmitted && FunctionRegistry.ToScalar(args[3], ctx).TryGetNumber(out double sm) ? (int)sm : 1;

        int idx = FindMatchIndex(vec, lookup, matchMode, searchMode);
        return idx >= 0 ? FormulaValue.FromNumber(idx + 1) : FormulaValue.FromError(FormulaErrorKind.NA);
    }

    private static FormulaValue EvalVLookup(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 3) return FormulaValue.FromError(FormulaErrorKind.Value);
        var lookup = FunctionRegistry.ToScalar(args[0], ctx);
        var table = FunctionRegistry.ToArray(args[1], ctx);
        if (!FunctionRegistry.ToScalar(args[2], ctx).TryGetNumber(out double colIdxD)) return FormulaValue.FromError(FormulaErrorKind.Value);
        int colIdx = (int)colIdxD;
        bool approx = args.Count < 4 || args[3].IsOmitted || (FunctionRegistry.ToScalar(args[3], ctx).TryGetBool(out bool b) && b);

        if (colIdx < 1 || colIdx > table.GetLength(1)) return FormulaValue.FromError(FormulaErrorKind.Ref);
        int rows = table.GetLength(0);

        if (!approx)
        {
            int mm = (lookup.Kind == FormulaValueKind.Text && (lookup.TextValue.Contains('*') || lookup.TextValue.Contains('?'))) ? 2 : 0;
            for (int r = 0; r < rows; r++)
            {
                if (MatchValues(table[r, 0], lookup, mm)) return table[r, colIdx - 1];
            }

            return FormulaValue.FromError(FormulaErrorKind.NA);
        }

        int bestRow = -1;
        for (int r = 0; r < rows; r++)
        {
            int cmp = FormulaValue.Compare(table[r, 0], lookup);
            if (cmp == 0) return table[r, colIdx - 1];
            if (cmp < 0) bestRow = r;
        }

        return bestRow >= 0 ? table[bestRow, colIdx - 1] : FormulaValue.FromError(FormulaErrorKind.NA);
    }

    private static FormulaValue EvalHLookup(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 3) return FormulaValue.FromError(FormulaErrorKind.Value);
        var lookup = FunctionRegistry.ToScalar(args[0], ctx);
        var table = FunctionRegistry.ToArray(args[1], ctx);
        if (!FunctionRegistry.ToScalar(args[2], ctx).TryGetNumber(out double rowIdxD)) return FormulaValue.FromError(FormulaErrorKind.Value);
        int rowIdx = (int)rowIdxD;
        bool approx = args.Count < 4 || args[3].IsOmitted || (FunctionRegistry.ToScalar(args[3], ctx).TryGetBool(out bool b) && b);

        if (rowIdx < 1 || rowIdx > table.GetLength(0)) return FormulaValue.FromError(FormulaErrorKind.Ref);
        int cols = table.GetLength(1);

        if (!approx)
        {
            for (int c = 0; c < cols; c++)
            {
                if (FormulaValue.Compare(table[0, c], lookup) == 0) return table[rowIdx - 1, c];
            }

            return FormulaValue.FromError(FormulaErrorKind.NA);
        }

        int bestCol = -1;
        for (int c = 0; c < cols; c++)
        {
            int cmp = FormulaValue.Compare(table[0, c], lookup);
            if (cmp == 0) return table[rowIdx - 1, c];
            if (cmp < 0) bestCol = c;
        }

        return bestCol >= 0 ? table[rowIdx - 1, bestCol] : FormulaValue.FromError(FormulaErrorKind.NA);
    }

    private static FormulaValue EvalLookup(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        var lookup = FunctionRegistry.ToScalar(args[0], ctx);
        var lVec = ExtractVector(FunctionRegistry.ToArray(args[1], ctx));
        var rVec = args.Count >= 3 ? ExtractVector(FunctionRegistry.ToArray(args[2], ctx)) : lVec;
        int best = -1;
        for (int i = 0; i < lVec.Count; i++)
        {
            if (FormulaValue.Compare(lVec[i], lookup) <= 0) best = i;
        }

        return best >= 0 && best < rVec.Count ? rVec[best] : FormulaValue.FromError(FormulaErrorKind.NA);
    }

    private static FormulaValue EvalIndex(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        var arr = FunctionRegistry.ToArray(args[0], ctx);
        int rowNum = FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double rd) ? (int)rd : 0;
        int colNum = args.Count >= 3 && !args[2].IsOmitted && FunctionRegistry.ToScalar(args[2], ctx).TryGetNumber(out double cd) ? (int)cd : 0;

        int rows = arr.GetLength(0);
        int cols = arr.GetLength(1);
        if (rows == 1 && args.Count < 3)
        {
            colNum = rowNum;
            rowNum = 1;
        }
        else if (cols == 1 && args.Count < 3)
        {
            colNum = 1;
        }

        if (rowNum > rows || colNum > cols || rowNum < 0 || colNum < 0) return FormulaValue.FromError(FormulaErrorKind.Ref);
        if (rowNum == 0 && colNum == 0) return FormulaValue.FromArray(arr);

        if (rowNum == 0)
        {
            var colSlice = new FormulaValue[rows, 1];
            for (int r = 0; r < rows; r++) colSlice[r, 0] = arr[r, colNum - 1];
            return FormulaValue.FromArray(colSlice);
        }

        if (colNum == 0)
        {
            var rowSlice = new FormulaValue[1, cols];
            for (int c = 0; c < cols; c++) rowSlice[0, c] = arr[rowNum - 1, c];
            return FormulaValue.FromArray(rowSlice);
        }

        if (args[0].Kind == FormulaValueKind.RangeRef)
        {
            var rr = args[0].RangeValue;
            return FormulaValue.FromRange(new FormulaRangeAddress(
                rr.SheetName, null, rr.StartRow + rowNum - 1, rr.StartCol + colNum - 1, rr.StartRow + rowNum - 1, rr.StartCol + colNum - 1));
        }

        return arr[rowNum - 1, colNum - 1];
    }

    private static FormulaValue EvalMatch(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        var lookup = FunctionRegistry.ToScalar(args[0], ctx);
        var vec = ExtractVector(FunctionRegistry.ToArray(args[1], ctx));
        int matchType = args.Count >= 3 && FunctionRegistry.ToScalar(args[2], ctx).TryGetNumber(out double mt) ? (int)mt : 1;
        int matchMode = matchType == 0
            ? (lookup.Kind == FormulaValueKind.Text && (lookup.TextValue.Contains('*') || lookup.TextValue.Contains('?')) ? 2 : 0)
            : (matchType > 0 ? -1 : 1);

        int idx = FindMatchIndex(vec, lookup, matchMode, 1);
        return idx >= 0 ? FormulaValue.FromNumber(idx + 1) : FormulaValue.FromError(FormulaErrorKind.NA);
    }

    private static FormulaValue EvalOffset(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 3 || args[0].Kind != FormulaValueKind.RangeRef) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double rOff) ||
            !FunctionRegistry.ToScalar(args[2], ctx).TryGetNumber(out double cOff))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        var baseRef = args[0].RangeValue;
        int r1 = baseRef.StartRow + (int)rOff;
        int c1 = baseRef.StartCol + (int)cOff;
        int h = args.Count >= 4 && !args[3].IsOmitted && FunctionRegistry.ToScalar(args[3], ctx).TryGetNumber(out double hd)
            ? (int)hd
            : (baseRef.EndRow - baseRef.StartRow + 1);
        int w = args.Count >= 5 && !args[4].IsOmitted && FunctionRegistry.ToScalar(args[4], ctx).TryGetNumber(out double wd)
            ? (int)wd
            : (baseRef.EndCol - baseRef.StartCol + 1);

        if (r1 < 1 || c1 < 1 || h < 1 || w < 1) return FormulaValue.FromError(FormulaErrorKind.Ref);
        return FormulaValue.FromRange(new FormulaRangeAddress(baseRef.SheetName, null, r1, c1, r1 + h - 1, c1 + w - 1));
    }

    private static FormulaValue EvalIndirect(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        string refText = FunctionRegistry.ToScalar(args[0], ctx).AsString();
        if (string.IsNullOrWhiteSpace(refText)) return FormulaValue.FromError(FormulaErrorKind.Ref);
        try
        {
            var expr = CalculationEngine.ParseFormula(refText);
            return CalculationEngine.EvaluateExpr(expr, ctx);
        }
        catch
        {
            return FormulaValue.FromError(FormulaErrorKind.Ref);
        }
    }

    private static FormulaValue EvalChoose(List<FormulaExpr> args, FormulaContext ctx)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        var idxVal = FunctionRegistry.ToScalar(CalculationEngine.EvaluateExpr(args[0], ctx), ctx);
        if (!idxVal.TryGetNumber(out double idxD)) return FormulaValue.FromError(FormulaErrorKind.Value);
        int idx = (int)idxD;
        if (idx < 1 || idx >= args.Count) return FormulaValue.FromError(FormulaErrorKind.Value);
        return CalculationEngine.EvaluateExpr(args[idx], ctx);
    }

    private static FormulaValue EvalRow(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0 || args[0].IsOmitted) return FormulaValue.FromNumber(ctx.CurrentRow);
        if (args[0].Kind == FormulaValueKind.RangeRef) return FormulaValue.FromNumber(args[0].RangeValue.StartRow);
        return FormulaValue.FromError(FormulaErrorKind.Value);
    }

    private static FormulaValue EvalRows(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (args[0].Kind == FormulaValueKind.RangeRef)
        {
            return FormulaValue.FromNumber(Math.Abs(args[0].RangeValue.EndRow - args[0].RangeValue.StartRow) + 1);
        }

        return FormulaValue.FromNumber(FunctionRegistry.ToArray(args[0], ctx).GetLength(0));
    }

    private static FormulaValue EvalColumn(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0 || args[0].IsOmitted) return FormulaValue.FromNumber(ctx.CurrentCol);
        if (args[0].Kind == FormulaValueKind.RangeRef) return FormulaValue.FromNumber(args[0].RangeValue.StartCol);
        return FormulaValue.FromError(FormulaErrorKind.Value);
    }

    private static FormulaValue EvalColumns(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (args[0].Kind == FormulaValueKind.RangeRef)
        {
            return FormulaValue.FromNumber(Math.Abs(args[0].RangeValue.EndCol - args[0].RangeValue.StartCol) + 1);
        }

        return FormulaValue.FromNumber(FunctionRegistry.ToArray(args[0], ctx).GetLength(1));
    }

    private static FormulaValue EvalAddress(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double rD) ||
            !FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double cD))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        int r = (int)rD, c = (int)cD;
        if (r < 1 || c < 1) return FormulaValue.FromError(FormulaErrorKind.Value);
        int absNum = args.Count >= 3 && !args[2].IsOmitted && FunctionRegistry.ToScalar(args[2], ctx).TryGetNumber(out double a) ? (int)a : 1;
        string rawRef = FormulaEvaluator.ToCellReference(r, c);
        string colPart = Regex.Match(rawRef, @"^[A-Z]+").Value;
        string rowPart = r.ToString();
        string formatted = absNum switch
        {
            1 => $"${colPart}${rowPart}",
            2 => $"{colPart}${rowPart}",
            3 => $"${colPart}{rowPart}",
            _ => rawRef
        };

        if (args.Count >= 5 && !args[4].IsOmitted)
        {
            string sheet = FunctionRegistry.ToScalar(args[4], ctx).AsString();
            if (!string.IsNullOrEmpty(sheet)) formatted = $"{sheet}!{formatted}";
        }

        return FormulaValue.FromText(formatted);
    }

    private static FormulaValue EvalTranspose(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        var arr = FunctionRegistry.ToArray(args[0], ctx);
        int rows = arr.GetLength(0), cols = arr.GetLength(1);
        var res = new FormulaValue[cols, rows];
        for (int r = 0; r < rows; r++)
        {
            for (int c = 0; c < cols; c++) res[c, r] = arr[r, c];
        }

        return FormulaValue.FromArray(res);
    }

    private static FormulaValue EvalAreas(List<FormulaValue> args, FormulaContext ctx)
    {
        return FormulaValue.FromNumber(Math.Max(1, args.Count));
    }

    private static FormulaValue EvalFormulaText(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0 || args[0].Kind != FormulaValueKind.RangeRef) return FormulaValue.FromError(FormulaErrorKind.NA);
        var r = args[0].RangeValue;
        var ws = ctx.ResolveSheet(r.SheetName);
        var cell = ws?.TryGetCell(r.StartRow, r.StartCol);
        return cell != null && !string.IsNullOrEmpty(cell.Formula)
            ? FormulaValue.FromText(cell.Formula)
            : FormulaValue.FromError(FormulaErrorKind.NA);
    }

    private static FormulaValue EvalHyperlink(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        return args.Count >= 2 ? FunctionRegistry.ToScalar(args[1], ctx) : FunctionRegistry.ToScalar(args[0], ctx);
    }

    private static FormulaValue EvalFilter(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        var arr = FunctionRegistry.ToArray(args[0], ctx);
        var inc = FunctionRegistry.ToArray(args[1], ctx);
        var ifEmpty = args.Count >= 3 ? args[2] : FormulaValue.FromError(FormulaErrorKind.Calc);

        int rows = arr.GetLength(0), cols = arr.GetLength(1);
        var keptRows = new List<int>();
        for (int r = 0; r < rows && r < inc.GetLength(0); r++)
        {
            if (inc[r, 0].TryGetBool(out bool b) && b) keptRows.Add(r);
        }

        if (keptRows.Count == 0) return ifEmpty;
        var res = new FormulaValue[keptRows.Count, cols];
        for (int r = 0; r < keptRows.Count; r++)
        {
            for (int c = 0; c < cols; c++) res[r, c] = arr[keptRows[r], c];
        }

        return FormulaValue.FromArray(res);
    }

    private static FormulaValue EvalSort(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        var arr = FunctionRegistry.ToArray(args[0], ctx);
        int sortIdx = args.Count >= 2 && !args[1].IsOmitted && FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double si) ? (int)si - 1 : 0;
        int sortOrder = args.Count >= 3 && !args[2].IsOmitted && FunctionRegistry.ToScalar(args[2], ctx).TryGetNumber(out double so) ? (int)so : 1;

        int rows = arr.GetLength(0), cols = arr.GetLength(1);
        if (sortIdx < 0 || sortIdx >= cols) return FormulaValue.FromError(FormulaErrorKind.Value);

        var rowIndices = Enumerable.Range(0, rows).OrderBy(r => arr[r, sortIdx], Comparer<FormulaValue>.Create((a, b) =>
        {
            int cmp = FormulaValue.Compare(a, b);
            return sortOrder < 0 ? -cmp : cmp;
        })).ToList();

        var res = new FormulaValue[rows, cols];
        for (int r = 0; r < rows; r++)
        {
            for (int c = 0; c < cols; c++) res[r, c] = arr[rowIndices[r], c];
        }

        return FormulaValue.FromArray(res);
    }

    private static FormulaValue EvalSortBy(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        var arr = FunctionRegistry.ToArray(args[0], ctx);
        int rows = arr.GetLength(0), cols = arr.GetLength(1);

        var sortKeys = new List<(FormulaValue[,] KeyArr, int Order)>();
        for (int i = 1; i < args.Count; i += 2)
        {
            var keyArr = FunctionRegistry.ToArray(args[i], ctx);
            int order = i + 1 < args.Count && FunctionRegistry.ToScalar(args[i + 1], ctx).TryGetNumber(out double o) ? (int)o : 1;
            sortKeys.Add((keyArr, order));
        }

        var rowIndices = Enumerable.Range(0, rows).ToList();
        rowIndices.Sort((r1, r2) =>
        {
            foreach (var (keyArr, order) in sortKeys)
            {
                var v1 = r1 < keyArr.GetLength(0) ? keyArr[r1, 0] : FormulaValue.Blank;
                var v2 = r2 < keyArr.GetLength(0) ? keyArr[r2, 0] : FormulaValue.Blank;
                int cmp = FormulaValue.Compare(v1, v2);
                if (cmp != 0) return order < 0 ? -cmp : cmp;
            }

            return 0;
        });

        var res = new FormulaValue[rows, cols];
        for (int r = 0; r < rows; r++)
        {
            for (int c = 0; c < cols; c++) res[r, c] = arr[rowIndices[r], c];
        }

        return FormulaValue.FromArray(res);
    }

    private static FormulaValue EvalUnique(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        var arr = FunctionRegistry.ToArray(args[0], ctx);
        bool exactlyOnce = args.Count >= 3 && FunctionRegistry.ToScalar(args[2], ctx).TryGetBool(out bool eo) && eo;

        int rows = arr.GetLength(0), cols = arr.GetLength(1);
        var keys = new List<(int Row, string Key)>();
        var counts = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);

        for (int r = 0; r < rows; r++)
        {
            var parts = new string[cols];
            for (int c = 0; c < cols; c++) parts[c] = arr[r, c].AsString();
            string key = string.Join("\u001F", parts);
            keys.Add((r, key));
            counts[key] = counts.TryGetValue(key, out int cnt) ? cnt + 1 : 1;
        }

        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var uniqueRows = new List<int>();
        foreach (var (row, key) in keys)
        {
            if (exactlyOnce && counts[key] > 1) continue;
            if (seen.Add(key)) uniqueRows.Add(row);
        }

        if (uniqueRows.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Calc);
        var res = new FormulaValue[uniqueRows.Count, cols];
        for (int r = 0; r < uniqueRows.Count; r++)
        {
            for (int c = 0; c < cols; c++) res[r, c] = arr[uniqueRows[r], c];
        }

        return FormulaValue.FromArray(res);
    }

    private static FormulaValue EvalSequence(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0 || !FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double rD))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        int rows = (int)rD;
        int cols = args.Count >= 2 && !args[1].IsOmitted && FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double cD) ? (int)cD : 1;
        double start = args.Count >= 3 && !args[2].IsOmitted && FunctionRegistry.ToScalar(args[2], ctx).TryGetNumber(out double sD) ? sD : 1.0;
        double step = args.Count >= 4 && !args[3].IsOmitted && FunctionRegistry.ToScalar(args[3], ctx).TryGetNumber(out double stD) ? stD : 1.0;
        if (rows < 1 || cols < 1) return FormulaValue.FromError(FormulaErrorKind.Value);

        var res = new FormulaValue[rows, cols];
        double cur = start;
        for (int r = 0; r < rows; r++)
        {
            for (int c = 0; c < cols; c++)
            {
                res[r, c] = FormulaValue.FromNumber(cur);
                cur += step;
            }
        }

        return FormulaValue.FromArray(res);
    }

    private static FormulaValue EvalRandArray(List<FormulaValue> args, FormulaContext ctx)
    {
        int rows = args.Count >= 1 && !args[0].IsOmitted && FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double rD) ? (int)rD : 1;
        int cols = args.Count >= 2 && !args[1].IsOmitted && FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double cD) ? (int)cD : 1;
        double min = args.Count >= 3 && !args[2].IsOmitted && FunctionRegistry.ToScalar(args[2], ctx).TryGetNumber(out double mn) ? mn : 0.0;
        double max = args.Count >= 4 && !args[3].IsOmitted && FunctionRegistry.ToScalar(args[3], ctx).TryGetNumber(out double mx) ? mx : 1.0;
        bool whole = args.Count >= 5 && !args[4].IsOmitted && FunctionRegistry.ToScalar(args[4], ctx).TryGetBool(out bool w) && w;
        if (rows < 1 || cols < 1 || min > max) return FormulaValue.FromError(FormulaErrorKind.Value);

        var rng = new Random();
        var res = new FormulaValue[rows, cols];
        for (int r = 0; r < rows; r++)
        {
            for (int c = 0; c < cols; c++)
            {
                double val = whole
                    ? rng.Next((int)Math.Ceiling(min), (int)Math.Floor(max) + 1)
                    : min + rng.NextDouble() * (max - min);
                res[r, c] = FormulaValue.FromNumber(val);
            }
        }

        return FormulaValue.FromArray(res);
    }

    private static FormulaValue EvalVStack(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        var arrays = args.Select(a => FunctionRegistry.ToArray(a, ctx)).ToList();
        int totalRows = arrays.Sum(a => a.GetLength(0));
        int maxCols = arrays.Max(a => a.GetLength(1));
        var res = new FormulaValue[totalRows, maxCols];
        int rowOffset = 0;

        foreach (var arr in arrays)
        {
            for (int r = 0; r < arr.GetLength(0); r++)
            {
                for (int c = 0; c < maxCols; c++)
                {
                    res[rowOffset + r, c] = c < arr.GetLength(1) ? arr[r, c] : FormulaValue.FromError(FormulaErrorKind.NA);
                }
            }

            rowOffset += arr.GetLength(0);
        }

        return FormulaValue.FromArray(res);
    }

    private static FormulaValue EvalHStack(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        var arrays = args.Select(a => FunctionRegistry.ToArray(a, ctx)).ToList();
        int maxRows = arrays.Max(a => a.GetLength(0));
        int totalCols = arrays.Sum(a => a.GetLength(1));
        var res = new FormulaValue[maxRows, totalCols];
        int colOffset = 0;

        foreach (var arr in arrays)
        {
            for (int r = 0; r < maxRows; r++)
            {
                for (int c = 0; c < arr.GetLength(1); c++)
                {
                    res[r, colOffset + c] = r < arr.GetLength(0) ? arr[r, c] : FormulaValue.FromError(FormulaErrorKind.NA);
                }
            }

            colOffset += arr.GetLength(1);
        }

        return FormulaValue.FromArray(res);
    }

    private static FormulaValue EvalToLinear(List<FormulaValue> args, FormulaContext ctx, bool toRow)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        var arr = FunctionRegistry.ToArray(args[0], ctx);
        int ignore = args.Count >= 2 && FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double ig) ? (int)ig : 0;
        var items = new List<FormulaValue>();

        for (int r = 0; r < arr.GetLength(0); r++)
        {
            for (int c = 0; c < arr.GetLength(1); c++)
            {
                var v = arr[r, c];
                if ((ignore == 1 || ignore == 3) && v.Kind == FormulaValueKind.Blank) continue;
                if ((ignore == 2 || ignore == 3) && v.Kind == FormulaValueKind.Error) continue;
                items.Add(v);
            }
        }

        if (items.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Calc);
        var res = toRow ? new FormulaValue[1, items.Count] : new FormulaValue[items.Count, 1];
        for (int i = 0; i < items.Count; i++)
        {
            if (toRow) res[0, i] = items[i];
            else res[i, 0] = items[i];
        }

        return FormulaValue.FromArray(res);
    }

    private static FormulaValue EvalWrap(List<FormulaValue> args, FormulaContext ctx, bool wrapRows)
    {
        if (args.Count < 2 || !FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double wcD)) return FormulaValue.FromError(FormulaErrorKind.Value);
        int wrapCount = (int)wcD;
        if (wrapCount < 1) return FormulaValue.FromError(FormulaErrorKind.Value);

        var items = ExtractVector(FunctionRegistry.ToArray(args[0], ctx));
        var pad = args.Count >= 3 ? FunctionRegistry.ToScalar(args[2], ctx) : FormulaValue.FromError(FormulaErrorKind.NA);
        int chunks = (items.Count + wrapCount - 1) / wrapCount;
        var res = wrapRows ? new FormulaValue[chunks, wrapCount] : new FormulaValue[wrapCount, chunks];

        for (int i = 0; i < chunks * wrapCount; i++)
        {
            var val = i < items.Count ? items[i] : pad;
            int a = i / wrapCount;
            int b = i % wrapCount;
            if (wrapRows) res[a, b] = val;
            else res[b, a] = val;
        }

        return FormulaValue.FromArray(res);
    }

    private static FormulaValue EvalTake(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        var arr = FunctionRegistry.ToArray(args[0], ctx);
        int rows = arr.GetLength(0), cols = arr.GetLength(1);
        int takeR = !args[1].IsOmitted && FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double tr) ? (int)tr : rows;
        int takeC = args.Count >= 3 && !args[2].IsOmitted && FunctionRegistry.ToScalar(args[2], ctx).TryGetNumber(out double tc) ? (int)tc : cols;

        int rCount = Math.Min(rows, Math.Abs(takeR));
        int cCount = Math.Min(cols, Math.Abs(takeC));
        if (rCount == 0 || cCount == 0) return FormulaValue.FromError(FormulaErrorKind.Calc);

        int rStart = takeR >= 0 ? 0 : rows - rCount;
        int cStart = takeC >= 0 ? 0 : cols - cCount;
        var res = new FormulaValue[rCount, cCount];
        for (int r = 0; r < rCount; r++)
        {
            for (int c = 0; c < cCount; c++) res[r, c] = arr[rStart + r, cStart + c];
        }

        return FormulaValue.FromArray(res);
    }

    private static FormulaValue EvalDrop(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        var arr = FunctionRegistry.ToArray(args[0], ctx);
        int rows = arr.GetLength(0), cols = arr.GetLength(1);
        int dropR = !args[1].IsOmitted && FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double dr) ? (int)dr : 0;
        int dropC = args.Count >= 3 && !args[2].IsOmitted && FunctionRegistry.ToScalar(args[2], ctx).TryGetNumber(out double dc) ? (int)dc : 0;

        int rStart = dropR >= 0 ? dropR : 0;
        int rEnd = dropR >= 0 ? rows : rows + dropR;
        int cStart = dropC >= 0 ? dropC : 0;
        int cEnd = dropC >= 0 ? cols : cols + dropC;
        if (rEnd <= rStart || cEnd <= cStart) return FormulaValue.FromError(FormulaErrorKind.Calc);

        var res = new FormulaValue[rEnd - rStart, cEnd - cStart];
        for (int r = rStart; r < rEnd; r++)
        {
            for (int c = cStart; c < cEnd; c++) res[r - rStart, c - cStart] = arr[r, c];
        }

        return FormulaValue.FromArray(res);
    }

    private static FormulaValue EvalChooseSlices(List<FormulaValue> args, FormulaContext ctx, bool chooseRows)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        var arr = FunctionRegistry.ToArray(args[0], ctx);
        int rows = arr.GetLength(0), cols = arr.GetLength(1);
        var indices = new List<int>();
        foreach (var item in FunctionRegistry.FlattenValues(args.Skip(1), ctx))
        {
            if (!item.TryGetNumber(out double idxD)) return FormulaValue.FromError(FormulaErrorKind.Value);
            int idx = (int)idxD;
            int max = chooseRows ? rows : cols;
            int actual = idx > 0 ? idx - 1 : max + idx;
            if (actual < 0 || actual >= max) return FormulaValue.FromError(FormulaErrorKind.Value);
            indices.Add(actual);
        }

        if (chooseRows)
        {
            var res = new FormulaValue[indices.Count, cols];
            for (int r = 0; r < indices.Count; r++)
            {
                for (int c = 0; c < cols; c++) res[r, c] = arr[indices[r], c];
            }

            return FormulaValue.FromArray(res);
        }

        var resCols = new FormulaValue[rows, indices.Count];
        for (int r = 0; r < rows; r++)
        {
            for (int c = 0; c < indices.Count; c++) resCols[r, c] = arr[r, indices[c]];
        }

        return FormulaValue.FromArray(resCols);
    }

    private static FormulaValue EvalExpand(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        var arr = FunctionRegistry.ToArray(args[0], ctx);
        int rows = arr.GetLength(0), cols = arr.GetLength(1);
        int newR = !args[1].IsOmitted && FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double rD) ? (int)rD : rows;
        int newC = args.Count >= 3 && !args[2].IsOmitted && FunctionRegistry.ToScalar(args[2], ctx).TryGetNumber(out double cD) ? (int)cD : cols;
        var pad = args.Count >= 4 ? FunctionRegistry.ToScalar(args[3], ctx) : FormulaValue.FromError(FormulaErrorKind.NA);
        if (newR < rows || newC < cols) return FormulaValue.FromError(FormulaErrorKind.Value);

        var res = new FormulaValue[newR, newC];
        for (int r = 0; r < newR; r++)
        {
            for (int c = 0; c < newC; c++) res[r, c] = (r < rows && c < cols) ? arr[r, c] : pad;
        }

        return FormulaValue.FromArray(res);
    }

    private static FormulaValue EvalGroupBy(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 3) return FormulaValue.FromError(FormulaErrorKind.Value);
        var rowFields = FunctionRegistry.ToArray(args[0], ctx);
        var values = FunctionRegistry.ToArray(args[1], ctx);
        string funcName = args[2].Kind == FormulaValueKind.Lambda ? string.Empty : FunctionRegistry.ToScalar(args[2], ctx).AsString();
        var lambda = args[2].LambdaValue;

        int rows = Math.Min(rowFields.GetLength(0), values.GetLength(0));
        var groups = new Dictionary<string, List<FormulaValue>>(StringComparer.OrdinalIgnoreCase);
        var order = new List<string>();

        for (int r = 0; r < rows; r++)
        {
            string key = rowFields[r, 0].AsString();
            if (!groups.TryGetValue(key, out var list))
            {
                list = new List<FormulaValue>();
                groups[key] = list;
                order.Add(key);
            }

            list.Add(values[r, 0]);
        }

        var res = new FormulaValue[order.Count + 1, 2];
        for (int i = 0; i < order.Count; i++)
        {
            string key = order[i];
            res[i, 0] = FormulaValue.FromText(key);
            res[i, 1] = AggregateGroup(groups[key], lambda, funcName, ctx);
        }

        res[order.Count, 0] = FormulaValue.FromText("Total");
        res[order.Count, 1] = AggregateGroup(groups.Values.SelectMany(x => x).ToList(), lambda, funcName, ctx);
        return FormulaValue.FromArray(res);
    }

    private static FormulaValue EvalPivotBy(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 4) return FormulaValue.FromError(FormulaErrorKind.Value);
        var rowFields = FunctionRegistry.ToArray(args[0], ctx);
        var colFields = FunctionRegistry.ToArray(args[1], ctx);
        var values = FunctionRegistry.ToArray(args[2], ctx);
        var lambda = args[3].LambdaValue;
        string funcName = args[3].Kind == FormulaValueKind.Lambda ? string.Empty : FunctionRegistry.ToScalar(args[3], ctx).AsString();

        int rows = Math.Min(rowFields.GetLength(0), Math.Min(colFields.GetLength(0), values.GetLength(0)));
        var rowKeys = new List<string>();
        var colKeys = new List<string>();
        var map = new Dictionary<(string R, string C), List<FormulaValue>>();

        for (int r = 0; r < rows; r++)
        {
            string rk = rowFields[r, 0].AsString();
            string ck = colFields[r, 0].AsString();
            if (!rowKeys.Contains(rk)) rowKeys.Add(rk);
            if (!colKeys.Contains(ck)) colKeys.Add(ck);
            if (!map.TryGetValue((rk, ck), out var list))
            {
                list = new List<FormulaValue>();
                map[(rk, ck)] = list;
            }

            list.Add(values[r, 0]);
        }

        var res = new FormulaValue[rowKeys.Count + 1, colKeys.Count + 1];
        res[0, 0] = FormulaValue.Blank;
        for (int c = 0; c < colKeys.Count; c++) res[0, c + 1] = FormulaValue.FromText(colKeys[c]);
        for (int r = 0; r < rowKeys.Count; r++)
        {
            res[r + 1, 0] = FormulaValue.FromText(rowKeys[r]);
            for (int c = 0; c < colKeys.Count; c++)
            {
                res[r + 1, c + 1] = map.TryGetValue((rowKeys[r], colKeys[c]), out var vals)
                    ? AggregateGroup(vals, lambda, funcName, ctx)
                    : FormulaValue.Blank;
            }
        }

        return FormulaValue.FromArray(res);
    }

    private static FormulaValue AggregateGroup(List<FormulaValue> items, FormulaLambdaData? lambda, string funcName, FormulaContext ctx)
    {
        var arr = new FormulaValue[items.Count, 1];
        for (int i = 0; i < items.Count; i++) arr[i, 0] = items[i];
        var arrVal = FormulaValue.FromArray(arr);

        if (lambda != null)
        {
            return FunctionRegistry.ToScalar(FunctionRegistry.InvokeLambda(lambda, new List<FormulaValue> { arrVal }, ctx), ctx);
        }

        string fn = string.IsNullOrWhiteSpace(funcName) ? "SUM" : funcName.ToUpperInvariant();
        return FunctionRegistry.InvokeByName(fn, new List<FormulaValue> { arrVal }, ctx);
    }

    private static FormulaValue EvalPercentOf(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        FunctionRegistry.TryCollectNumbers(new List<FormulaValue> { args[0] }, ctx, out var sub, out _);
        FunctionRegistry.TryCollectNumbers(new List<FormulaValue> { args[1] }, ctx, out var tot, out _);
        double denom = tot.Sum();
        return Math.Abs(denom) < 1e-15 ? FormulaValue.FromError(FormulaErrorKind.Div0) : FormulaValue.FromNumber(sub.Sum() / denom);
    }

    private static FormulaValue EvalTextBeforeAfter(List<FormulaValue> args, FormulaContext ctx, bool isBefore)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        string text = FunctionRegistry.ToScalar(args[0], ctx).AsString();
        string delim = FunctionRegistry.ToScalar(args[1], ctx).AsString();
        int instance = args.Count >= 3 && !args[2].IsOmitted && FunctionRegistry.ToScalar(args[2], ctx).TryGetNumber(out double instD) ? (int)instD : 1;
        bool ignoreCase = args.Count >= 4 && !args[3].IsOmitted && FunctionRegistry.ToScalar(args[3], ctx).TryGetNumber(out double ic) && ic != 0;
        if (instance == 0) return FormulaValue.FromError(FormulaErrorKind.Value);

        var cmp = ignoreCase ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal;
        var positions = new List<int>();
        int pos = 0;
        while (pos <= text.Length - delim.Length && delim.Length > 0)
        {
            int idx = text.IndexOf(delim, pos, cmp);
            if (idx < 0) break;
            positions.Add(idx);
            pos = idx + delim.Length;
        }

        int targetPos = instance > 0
            ? (instance <= positions.Count ? positions[instance - 1] : -1)
            : (Math.Abs(instance) <= positions.Count ? positions[positions.Count + instance] : -1);

        if (targetPos < 0)
        {
            return args.Count >= 6 ? args[5] : FormulaValue.FromError(FormulaErrorKind.NA);
        }

        return isBefore
            ? FormulaValue.FromText(text.Substring(0, targetPos))
            : FormulaValue.FromText(text.Substring(targetPos + delim.Length));
    }

    private static FormulaValue EvalTextSplit(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        string text = FunctionRegistry.ToScalar(args[0], ctx).AsString();
        string? colDelim = args[1].IsOmitted ? null : FunctionRegistry.ToScalar(args[1], ctx).AsString();
        string? rowDelim = args.Count >= 3 && !args[2].IsOmitted ? FunctionRegistry.ToScalar(args[2], ctx).AsString() : null;
        bool ignoreEmpty = args.Count >= 4 && !args[3].IsOmitted && FunctionRegistry.ToScalar(args[3], ctx).TryGetBool(out bool ie) && ie;
        var pad = args.Count >= 6 ? FunctionRegistry.ToScalar(args[5], ctx) : FormulaValue.FromError(FormulaErrorKind.NA);

        var splitOpts = ignoreEmpty ? StringSplitOptions.RemoveEmptyEntries : StringSplitOptions.None;
        string[] rowParts = string.IsNullOrEmpty(rowDelim) ? new[] { text } : text.Split(new[] { rowDelim }, splitOpts);
        var gridRows = new List<string[]>();
        int maxCols = 1;

        foreach (string rp in rowParts)
        {
            string[] cols = string.IsNullOrEmpty(colDelim) ? new[] { rp } : rp.Split(new[] { colDelim }, splitOpts);
            if (cols.Length > maxCols) maxCols = cols.Length;
            gridRows.Add(cols);
        }

        var res = new FormulaValue[gridRows.Count, maxCols];
        for (int r = 0; r < gridRows.Count; r++)
        {
            for (int c = 0; c < maxCols; c++)
            {
                res[r, c] = c < gridRows[r].Length ? FormulaValue.FromText(gridRows[r][c]) : pad;
            }
        }

        return FormulaValue.FromArray(res);
    }

    private static FormulaValue EvalRegexExtract(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        string text = FunctionRegistry.ToScalar(args[0], ctx).AsString();
        string pattern = FunctionRegistry.ToScalar(args[1], ctx).AsString();
        int mode = args.Count >= 3 && !args[2].IsOmitted && FunctionRegistry.ToScalar(args[2], ctx).TryGetNumber(out double mD) ? (int)mD : 0;
        bool ic = args.Count >= 4 && !args[3].IsOmitted && FunctionRegistry.ToScalar(args[3], ctx).TryGetNumber(out double icD) && icD != 0;

        try
        {
            var opts = ic ? RegexOptions.IgnoreCase : RegexOptions.None;
            if (mode == 1)
            {
                var matches = Regex.Matches(text, pattern, opts);
                if (matches.Count == 0) return FormulaValue.FromError(FormulaErrorKind.NA);
                var arr = new FormulaValue[1, matches.Count];
                for (int i = 0; i < matches.Count; i++) arr[0, i] = FormulaValue.FromText(matches[i].Value);
                return FormulaValue.FromArray(arr);
            }

            var match = Regex.Match(text, pattern, opts);
            if (!match.Success) return FormulaValue.FromError(FormulaErrorKind.NA);
            if (mode == 2 && match.Groups.Count > 1)
            {
                var arr = new FormulaValue[1, match.Groups.Count - 1];
                for (int i = 1; i < match.Groups.Count; i++) arr[0, i - 1] = FormulaValue.FromText(match.Groups[i].Value);
                return FormulaValue.FromArray(arr);
            }

            return FormulaValue.FromText(match.Value);
        }
        catch
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }
    }

    private static FormulaValue EvalRegexReplace(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 3) return FormulaValue.FromError(FormulaErrorKind.Value);
        string text = FunctionRegistry.ToScalar(args[0], ctx).AsString();
        string pattern = FunctionRegistry.ToScalar(args[1], ctx).AsString();
        string replacement = FunctionRegistry.ToScalar(args[2], ctx).AsString();
        bool ic = args.Count >= 5 && !args[4].IsOmitted && FunctionRegistry.ToScalar(args[4], ctx).TryGetNumber(out double icD) && icD != 0;
        try
        {
            return FormulaValue.FromText(Regex.Replace(text, pattern, replacement, ic ? RegexOptions.IgnoreCase : RegexOptions.None));
        }
        catch
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }
    }

    private static FormulaValue EvalRegexTest(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        string text = FunctionRegistry.ToScalar(args[0], ctx).AsString();
        string pattern = FunctionRegistry.ToScalar(args[1], ctx).AsString();
        bool ic = args.Count >= 3 && !args[2].IsOmitted && FunctionRegistry.ToScalar(args[2], ctx).TryGetNumber(out double icD) && icD != 0;
        try
        {
            return FormulaValue.FromBool(Regex.IsMatch(text, pattern, ic ? RegexOptions.IgnoreCase : RegexOptions.None));
        }
        catch
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }
    }
}

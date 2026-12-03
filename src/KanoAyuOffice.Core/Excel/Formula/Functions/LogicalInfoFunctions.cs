namespace KanoAyuOffice.Core.Excel.Formula.Functions;

public static class LogicalInfoFunctions
{
    public static void RegisterAll()
    {
        FunctionRegistry.RegisterLazy("IF", EvalIf);
        FunctionRegistry.RegisterLazy("IFS", EvalIfs);
        FunctionRegistry.RegisterLazy("SWITCH", EvalSwitch);
        FunctionRegistry.RegisterLazy("IFERROR", EvalIfError);
        FunctionRegistry.RegisterLazy("IFNA", EvalIfNa);
        FunctionRegistry.RegisterLazy("AND", EvalAnd);
        FunctionRegistry.RegisterLazy("OR", EvalOr);
        FunctionRegistry.Register("XOR", EvalXor);
        FunctionRegistry.Register("NOT", EvalNot);
        FunctionRegistry.Register("TRUE", (_, _) => FormulaValue.True);
        FunctionRegistry.Register("FALSE", (_, _) => FormulaValue.False);

        FunctionRegistry.RegisterLazy("LET", EvalLet);
        FunctionRegistry.RegisterLazy("LAMBDA", EvalLambda);
        FunctionRegistry.Register("MAP", EvalMap);
        FunctionRegistry.Register("REDUCE", EvalReduce);
        FunctionRegistry.Register("SCAN", EvalScan);
        FunctionRegistry.Register("BYROW", EvalByRow);
        FunctionRegistry.Register("BYCOL", EvalByCol);
        FunctionRegistry.Register("MAKEARRAY", EvalMakeArray);
        FunctionRegistry.RegisterLazy("ISOMITTED", EvalIsOmitted);

        FunctionRegistry.Register("ISBLANK", EvalIsBlank);
        FunctionRegistry.Register("ISERR", EvalIsErr);
        FunctionRegistry.Register("ISERROR", EvalIsError);
        FunctionRegistry.Register("ISEVEN", EvalIsEven);
        FunctionRegistry.Register("ISODD", EvalIsOdd);
        FunctionRegistry.Register("ISFORMULA", EvalIsFormula);
        FunctionRegistry.Register("ISLOGICAL", EvalIsLogical);
        FunctionRegistry.Register("ISNA", EvalIsNa);
        FunctionRegistry.Register("ISNONTEXT", EvalIsNonText);
        FunctionRegistry.Register("ISNUMBER", EvalIsNumber);
        FunctionRegistry.Register("ISREF", EvalIsRef);
        FunctionRegistry.Register("ISTEXT", EvalIsText);
        FunctionRegistry.Register("N", EvalN);
        FunctionRegistry.Register("NA", (_, _) => FormulaValue.FromError(FormulaErrorKind.NA));
        FunctionRegistry.Register("TYPE", EvalType);
        FunctionRegistry.Register("ERROR.TYPE", EvalErrorType);
        FunctionRegistry.Register("SHEET", EvalSheet);
        FunctionRegistry.Register("SHEETS", EvalSheets);
        FunctionRegistry.Register("INFO", EvalInfo);
        FunctionRegistry.Register("CELL", EvalCell);
    }

    private static FormulaValue EvalIf(List<FormulaExpr> args, FormulaContext ctx)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        var cond = FunctionRegistry.ToScalar(CalculationEngine.EvaluateExpr(args[0], ctx), ctx);
        if (cond.Kind == FormulaValueKind.Error) return cond;
        if (!cond.TryGetBool(out bool b)) return FormulaValue.FromError(FormulaErrorKind.Value);

        if (b)
        {
            return CalculationEngine.EvaluateExpr(args[1], ctx);
        }

        return args.Count >= 3 ? CalculationEngine.EvaluateExpr(args[2], ctx) : FormulaValue.False;
    }

    private static FormulaValue EvalIfs(List<FormulaExpr> args, FormulaContext ctx)
    {
        for (int i = 0; i + 1 < args.Count; i += 2)
        {
            var cond = FunctionRegistry.ToScalar(CalculationEngine.EvaluateExpr(args[i], ctx), ctx);
            if (cond.Kind == FormulaValueKind.Error) return cond;
            if (!cond.TryGetBool(out bool b)) return FormulaValue.FromError(FormulaErrorKind.Value);
            if (b)
            {
                return CalculationEngine.EvaluateExpr(args[i + 1], ctx);
            }
        }

        return FormulaValue.FromError(FormulaErrorKind.NA);
    }

    private static FormulaValue EvalSwitch(List<FormulaExpr> args, FormulaContext ctx)
    {
        if (args.Count < 3) return FormulaValue.FromError(FormulaErrorKind.Value);
        var exprVal = FunctionRegistry.ToScalar(CalculationEngine.EvaluateExpr(args[0], ctx), ctx);
        if (exprVal.Kind == FormulaValueKind.Error) return exprVal;

        int i = 1;
        while (i + 1 < args.Count)
        {
            var caseVal = FunctionRegistry.ToScalar(CalculationEngine.EvaluateExpr(args[i], ctx), ctx);
            if (FormulaValue.Compare(exprVal, caseVal) == 0)
            {
                return CalculationEngine.EvaluateExpr(args[i + 1], ctx);
            }

            i += 2;
        }

        if (i < args.Count)
        {
            return CalculationEngine.EvaluateExpr(args[i], ctx);
        }

        return FormulaValue.FromError(FormulaErrorKind.NA);
    }

    private static FormulaValue EvalIfError(List<FormulaExpr> args, FormulaContext ctx)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        var val = CalculationEngine.EvaluateExpr(args[0], ctx);
        var scalar = val.Kind == FormulaValueKind.RangeRef ? FunctionRegistry.ToScalar(val, ctx) : val;
        if (scalar.Kind == FormulaValueKind.Error)
        {
            return CalculationEngine.EvaluateExpr(args[1], ctx);
        }

        return val;
    }

    private static FormulaValue EvalIfNa(List<FormulaExpr> args, FormulaContext ctx)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        var val = CalculationEngine.EvaluateExpr(args[0], ctx);
        var scalar = val.Kind == FormulaValueKind.RangeRef ? FunctionRegistry.ToScalar(val, ctx) : val;
        if (scalar.Kind == FormulaValueKind.Error && scalar.ErrorKind == FormulaErrorKind.NA)
        {
            return CalculationEngine.EvaluateExpr(args[1], ctx);
        }

        return val;
    }

    private static FormulaValue EvalAnd(List<FormulaExpr> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        bool anyLogical = false;
        var vals = args.Select(a => CalculationEngine.EvaluateExpr(a, ctx));
        foreach (var item in FunctionRegistry.FlattenValues(vals, ctx))
        {
            if (item.Kind == FormulaValueKind.Error) return item;
            if (item.Kind == FormulaValueKind.Blank) continue;
            if (item.TryGetBool(out bool b))
            {
                anyLogical = true;
                if (!b) return FormulaValue.False;
            }
        }

        return anyLogical ? FormulaValue.True : FormulaValue.FromError(FormulaErrorKind.Value);
    }

    private static FormulaValue EvalOr(List<FormulaExpr> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        bool anyLogical = false;
        var vals = args.Select(a => CalculationEngine.EvaluateExpr(a, ctx));
        foreach (var item in FunctionRegistry.FlattenValues(vals, ctx))
        {
            if (item.Kind == FormulaValueKind.Error) return item;
            if (item.Kind == FormulaValueKind.Blank) continue;
            if (item.TryGetBool(out bool b))
            {
                anyLogical = true;
                if (b) return FormulaValue.True;
            }
        }

        return anyLogical ? FormulaValue.False : FormulaValue.FromError(FormulaErrorKind.Value);
    }

    private static FormulaValue EvalXor(List<FormulaValue> args, FormulaContext ctx)
    {
        int trueCount = 0;
        bool anyLogical = false;
        foreach (var item in FunctionRegistry.FlattenValues(args, ctx))
        {
            if (item.Kind == FormulaValueKind.Error) return item;
            if (item.Kind == FormulaValueKind.Blank) continue;
            if (item.TryGetBool(out bool b))
            {
                anyLogical = true;
                if (b) trueCount++;
            }
        }

        return anyLogical ? FormulaValue.FromBool(trueCount % 2 == 1) : FormulaValue.FromError(FormulaErrorKind.Value);
    }

    private static FormulaValue EvalNot(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        var val = FunctionRegistry.ToScalar(args[0], ctx);
        if (val.Kind == FormulaValueKind.Error) return val;
        if (!val.TryGetBool(out bool b)) return FormulaValue.FromError(FormulaErrorKind.Value);
        return FormulaValue.FromBool(!b);
    }

    private static FormulaValue EvalLet(List<FormulaExpr> args, FormulaContext ctx)
    {
        if (args.Count < 3 || args.Count % 2 == 0)
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        var scope = new Dictionary<string, FormulaValue>(StringComparer.OrdinalIgnoreCase);
        ctx.LocalScopes.Push(scope);
        try
        {
            for (int i = 0; i < args.Count - 1; i += 2)
            {
                if (args[i] is not FormulaNameExpr nameExpr)
                {
                    return FormulaValue.FromError(FormulaErrorKind.Name);
                }

                var val = CalculationEngine.EvaluateExpr(args[i + 1], ctx);
                scope[nameExpr.Name] = val;
            }

            return CalculationEngine.EvaluateExpr(args[^1], ctx);
        }
        finally
        {
            ctx.LocalScopes.Pop();
        }
    }

    private static FormulaValue EvalLambda(List<FormulaExpr> args, FormulaContext ctx)
    {
        if (args.Count < 1) return FormulaValue.FromError(FormulaErrorKind.Value);

        var paramNames = new List<string>();
        for (int i = 0; i < args.Count - 1; i++)
        {
            if (args[i] is not FormulaNameExpr nameExpr)
            {
                return FormulaValue.FromError(FormulaErrorKind.Name);
            }

            paramNames.Add(nameExpr.Name);
        }

        var captured = new Dictionary<string, FormulaValue>(StringComparer.OrdinalIgnoreCase);
        foreach (var scope in ctx.LocalScopes.Reverse())
        {
            foreach (var kv in scope) captured[kv.Key] = kv.Value;
        }

        return FormulaValue.FromLambda(new FormulaLambdaData(paramNames, args[^1], captured));
    }

    private static FormulaValue EvalMap(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2 || args[^1].Kind != FormulaValueKind.Lambda || args[^1].LambdaValue == null)
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        var lambda = args[^1].LambdaValue!;
        var arrays = args.Take(args.Count - 1).Select(a => FunctionRegistry.ToArray(a, ctx)).ToList();
        int rows = arrays.Max(a => a.GetLength(0));
        int cols = arrays.Max(a => a.GetLength(1));
        var result = new FormulaValue[rows, cols];

        for (int r = 0; r < rows; r++)
        {
            for (int c = 0; c < cols; c++)
            {
                var callArgs = new List<FormulaValue>();
                foreach (var arr in arrays)
                {
                    int rr = arr.GetLength(0) == 1 ? 0 : r;
                    int cc = arr.GetLength(1) == 1 ? 0 : c;
                    callArgs.Add(rr < arr.GetLength(0) && cc < arr.GetLength(1)
                        ? arr[rr, cc]
                        : FormulaValue.FromError(FormulaErrorKind.NA));
                }

                result[r, c] = FunctionRegistry.ToScalar(FunctionRegistry.InvokeLambda(lambda, callArgs, ctx), ctx);
            }
        }

        return FormulaValue.FromArray(result);
    }

    private static FormulaValue EvalReduce(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 3 || args[^1].Kind != FormulaValueKind.Lambda || args[^1].LambdaValue == null)
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        var acc = FunctionRegistry.ToScalar(args[0], ctx);
        var arr = FunctionRegistry.ToArray(args[1], ctx);
        var lambda = args[2].LambdaValue!;

        for (int r = 0; r < arr.GetLength(0); r++)
        {
            for (int c = 0; c < arr.GetLength(1); c++)
            {
                acc = FunctionRegistry.InvokeLambda(lambda, new List<FormulaValue> { acc, arr[r, c] }, ctx);
            }
        }

        return acc;
    }

    private static FormulaValue EvalScan(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 3 || args[^1].Kind != FormulaValueKind.Lambda || args[^1].LambdaValue == null)
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        var acc = FunctionRegistry.ToScalar(args[0], ctx);
        var arr = FunctionRegistry.ToArray(args[1], ctx);
        var lambda = args[2].LambdaValue!;
        int rows = arr.GetLength(0);
        int cols = arr.GetLength(1);
        var result = new FormulaValue[rows, cols];

        for (int r = 0; r < rows; r++)
        {
            for (int c = 0; c < cols; c++)
            {
                acc = FunctionRegistry.InvokeLambda(lambda, new List<FormulaValue> { acc, arr[r, c] }, ctx);
                result[r, c] = FunctionRegistry.ToScalar(acc, ctx);
            }
        }

        return FormulaValue.FromArray(result);
    }

    private static FormulaValue EvalByRow(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2 || args[1].Kind != FormulaValueKind.Lambda || args[1].LambdaValue == null)
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        var arr = FunctionRegistry.ToArray(args[0], ctx);
        var lambda = args[1].LambdaValue!;
        int rows = arr.GetLength(0);
        int cols = arr.GetLength(1);
        var result = new FormulaValue[rows, 1];

        for (int r = 0; r < rows; r++)
        {
            var rowArr = new FormulaValue[1, cols];
            for (int c = 0; c < cols; c++) rowArr[0, c] = arr[r, c];
            result[r, 0] = FunctionRegistry.ToScalar(
                FunctionRegistry.InvokeLambda(lambda, new List<FormulaValue> { FormulaValue.FromArray(rowArr) }, ctx), ctx);
        }

        return FormulaValue.FromArray(result);
    }

    private static FormulaValue EvalByCol(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2 || args[1].Kind != FormulaValueKind.Lambda || args[1].LambdaValue == null)
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        var arr = FunctionRegistry.ToArray(args[0], ctx);
        var lambda = args[1].LambdaValue!;
        int rows = arr.GetLength(0);
        int cols = arr.GetLength(1);
        var result = new FormulaValue[1, cols];

        for (int c = 0; c < cols; c++)
        {
            var colArr = new FormulaValue[rows, 1];
            for (int r = 0; r < rows; r++) colArr[r, 0] = arr[r, c];
            result[0, c] = FunctionRegistry.ToScalar(
                FunctionRegistry.InvokeLambda(lambda, new List<FormulaValue> { FormulaValue.FromArray(colArr) }, ctx), ctx);
        }

        return FormulaValue.FromArray(result);
    }

    private static FormulaValue EvalMakeArray(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 3 || args[2].Kind != FormulaValueKind.Lambda || args[2].LambdaValue == null)
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        if (!FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double rD) ||
            !FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double cD))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        int rows = (int)rD;
        int cols = (int)cD;
        if (rows < 1 || cols < 1) return FormulaValue.FromError(FormulaErrorKind.Value);

        var lambda = args[2].LambdaValue!;
        var result = new FormulaValue[rows, cols];
        for (int r = 0; r < rows; r++)
        {
            for (int c = 0; c < cols; c++)
            {
                var callArgs = new List<FormulaValue> { FormulaValue.FromNumber(r + 1), FormulaValue.FromNumber(c + 1) };
                result[r, c] = FunctionRegistry.ToScalar(FunctionRegistry.InvokeLambda(lambda, callArgs, ctx), ctx);
            }
        }

        return FormulaValue.FromArray(result);
    }

    private static FormulaValue EvalIsOmitted(List<FormulaExpr> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.False;
        var val = CalculationEngine.EvaluateExpr(args[0], ctx);
        return FormulaValue.FromBool(val.IsOmitted);
    }

    private static FormulaValue EvalIsBlank(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.True;
        var v = FunctionRegistry.ToScalar(args[0], ctx);
        return FormulaValue.FromBool(v.Kind == FormulaValueKind.Blank);
    }

    private static FormulaValue EvalIsErr(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.False;
        var v = FunctionRegistry.ToScalar(args[0], ctx);
        return FormulaValue.FromBool(v.Kind == FormulaValueKind.Error && v.ErrorKind != FormulaErrorKind.NA);
    }

    private static FormulaValue EvalIsError(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.False;
        var v = FunctionRegistry.ToScalar(args[0], ctx);
        return FormulaValue.FromBool(v.Kind == FormulaValueKind.Error);
    }

    private static FormulaValue EvalIsNa(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.False;
        var v = FunctionRegistry.ToScalar(args[0], ctx);
        return FormulaValue.FromBool(v.Kind == FormulaValueKind.Error && v.ErrorKind == FormulaErrorKind.NA);
    }

    private static FormulaValue EvalIsEven(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        var v = FunctionRegistry.ToScalar(args[0], ctx);
        if (v.Kind == FormulaValueKind.Bool || !v.TryGetNumber(out double n)) return FormulaValue.FromError(FormulaErrorKind.Value);
        return FormulaValue.FromBool((long)Math.Truncate(n) % 2 == 0);
    }

    private static FormulaValue EvalIsOdd(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        var v = FunctionRegistry.ToScalar(args[0], ctx);
        if (v.Kind == FormulaValueKind.Bool || !v.TryGetNumber(out double n)) return FormulaValue.FromError(FormulaErrorKind.Value);
        return FormulaValue.FromBool(Math.Abs((long)Math.Truncate(n) % 2) == 1);
    }

    private static FormulaValue EvalIsFormula(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0 || args[0].Kind != FormulaValueKind.RangeRef) return FormulaValue.False;
        var r = args[0].RangeValue;
        var ws = ctx.ResolveSheet(r.SheetName);
        var cell = ws?.TryGetCell(r.StartRow, r.StartCol);
        return FormulaValue.FromBool(cell != null && !string.IsNullOrEmpty(cell.Formula));
    }

    private static FormulaValue EvalIsLogical(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.False;
        return FormulaValue.FromBool(FunctionRegistry.ToScalar(args[0], ctx).Kind == FormulaValueKind.Bool);
    }

    private static FormulaValue EvalIsNumber(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.False;
        return FormulaValue.FromBool(FunctionRegistry.ToScalar(args[0], ctx).Kind == FormulaValueKind.Number);
    }

    private static FormulaValue EvalIsText(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.False;
        return FormulaValue.FromBool(FunctionRegistry.ToScalar(args[0], ctx).Kind == FormulaValueKind.Text);
    }

    private static FormulaValue EvalIsNonText(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.True;
        return FormulaValue.FromBool(FunctionRegistry.ToScalar(args[0], ctx).Kind != FormulaValueKind.Text);
    }

    private static FormulaValue EvalIsRef(List<FormulaValue> args, FormulaContext ctx)
    {
        return FormulaValue.FromBool(args.Count > 0 && args[0].Kind == FormulaValueKind.RangeRef);
    }

    private static FormulaValue EvalN(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromNumber(0);
        var v = FunctionRegistry.ToScalar(args[0], ctx);
        if (v.Kind == FormulaValueKind.Error) return v;
        if (v.Kind == FormulaValueKind.Number) return v;
        if (v.Kind == FormulaValueKind.Bool) return FormulaValue.FromNumber(v.BoolValue ? 1 : 0);
        return FormulaValue.FromNumber(0);
    }

    private static FormulaValue EvalType(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromNumber(1);
        var v = args[0];
        if (v.Kind == FormulaValueKind.Array) return FormulaValue.FromNumber(64);
        v = FunctionRegistry.ToScalar(v, ctx);
        return FormulaValue.FromNumber(v.Kind switch
        {
            FormulaValueKind.Number or FormulaValueKind.Blank => 1,
            FormulaValueKind.Text => 2,
            FormulaValueKind.Bool => 4,
            FormulaValueKind.Error => 16,
            _ => 1
        });
    }

    private static FormulaValue EvalErrorType(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.NA);
        var v = FunctionRegistry.ToScalar(args[0], ctx);
        if (v.Kind != FormulaValueKind.Error) return FormulaValue.FromError(FormulaErrorKind.NA);
        return FormulaValue.FromNumber(v.ErrorKind switch
        {
            FormulaErrorKind.Null => 1,
            FormulaErrorKind.Div0 => 2,
            FormulaErrorKind.Value => 3,
            FormulaErrorKind.Ref => 4,
            FormulaErrorKind.Name => 5,
            FormulaErrorKind.Num => 6,
            FormulaErrorKind.NA => 7,
            FormulaErrorKind.Spill => 9,
            FormulaErrorKind.Calc => 14,
            _ => 3
        });
    }

    private static FormulaValue EvalSheet(List<FormulaValue> args, FormulaContext ctx)
    {
        if (ctx.Workbook == null) return FormulaValue.FromNumber(1);
        if (args.Count == 0 || args[0].IsOmitted)
        {
            int idx = ctx.Workbook.Worksheets.IndexOf(ctx.ActiveSheet);
            return FormulaValue.FromNumber(idx >= 0 ? idx + 1 : 1);
        }

        if (args[0].Kind == FormulaValueKind.RangeRef)
        {
            var ws = ctx.ResolveSheet(args[0].RangeValue.SheetName);
            int idx = ws != null ? ctx.Workbook.Worksheets.IndexOf(ws) : -1;
            return idx >= 0 ? FormulaValue.FromNumber(idx + 1) : FormulaValue.FromError(FormulaErrorKind.NA);
        }

        string name = FunctionRegistry.ToScalar(args[0], ctx).AsString();
        int i = ctx.Workbook.Worksheets.FindIndex(w => w.Name.Equals(name, StringComparison.OrdinalIgnoreCase));
        return i >= 0 ? FormulaValue.FromNumber(i + 1) : FormulaValue.FromError(FormulaErrorKind.NA);
    }

    private static FormulaValue EvalSheets(List<FormulaValue> args, FormulaContext ctx)
    {
        if (ctx.Workbook == null) return FormulaValue.FromNumber(1);
        if (args.Count == 0 || args[0].IsOmitted)
        {
            return FormulaValue.FromNumber(ctx.Workbook.Worksheets.Count);
        }

        if (args[0].Kind == FormulaValueKind.RangeRef)
        {
            var sheets = ctx.ResolveSheetRange(args[0].RangeValue.SheetName, args[0].RangeValue.EndSheetName);
            return FormulaValue.FromNumber(Math.Max(1, sheets.Count));
        }

        return FormulaValue.FromNumber(1);
    }

    private static FormulaValue EvalInfo(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        string typeText = FunctionRegistry.ToScalar(args[0], ctx).AsString().ToLowerInvariant();
        return typeText switch
        {
            "numfile" => FormulaValue.FromNumber(1),
            "osversion" => FormulaValue.FromText(Environment.OSVersion.ToString()),
            "recalc" => FormulaValue.FromText("Automatic"),
            "release" => FormulaValue.FromText("6.2"),
            "system" => FormulaValue.FromText("pcdos"),
            _ => FormulaValue.FromError(FormulaErrorKind.Value)
        };
    }

    private static FormulaValue EvalCell(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        string infoType = FunctionRegistry.ToScalar(args[0], ctx).AsString().ToLowerInvariant();
        int r = ctx.CurrentRow;
        int c = ctx.CurrentCol;
        var ws = ctx.ActiveSheet;
        if (args.Count >= 2 && args[1].Kind == FormulaValueKind.RangeRef)
        {
            r = args[1].RangeValue.StartRow;
            c = args[1].RangeValue.StartCol;
            ws = ctx.ResolveSheet(args[1].RangeValue.SheetName) ?? ws;
        }

        return infoType switch
        {
            "row" => FormulaValue.FromNumber(r),
            "col" => FormulaValue.FromNumber(c),
            "address" => FormulaValue.FromText(FormulaEvaluator.ToCellReference(r, c)),
            "contents" => CalculationEngine.GetCellValue(ws, r, c, ctx),
            "format" => FormulaValue.FromText(ws.TryGetCell(r, c)?.NumberFormat ?? "G"),
            "width" => FormulaValue.FromNumber(ws.ColumnWidths.TryGetValue(c, out double w) ? w : 10),
            _ => FormulaValue.FromText(string.Empty)
        };
    }
}

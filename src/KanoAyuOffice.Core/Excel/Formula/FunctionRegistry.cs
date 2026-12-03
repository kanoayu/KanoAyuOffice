namespace KanoAyuOffice.Core.Excel.Formula;

public delegate FormulaValue LazyFormulaFunc(List<FormulaExpr> args, FormulaContext ctx);
public delegate FormulaValue EagerFormulaFunc(List<FormulaValue> args, FormulaContext ctx);

public static class FunctionRegistry
{
    private static readonly Dictionary<string, LazyFormulaFunc> Handlers = new(StringComparer.OrdinalIgnoreCase);
    private static bool _initialized;

    public static void EnsureInitialized()
    {
        if (_initialized)
        {
            return;
        }

        _initialized = true;
        Functions.LookupDynamicArrayFunctions.RegisterAll();
        Functions.LogicalInfoFunctions.RegisterAll();
        Functions.MathTrigFunctions.RegisterAll();
        Functions.StatisticalFunctions.RegisterAll();
        Functions.TextFunctions.RegisterAll();
        Functions.DateTimeFunctions.RegisterAll();
        Functions.FinancialDatabaseEngFunctions.RegisterAll();
    }

    public static void RegisterLazy(string name, LazyFormulaFunc handler)
    {
        Handlers[name] = handler;
    }

    public static void Register(string name, EagerFormulaFunc handler)
    {
        Handlers[name] = (argExprs, ctx) =>
        {
            var evalArgs = new List<FormulaValue>(argExprs.Count);
            foreach (var expr in argExprs)
            {
                evalArgs.Add(CalculationEngine.EvaluateExpr(expr, ctx));
            }

            return handler(evalArgs, ctx);
        };
    }

    public static bool TryGetHandler(string name, out LazyFormulaFunc? handler)
    {
        EnsureInitialized();
        return Handlers.TryGetValue(name, out handler);
    }

    public static IReadOnlyCollection<string> GetRegisteredNames()
    {
        EnsureInitialized();
        return Handlers.Keys;
    }

    public static FormulaValue InvokeByName(string name, List<FormulaValue> evaluatedArgs, FormulaContext ctx)
    {
        EnsureInitialized();
        if (!Handlers.TryGetValue(name, out var handler))
        {
            return FormulaValue.FromError(FormulaErrorKind.Name);
        }

        var literalExprs = evaluatedArgs.Select(v => (FormulaExpr)new FormulaLiteralExpr { Value = v }).ToList();
        return handler(literalExprs, ctx);
    }

    public static FormulaValue ToScalar(FormulaValue val, FormulaContext ctx)
    {
        if (val.Kind == FormulaValueKind.RangeRef)
        {
            var r = val.RangeValue;
            if (r.IsSingleCell)
            {
                var ws = ctx.ResolveSheet(r.SheetName);
                return ws == null
                    ? FormulaValue.FromError(FormulaErrorKind.Ref)
                    : CalculationEngine.GetCellValue(ws, r.StartRow, r.StartCol, ctx);
            }

            var arr = CalculationEngine.ResolveRangeToArray(r, ctx);
            return arr.GetLength(0) > 0 && arr.GetLength(1) > 0 ? arr[0, 0] : FormulaValue.Blank;
        }

        if (val.Kind == FormulaValueKind.Array && val.ArrayValue != null)
        {
            return val.ArrayValue.GetLength(0) > 0 && val.ArrayValue.GetLength(1) > 0
                ? val.ArrayValue[0, 0]
                : FormulaValue.Blank;
        }

        return val;
    }

    public static FormulaValue[,] ToArray(FormulaValue val, FormulaContext ctx)
    {
        if (val.Kind == FormulaValueKind.Array && val.ArrayValue != null)
        {
            return val.ArrayValue;
        }

        if (val.Kind == FormulaValueKind.RangeRef)
        {
            return CalculationEngine.ResolveRangeToArray(val.RangeValue, ctx);
        }

        return new[,] { { val } };
    }

    public static IEnumerable<FormulaValue> FlattenValues(IEnumerable<FormulaValue> args, FormulaContext ctx)
    {
        foreach (var arg in args)
        {
            if (arg.IsOmitted)
            {
                continue;
            }

            if (arg.Kind == FormulaValueKind.RangeRef)
            {
                var sheets = ctx.ResolveSheetRange(arg.RangeValue.SheetName, arg.RangeValue.EndSheetName);
                foreach (var ws in sheets)
                {
                    int r1 = Math.Min(arg.RangeValue.StartRow, arg.RangeValue.EndRow);
                    int r2 = Math.Max(arg.RangeValue.StartRow, arg.RangeValue.EndRow);
                    int c1 = Math.Min(arg.RangeValue.StartCol, arg.RangeValue.EndCol);
                    int c2 = Math.Max(arg.RangeValue.StartCol, arg.RangeValue.EndCol);
                    for (int r = r1; r <= r2; r++)
                    {
                        for (int c = c1; c <= c2; c++)
                        {
                            yield return CalculationEngine.GetCellValue(ws, r, c, ctx);
                        }
                    }
                }

                continue;
            }

            if (arg.Kind == FormulaValueKind.Array && arg.ArrayValue != null)
            {
                int rows = arg.ArrayValue.GetLength(0);
                int cols = arg.ArrayValue.GetLength(1);
                for (int r = 0; r < rows; r++)
                {
                    for (int c = 0; c < cols; c++)
                    {
                        yield return arg.ArrayValue[r, c];
                    }
                }

                continue;
            }

            yield return arg;
        }
    }

    public static bool TryCollectNumbers(
        List<FormulaValue> args,
        FormulaContext ctx,
        out List<double> numbers,
        out FormulaValue? error,
        bool includeLiterals = true)
    {
        numbers = new List<double>();
        error = null;

        foreach (var arg in args)
        {
            if (arg.IsOmitted) continue;

            if (arg.Kind == FormulaValueKind.RangeRef || arg.Kind == FormulaValueKind.Array)
            {
                var arr = ToArray(arg, ctx);
                int rows = arr.GetLength(0);
                int cols = arr.GetLength(1);
                for (int r = 0; r < rows; r++)
                {
                    for (int c = 0; c < cols; c++)
                    {
                        var item = arr[r, c];
                        if (item.Kind == FormulaValueKind.Error)
                        {
                            error = item;
                            return false;
                        }

                        if (item.Kind == FormulaValueKind.Number)
                        {
                            numbers.Add(item.NumberValue);
                        }
                    }
                }

                continue;
            }

            if (arg.Kind == FormulaValueKind.Error)
            {
                error = arg;
                return false;
            }

            if (includeLiterals && arg.TryGetNumber(out double num))
            {
                numbers.Add(num);
            }
        }

        return true;
    }

    public static FormulaValue InvokeLambda(FormulaLambdaData lambda, List<FormulaValue> callArgs, FormulaContext ctx)
    {
        var scope = new Dictionary<string, FormulaValue>(lambda.CapturedScope, StringComparer.OrdinalIgnoreCase);
        for (int i = 0; i < lambda.Parameters.Count; i++)
        {
            FormulaValue val = i < callArgs.Count ? callArgs[i] : FormulaValue.Omitted;
            scope[lambda.Parameters[i]] = val;
        }

        ctx.LocalScopes.Push(scope);
        try
        {
            return CalculationEngine.EvaluateExpr(lambda.Body, ctx);
        }
        finally
        {
            ctx.LocalScopes.Pop();
        }
    }
}

namespace KanoAyuOffice.Core.Excel.Formula.Functions;

public static class MathTrigFunctions
{
    private static readonly Random Rng = new();

    public static void RegisterAll()
    {
        FunctionRegistry.Register("SUM", EvalSum);
        FunctionRegistry.Register("SUMIF", EvalSumIf);
        FunctionRegistry.Register("SUMIFS", EvalSumIfs);
        FunctionRegistry.Register("SUMPRODUCT", EvalSumProduct);
        FunctionRegistry.Register("SUMSQ", EvalSumSq);
        FunctionRegistry.Register("SUMX2MY2", (a, c) => EvalSumXY(a, c, 0));
        FunctionRegistry.Register("SUMX2PY2", (a, c) => EvalSumXY(a, c, 1));
        FunctionRegistry.Register("SUMXMY2", (a, c) => EvalSumXY(a, c, 2));
        FunctionRegistry.Register("PRODUCT", EvalProduct);
        FunctionRegistry.Register("SUBTOTAL", EvalSubtotal);
        FunctionRegistry.Register("AGGREGATE", EvalAggregate);

        FunctionRegistry.Register("ABS", (a, c) => UnaryNum(a, c, Math.Abs));
        FunctionRegistry.Register("SIGN", (a, c) => UnaryNum(a, c, x => Math.Sign(x)));
        FunctionRegistry.Register("INT", (a, c) => UnaryNum(a, c, Math.Floor));
        FunctionRegistry.Register("TRUNC", EvalTrunc);
        FunctionRegistry.Register("ROUND", EvalRound);
        FunctionRegistry.Register("ROUNDUP", EvalRoundUp);
        FunctionRegistry.Register("ROUNDDOWN", EvalRoundDown);
        FunctionRegistry.Register("MROUND", EvalMRound);
        FunctionRegistry.Register("CEILING", EvalCeiling);
        FunctionRegistry.Register("CEILING.MATH", EvalCeiling);
        FunctionRegistry.Register("FLOOR", EvalFloor);
        FunctionRegistry.Register("FLOOR.MATH", EvalFloor);
        FunctionRegistry.Register("EVEN", (a, c) => UnaryNum(a, c, x => x >= 0 ? Math.Ceiling(x / 2.0) * 2.0 : Math.Floor(x / 2.0) * 2.0));
        FunctionRegistry.Register("ODD", EvalOdd);

        FunctionRegistry.Register("SQRT", (a, c) => UnaryNum(a, c, x => x < 0 ? double.NaN : Math.Sqrt(x)));
        FunctionRegistry.Register("SQRTPI", (a, c) => UnaryNum(a, c, x => x < 0 ? double.NaN : Math.Sqrt(x * Math.PI)));
        FunctionRegistry.Register("POWER", EvalPower);
        FunctionRegistry.Register("MOD", EvalMod);
        FunctionRegistry.Register("QUOTIENT", EvalQuotient);
        FunctionRegistry.Register("EXP", (a, c) => UnaryNum(a, c, Math.Exp));
        FunctionRegistry.Register("LN", (a, c) => UnaryNum(a, c, x => x <= 0 ? double.NaN : Math.Log(x)));
        FunctionRegistry.Register("LOG10", (a, c) => UnaryNum(a, c, x => x <= 0 ? double.NaN : Math.Log10(x)));
        FunctionRegistry.Register("LOG", EvalLog);
        FunctionRegistry.Register("FACT", EvalFact);
        FunctionRegistry.Register("FACTDOUBLE", EvalFactDouble);
        FunctionRegistry.Register("COMBIN", EvalCombin);
        FunctionRegistry.Register("COMBINA", EvalCombina);
        FunctionRegistry.Register("PERMUT", EvalPermut);
        FunctionRegistry.Register("GCD", EvalGcd);
        FunctionRegistry.Register("LCM", EvalLcm);

        FunctionRegistry.Register("PI", (_, _) => FormulaValue.FromNumber(Math.PI));
        FunctionRegistry.Register("RADIANS", (a, c) => UnaryNum(a, c, x => x * Math.PI / 180.0));
        FunctionRegistry.Register("DEGREES", (a, c) => UnaryNum(a, c, x => x * 180.0 / Math.PI));
        FunctionRegistry.Register("SIN", (a, c) => UnaryNum(a, c, Math.Sin));
        FunctionRegistry.Register("COS", (a, c) => UnaryNum(a, c, Math.Cos));
        FunctionRegistry.Register("TAN", (a, c) => UnaryNum(a, c, Math.Tan));
        FunctionRegistry.Register("ASIN", (a, c) => UnaryNum(a, c, Math.Asin));
        FunctionRegistry.Register("ACOS", (a, c) => UnaryNum(a, c, Math.Acos));
        FunctionRegistry.Register("ATAN", (a, c) => UnaryNum(a, c, Math.Atan));
        FunctionRegistry.Register("ATAN2", EvalAtan2);
        FunctionRegistry.Register("SINH", (a, c) => UnaryNum(a, c, Math.Sinh));
        FunctionRegistry.Register("COSH", (a, c) => UnaryNum(a, c, Math.Cosh));
        FunctionRegistry.Register("TANH", (a, c) => UnaryNum(a, c, Math.Tanh));
        FunctionRegistry.Register("ASINH", (a, c) => UnaryNum(a, c, Math.Asinh));
        FunctionRegistry.Register("ACOSH", (a, c) => UnaryNum(a, c, Math.Acosh));
        FunctionRegistry.Register("ATANH", (a, c) => UnaryNum(a, c, Math.Atanh));

        FunctionRegistry.Register("RAND", (_, _) => FormulaValue.FromNumber(Rng.NextDouble()));
        FunctionRegistry.Register("RANDBETWEEN", EvalRandBetween);
        FunctionRegistry.Register("ROMAN", EvalRoman);
        FunctionRegistry.Register("ARABIC", EvalArabic);
        FunctionRegistry.Register("BASE", EvalBase);
        FunctionRegistry.Register("DECIMAL", EvalDecimal);
        FunctionRegistry.Register("SERIESSUM", EvalSeriesSum);
        FunctionRegistry.Register("MMULT", EvalMMult);
        FunctionRegistry.Register("MDETERM", EvalMDeterm);
        FunctionRegistry.Register("MINVERSE", EvalMInverse);
        FunctionRegistry.Register("MUNIT", EvalMUnit);
    }

    private static FormulaValue UnaryNum(List<FormulaValue> args, FormulaContext ctx, Func<double, double> fn)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        var s = FunctionRegistry.ToScalar(args[0], ctx);
        if (s.Kind == FormulaValueKind.Error) return s;
        if (!s.TryGetNumber(out double d)) return FormulaValue.FromError(FormulaErrorKind.Value);
        double res = fn(d);
        return FormulaValue.FromNumber(res);
    }

    private static FormulaValue EvalSum(List<FormulaValue> args, FormulaContext ctx)
    {
        if (!FunctionRegistry.TryCollectNumbers(args, ctx, out var nums, out var err))
        {
            return err ?? FormulaValue.FromError(FormulaErrorKind.Value);
        }

        return FormulaValue.FromNumber(nums.Sum());
    }

    private static FormulaValue EvalSumSq(List<FormulaValue> args, FormulaContext ctx)
    {
        if (!FunctionRegistry.TryCollectNumbers(args, ctx, out var nums, out var err))
        {
            return err ?? FormulaValue.FromError(FormulaErrorKind.Value);
        }

        return FormulaValue.FromNumber(nums.Sum(x => x * x));
    }

    private static FormulaValue EvalProduct(List<FormulaValue> args, FormulaContext ctx)
    {
        if (!FunctionRegistry.TryCollectNumbers(args, ctx, out var nums, out var err))
        {
            return err ?? FormulaValue.FromError(FormulaErrorKind.Value);
        }

        if (nums.Count == 0) return FormulaValue.FromNumber(0);
        double prod = 1.0;
        foreach (double n in nums) prod *= n;
        return FormulaValue.FromNumber(prod);
    }

    private static FormulaValue EvalSumIf(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        var condArr = FunctionRegistry.ToArray(args[0], ctx);
        var criteria = FunctionRegistry.ToScalar(args[1], ctx);
        var sumArr = args.Count >= 3 ? FunctionRegistry.ToArray(args[2], ctx) : condArr;

        int rows = condArr.GetLength(0);
        int cols = condArr.GetLength(1);
        double total = 0;

        for (int r = 0; r < rows; r++)
        {
            for (int c = 0; c < cols; c++)
            {
                if (!FormulaValue.CheckCriteria(condArr[r, c], criteria)) continue;
                if (r < sumArr.GetLength(0) && c < sumArr.GetLength(1) && sumArr[r, c].Kind == FormulaValueKind.Number)
                {
                    total += sumArr[r, c].NumberValue;
                }
            }
        }

        return FormulaValue.FromNumber(total);
    }

    private static FormulaValue EvalSumIfs(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 3 || args.Count % 2 == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        var sumArr = FunctionRegistry.ToArray(args[0], ctx);
        int rows = sumArr.GetLength(0);
        int cols = sumArr.GetLength(1);

        var pairs = new List<(FormulaValue[,] Range, FormulaValue Criteria)>();
        for (int i = 1; i + 1 < args.Count; i += 2)
        {
            pairs.Add((FunctionRegistry.ToArray(args[i], ctx), FunctionRegistry.ToScalar(args[i + 1], ctx)));
        }

        double total = 0;
        for (int r = 0; r < rows; r++)
        {
            for (int c = 0; c < cols; c++)
            {
                bool match = true;
                foreach (var (range, crit) in pairs)
                {
                    if (r >= range.GetLength(0) || c >= range.GetLength(1) || !FormulaValue.CheckCriteria(range[r, c], crit))
                    {
                        match = false;
                        break;
                    }
                }

                if (match && sumArr[r, c].Kind == FormulaValueKind.Number)
                {
                    total += sumArr[r, c].NumberValue;
                }
            }
        }

        return FormulaValue.FromNumber(total);
    }

    private static FormulaValue EvalSumProduct(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        var arrays = args.Select(a => FunctionRegistry.ToArray(a, ctx)).ToList();
        int rows = arrays[0].GetLength(0);
        int cols = arrays[0].GetLength(1);

        foreach (var arr in arrays)
        {
            if (arr.GetLength(0) != rows || arr.GetLength(1) != cols)
            {
                return FormulaValue.FromError(FormulaErrorKind.Value);
            }
        }

        double sum = 0;
        for (int r = 0; r < rows; r++)
        {
            for (int c = 0; c < cols; c++)
            {
                double prod = 1.0;
                foreach (var arr in arrays)
                {
                    var item = arr[r, c];
                    if (item.Kind == FormulaValueKind.Error) return item;
                    prod *= item.Kind == FormulaValueKind.Number ? item.NumberValue : (item.Kind == FormulaValueKind.Bool ? (item.BoolValue ? 1.0 : 0.0) : 0.0);
                }

                sum += prod;
            }
        }

        return FormulaValue.FromNumber(sum);
    }

    private static FormulaValue EvalSumXY(List<FormulaValue> args, FormulaContext ctx, int mode)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        var xList = FunctionRegistry.FlattenValues(new[] { args[0] }, ctx).ToList();
        var yList = FunctionRegistry.FlattenValues(new[] { args[1] }, ctx).ToList();
        int n = Math.Min(xList.Count, yList.Count);
        double sum = 0;

        for (int i = 0; i < n; i++)
        {
            if (xList[i].Kind != FormulaValueKind.Number || yList[i].Kind != FormulaValueKind.Number) continue;
            double x = xList[i].NumberValue;
            double y = yList[i].NumberValue;
            sum += mode switch
            {
                0 => x * x - y * y,
                1 => x * x + y * y,
                _ => (x - y) * (x - y)
            };
        }

        return FormulaValue.FromNumber(sum);
    }

    private static FormulaValue EvalSubtotal(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double codeD))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        int code = (int)codeD % 100;
        var dataArgs = args.Skip(1).ToList();
        string funcName = code switch
        {
            1 => "AVERAGE",
            2 => "COUNT",
            3 => "COUNTA",
            4 => "MAX",
            5 => "MIN",
            6 => "PRODUCT",
            7 => "STDEV.S",
            8 => "STDEV.P",
            9 => "SUM",
            10 => "VAR.S",
            11 => "VAR.P",
            _ => string.Empty
        };

        return string.IsNullOrEmpty(funcName)
            ? FormulaValue.FromError(FormulaErrorKind.Value)
            : FunctionRegistry.InvokeByName(funcName, dataArgs, ctx);
    }

    private static FormulaValue EvalAggregate(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 3) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double funcNumD))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        int funcNum = (int)funcNumD;
        var subArgs = new List<FormulaValue> { FormulaValue.FromNumber(funcNum) };
        subArgs.AddRange(args.Skip(2));
        if (funcNum <= 11)
        {
            return EvalSubtotal(subArgs, ctx);
        }

        string funcName = funcNum switch
        {
            12 => "MEDIAN",
            13 => "MODE.SNGL",
            14 => "LARGE",
            15 => "SMALL",
            16 => "PERCENTILE.INC",
            17 => "QUARTILE.INC",
            18 => "PERCENTILE.EXC",
            19 => "QUARTILE.EXC",
            _ => string.Empty
        };

        return string.IsNullOrEmpty(funcName)
            ? FormulaValue.FromError(FormulaErrorKind.Value)
            : FunctionRegistry.InvokeByName(funcName, args.Skip(2).ToList(), ctx);
    }

    private static FormulaValue EvalTrunc(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double x)) return FormulaValue.FromError(FormulaErrorKind.Value);
        int digits = args.Count >= 2 && FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double d) ? (int)d : 0;
        double scale = Math.Pow(10, digits);
        return FormulaValue.FromNumber(Math.Truncate(x * scale) / scale);
    }

    private static FormulaValue EvalRound(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double x)) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double d)) return FormulaValue.FromError(FormulaErrorKind.Value);
        int digits = (int)d;
        if (digits >= 0)
        {
            return FormulaValue.FromNumber(Math.Round(x, Math.Min(15, digits), MidpointRounding.AwayFromZero));
        }

        double scale = Math.Pow(10, -digits);
        return FormulaValue.FromNumber(Math.Round(x / scale, 0, MidpointRounding.AwayFromZero) * scale);
    }

    private static FormulaValue EvalRoundUp(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double x)) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double d)) return FormulaValue.FromError(FormulaErrorKind.Value);
        double scale = Math.Pow(10, (int)d);
        double res = x >= 0 ? Math.Ceiling(x * scale) / scale : Math.Floor(x * scale) / scale;
        return FormulaValue.FromNumber(res);
    }

    private static FormulaValue EvalRoundDown(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double x)) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double d)) return FormulaValue.FromError(FormulaErrorKind.Value);
        double scale = Math.Pow(10, (int)d);
        return FormulaValue.FromNumber(Math.Truncate(x * scale) / scale);
    }

    private static FormulaValue EvalMRound(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double x) ||
            !FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double mult))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        if (Math.Abs(mult) < 1e-15) return FormulaValue.FromNumber(0);
        if ((x > 0 && mult < 0) || (x < 0 && mult > 0)) return FormulaValue.FromError(FormulaErrorKind.Num);
        return FormulaValue.FromNumber(Math.Round(x / mult, 0, MidpointRounding.AwayFromZero) * mult);
    }

    private static FormulaValue EvalCeiling(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double x)) return FormulaValue.FromError(FormulaErrorKind.Value);
        double sig = args.Count >= 2 && FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double s) ? s : 1.0;
        if (Math.Abs(sig) < 1e-15) return FormulaValue.FromNumber(0);
        return FormulaValue.FromNumber(Math.Ceiling(x / sig) * sig);
    }

    private static FormulaValue EvalFloor(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double x)) return FormulaValue.FromError(FormulaErrorKind.Value);
        double sig = args.Count >= 2 && FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double s) ? s : 1.0;
        if (Math.Abs(sig) < 1e-15) return FormulaValue.FromError(FormulaErrorKind.Div0);
        return FormulaValue.FromNumber(Math.Floor(x / sig) * sig);
    }

    private static FormulaValue EvalOdd(List<FormulaValue> args, FormulaContext ctx)
    {
        return UnaryNum(args, ctx, x =>
        {
            if (x == 0) return 1;
            double absVal = Math.Ceiling(Math.Abs(x));
            if ((long)absVal % 2 == 0) absVal += 1;
            return x > 0 ? absVal : -absVal;
        });
    }

    private static FormulaValue EvalPower(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double b) ||
            !FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double p))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        return FormulaValue.FromNumber(Math.Pow(b, p));
    }

    private static FormulaValue EvalMod(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double n) ||
            !FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double d))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        if (Math.Abs(d) < 1e-15) return FormulaValue.FromError(FormulaErrorKind.Div0);
        double res = n - d * Math.Floor(n / d);
        return FormulaValue.FromNumber(res);
    }

    private static FormulaValue EvalQuotient(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double n) ||
            !FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double d))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        if (Math.Abs(d) < 1e-15) return FormulaValue.FromError(FormulaErrorKind.Div0);
        return FormulaValue.FromNumber(Math.Truncate(n / d));
    }

    private static FormulaValue EvalLog(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double x) || x <= 0)
        {
            return FormulaValue.FromError(FormulaErrorKind.Num);
        }

        double b = args.Count >= 2 && FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double bv) ? bv : 10.0;
        if (b <= 0 || Math.Abs(b - 1.0) < 1e-15) return FormulaValue.FromError(FormulaErrorKind.Num);
        return FormulaValue.FromNumber(Math.Log(x, b));
    }

    private static FormulaValue EvalFact(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double n) || n < 0 || n > 170)
        {
            return FormulaValue.FromError(FormulaErrorKind.Num);
        }

        double res = 1.0;
        for (int i = 2; i <= (int)n; i++) res *= i;
        return FormulaValue.FromNumber(res);
    }

    private static FormulaValue EvalFactDouble(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double n) || n < -1)
        {
            return FormulaValue.FromError(FormulaErrorKind.Num);
        }

        int k = (int)n;
        double res = 1.0;
        for (int i = k; i >= 2; i -= 2) res *= i;
        return FormulaValue.FromNumber(res);
    }

    private static FormulaValue EvalCombin(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double nd) ||
            !FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double kd))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        int n = (int)nd;
        int k = (int)kd;
        if (n < 0 || k < 0 || k > n) return FormulaValue.FromError(FormulaErrorKind.Num);
        return FormulaValue.FromNumber(Binomial(n, k));
    }

    private static FormulaValue EvalCombina(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double nd) ||
            !FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double kd))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        int n = (int)nd;
        int k = (int)kd;
        if (n < 0 || k < 0) return FormulaValue.FromError(FormulaErrorKind.Num);
        if (n == 0 && k == 0) return FormulaValue.FromNumber(1);
        return FormulaValue.FromNumber(Binomial(n + k - 1, k));
    }

    private static FormulaValue EvalPermut(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double nd) ||
            !FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double kd))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        int n = (int)nd;
        int k = (int)kd;
        if (n < 0 || k < 0 || k > n) return FormulaValue.FromError(FormulaErrorKind.Num);
        double res = 1.0;
        for (int i = 0; i < k; i++) res *= (n - i);
        return FormulaValue.FromNumber(res);
    }

    public static double Binomial(int n, int k)
    {
        if (k < 0 || k > n) return 0;
        if (k > n - k) k = n - k;
        double res = 1.0;
        for (int i = 1; i <= k; i++)
        {
            res = res * (n - k + i) / i;
        }

        return Math.Round(res);
    }

    private static FormulaValue EvalGcd(List<FormulaValue> args, FormulaContext ctx)
    {
        if (!FunctionRegistry.TryCollectNumbers(args, ctx, out var nums, out var err) || nums.Count == 0)
        {
            return err ?? FormulaValue.FromError(FormulaErrorKind.Value);
        }

        long res = (long)Math.Truncate(nums[0]);
        if (res < 0) return FormulaValue.FromError(FormulaErrorKind.Num);
        for (int i = 1; i < nums.Count; i++)
        {
            long val = (long)Math.Truncate(nums[i]);
            if (val < 0) return FormulaValue.FromError(FormulaErrorKind.Num);
            res = GcdLong(res, val);
        }

        return FormulaValue.FromNumber(res);
    }

    private static FormulaValue EvalLcm(List<FormulaValue> args, FormulaContext ctx)
    {
        if (!FunctionRegistry.TryCollectNumbers(args, ctx, out var nums, out var err) || nums.Count == 0)
        {
            return err ?? FormulaValue.FromError(FormulaErrorKind.Value);
        }

        long res = (long)Math.Truncate(nums[0]);
        if (res < 0) return FormulaValue.FromError(FormulaErrorKind.Num);
        for (int i = 1; i < nums.Count; i++)
        {
            long val = (long)Math.Truncate(nums[i]);
            if (val < 0) return FormulaValue.FromError(FormulaErrorKind.Num);
            if (res == 0 || val == 0) return FormulaValue.FromNumber(0);
            res = (res / GcdLong(res, val)) * val;
        }

        return FormulaValue.FromNumber(res);
    }

    private static long GcdLong(long a, long b)
    {
        while (b != 0)
        {
            long t = a % b;
            a = b;
            b = t;
        }

        return Math.Abs(a);
    }

    private static FormulaValue EvalAtan2(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double x) ||
            !FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double y))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        if (x == 0 && y == 0) return FormulaValue.FromError(FormulaErrorKind.Div0);
        return FormulaValue.FromNumber(Math.Atan2(y, x)); // Excel ATAN2(x_num, y_num)
    }

    private static FormulaValue EvalRandBetween(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double lo) ||
            !FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double hi))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        int iLo = (int)Math.Ceiling(lo);
        int iHi = (int)Math.Floor(hi);
        if (iLo > iHi) return FormulaValue.FromError(FormulaErrorKind.Num);
        return FormulaValue.FromNumber(Rng.Next(iLo, iHi + 1));
    }

    private static FormulaValue EvalRoman(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0 || !FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double nd))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        int n = (int)nd;
        if (n < 0 || n >= 4000) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (n == 0) return FormulaValue.FromText(string.Empty);

        var map = new (int Val, string Sym)[]
        {
            (1000, "M"), (900, "CM"), (500, "D"), (400, "CD"),
            (100, "C"), (90, "XC"), (50, "L"), (40, "XL"),
            (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I")
        };
        var sb = new System.Text.StringBuilder();
        foreach (var (val, sym) in map)
        {
            while (n >= val)
            {
                sb.Append(sym);
                n -= val;
            }
        }

        return FormulaValue.FromText(sb.ToString());
    }

    private static FormulaValue EvalArabic(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        string text = FunctionRegistry.ToScalar(args[0], ctx).AsString().Trim().ToUpperInvariant();
        if (string.IsNullOrEmpty(text)) return FormulaValue.FromNumber(0);

        int sign = 1;
        if (text.StartsWith('-')) { sign = -1; text = text.Substring(1); }

        var vals = new Dictionary<char, int>
        {
            ['I'] = 1, ['V'] = 5, ['X'] = 10, ['L'] = 50, ['C'] = 100, ['D'] = 500, ['M'] = 1000
        };
        int total = 0;
        for (int i = 0; i < text.Length; i++)
        {
            if (!vals.TryGetValue(text[i], out int cur)) return FormulaValue.FromError(FormulaErrorKind.Value);
            int next = i + 1 < text.Length && vals.TryGetValue(text[i + 1], out int nVal) ? nVal : 0;
            total += cur < next ? -cur : cur;
        }

        return FormulaValue.FromNumber(sign * total);
    }

    private static FormulaValue EvalBase(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double numD) ||
            !FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double radixD))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        long num = (long)numD;
        int radix = (int)radixD;
        int minLen = args.Count >= 3 && FunctionRegistry.ToScalar(args[2], ctx).TryGetNumber(out double ml) ? (int)ml : 0;
        if (num < 0 || radix < 2 || radix > 36) return FormulaValue.FromError(FormulaErrorKind.Num);

        const string digits = "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ";
        string res = num == 0 ? "0" : string.Empty;
        while (num > 0)
        {
            res = digits[(int)(num % radix)] + res;
            num /= radix;
        }

        return FormulaValue.FromText(res.PadLeft(minLen, '0'));
    }

    private static FormulaValue EvalDecimal(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        string text = FunctionRegistry.ToScalar(args[0], ctx).AsString().Trim().ToUpperInvariant();
        if (!FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double radixD)) return FormulaValue.FromError(FormulaErrorKind.Value);
        int radix = (int)radixD;
        if (radix < 2 || radix > 36) return FormulaValue.FromError(FormulaErrorKind.Num);

        const string digits = "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ";
        double result = 0;
        foreach (char ch in text)
        {
            int idx = digits.IndexOf(ch);
            if (idx < 0 || idx >= radix) return FormulaValue.FromError(FormulaErrorKind.Num);
            result = result * radix + idx;
        }

        return FormulaValue.FromNumber(result);
    }

    private static FormulaValue EvalSeriesSum(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 4) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double x) ||
            !FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double n) ||
            !FunctionRegistry.ToScalar(args[2], ctx).TryGetNumber(out double m))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        var coeffs = FunctionRegistry.FlattenValues(new[] { args[3] }, ctx).ToList();
        double sum = 0;
        for (int i = 0; i < coeffs.Count; i++)
        {
            if (coeffs[i].TryGetNumber(out double a))
            {
                sum += a * Math.Pow(x, n + i * m);
            }
        }

        return FormulaValue.FromNumber(sum);
    }

    private static FormulaValue EvalMMult(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        var a = FunctionRegistry.ToArray(args[0], ctx);
        var b = FunctionRegistry.ToArray(args[1], ctx);
        int r1 = a.GetLength(0), c1 = a.GetLength(1);
        int r2 = b.GetLength(0), c2 = b.GetLength(1);
        if (c1 != r2) return FormulaValue.FromError(FormulaErrorKind.Value);

        var res = new FormulaValue[r1, c2];
        for (int i = 0; i < r1; i++)
        {
            for (int j = 0; j < c2; j++)
            {
                double sum = 0;
                for (int k = 0; k < c1; k++)
                {
                    if (!a[i, k].TryGetNumber(out double av) || !b[k, j].TryGetNumber(out double bv))
                    {
                        return FormulaValue.FromError(FormulaErrorKind.Value);
                    }

                    sum += av * bv;
                }

                res[i, j] = FormulaValue.FromNumber(sum);
            }
        }

        return FormulaValue.FromArray(res);
    }

    private static FormulaValue EvalMDeterm(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        var a = FunctionRegistry.ToArray(args[0], ctx);
        int n = a.GetLength(0);
        if (n != a.GetLength(1)) return FormulaValue.FromError(FormulaErrorKind.Value);

        var mat = new double[n, n];
        for (int i = 0; i < n; i++)
        {
            for (int j = 0; j < n; j++)
            {
                if (!a[i, j].TryGetNumber(out mat[i, j])) return FormulaValue.FromError(FormulaErrorKind.Value);
            }
        }

        double det = 1.0;
        for (int i = 0; i < n; i++)
        {
            int pivot = i;
            for (int r = i + 1; r < n; r++)
            {
                if (Math.Abs(mat[r, i]) > Math.Abs(mat[pivot, i])) pivot = r;
            }

            if (Math.Abs(mat[pivot, i]) < 1e-12) return FormulaValue.FromNumber(0);
            if (pivot != i)
            {
                det = -det;
                for (int c = 0; c < n; c++) (mat[i, c], mat[pivot, c]) = (mat[pivot, c], mat[i, c]);
            }

            det *= mat[i, i];
            for (int r = i + 1; r < n; r++)
            {
                double factor = mat[r, i] / mat[i, i];
                for (int c = i; c < n; c++) mat[r, c] -= factor * mat[i, c];
            }
        }

        return FormulaValue.FromNumber(det);
    }

    private static FormulaValue EvalMInverse(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        var a = FunctionRegistry.ToArray(args[0], ctx);
        int n = a.GetLength(0);
        if (n != a.GetLength(1)) return FormulaValue.FromError(FormulaErrorKind.Value);

        var aug = new double[n, 2 * n];
        for (int i = 0; i < n; i++)
        {
            for (int j = 0; j < n; j++)
            {
                if (!a[i, j].TryGetNumber(out aug[i, j])) return FormulaValue.FromError(FormulaErrorKind.Value);
                aug[i, n + j] = i == j ? 1.0 : 0.0;
            }
        }

        for (int i = 0; i < n; i++)
        {
            int pivot = i;
            for (int r = i + 1; r < n; r++)
            {
                if (Math.Abs(aug[r, i]) > Math.Abs(aug[pivot, i])) pivot = r;
            }

            if (Math.Abs(aug[pivot, i]) < 1e-12) return FormulaValue.FromError(FormulaErrorKind.Num);
            if (pivot != i)
            {
                for (int c = 0; c < 2 * n; c++) (aug[i, c], aug[pivot, c]) = (aug[pivot, c], aug[i, c]);
            }

            double div = aug[i, i];
            for (int c = 0; c < 2 * n; c++) aug[i, c] /= div;
            for (int r = 0; r < n; r++)
            {
                if (r == i) continue;
                double factor = aug[r, i];
                for (int c = 0; c < 2 * n; c++) aug[r, c] -= factor * aug[i, c];
            }
        }

        var res = new FormulaValue[n, n];
        for (int i = 0; i < n; i++)
        {
            for (int j = 0; j < n; j++) res[i, j] = FormulaValue.FromNumber(aug[i, n + j]);
        }

        return FormulaValue.FromArray(res);
    }

    private static FormulaValue EvalMUnit(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0 || !FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double dimD))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        int n = (int)dimD;
        if (n < 1) return FormulaValue.FromError(FormulaErrorKind.Value);
        var res = new FormulaValue[n, n];
        for (int i = 0; i < n; i++)
        {
            for (int j = 0; j < n; j++) res[i, j] = FormulaValue.FromNumber(i == j ? 1.0 : 0.0);
        }

        return FormulaValue.FromArray(res);
    }
}

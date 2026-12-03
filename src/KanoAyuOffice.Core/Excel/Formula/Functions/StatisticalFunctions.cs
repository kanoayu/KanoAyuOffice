namespace KanoAyuOffice.Core.Excel.Formula.Functions;

public static class StatisticalFunctions
{
    public static void RegisterAll()
    {
        FunctionRegistry.Register("AVERAGE", EvalAverage);
        FunctionRegistry.Register("AVERAGEA", EvalAverageA);
        FunctionRegistry.Register("AVERAGEIF", EvalAverageIf);
        FunctionRegistry.Register("AVERAGEIFS", EvalAverageIfs);
        FunctionRegistry.Register("COUNT", EvalCount);
        FunctionRegistry.Register("COUNTA", EvalCountA);
        FunctionRegistry.Register("COUNTBLANK", EvalCountBlank);
        FunctionRegistry.Register("COUNTIF", EvalCountIf);
        FunctionRegistry.Register("COUNTIFS", EvalCountIfs);
        FunctionRegistry.Register("MAX", EvalMax);
        FunctionRegistry.Register("MAXA", EvalMaxA);
        FunctionRegistry.Register("MAXIFS", (a, c) => EvalMinMaxIfs(a, c, true));
        FunctionRegistry.Register("MIN", EvalMin);
        FunctionRegistry.Register("MINA", EvalMinA);
        FunctionRegistry.Register("MINIFS", (a, c) => EvalMinMaxIfs(a, c, false));
        FunctionRegistry.Register("MEDIAN", EvalMedian);
        FunctionRegistry.Register("MODE", EvalMode);
        FunctionRegistry.Register("MODE.SNGL", EvalMode);
        FunctionRegistry.Register("LARGE", (a, c) => EvalNthExtreme(a, c, true));
        FunctionRegistry.Register("SMALL", (a, c) => EvalNthExtreme(a, c, false));
        FunctionRegistry.Register("RANK", (a, c) => EvalRank(a, c, false));
        FunctionRegistry.Register("RANK.EQ", (a, c) => EvalRank(a, c, false));
        FunctionRegistry.Register("RANK.AVG", (a, c) => EvalRank(a, c, true));
        FunctionRegistry.Register("PERCENTILE", (a, c) => EvalPercentile(a, c, true));
        FunctionRegistry.Register("PERCENTILE.INC", (a, c) => EvalPercentile(a, c, true));
        FunctionRegistry.Register("PERCENTILE.EXC", (a, c) => EvalPercentile(a, c, false));
        FunctionRegistry.Register("QUARTILE", (a, c) => EvalQuartile(a, c, true));
        FunctionRegistry.Register("QUARTILE.INC", (a, c) => EvalQuartile(a, c, true));
        FunctionRegistry.Register("QUARTILE.EXC", (a, c) => EvalQuartile(a, c, false));
        FunctionRegistry.Register("PERCENTRANK.INC", EvalPercentRank);

        FunctionRegistry.Register("STDEV", (a, c) => EvalStdev(a, c, true));
        FunctionRegistry.Register("STDEV.S", (a, c) => EvalStdev(a, c, true));
        FunctionRegistry.Register("STDEV.P", (a, c) => EvalStdev(a, c, false));
        FunctionRegistry.Register("STDEVP", (a, c) => EvalStdev(a, c, false));
        FunctionRegistry.Register("VAR", (a, c) => EvalVar(a, c, true));
        FunctionRegistry.Register("VAR.S", (a, c) => EvalVar(a, c, true));
        FunctionRegistry.Register("VAR.P", (a, c) => EvalVar(a, c, false));
        FunctionRegistry.Register("VARP", (a, c) => EvalVar(a, c, false));

        FunctionRegistry.Register("AVEDEV", EvalAveDev);
        FunctionRegistry.Register("DEVSQ", EvalDevSq);
        FunctionRegistry.Register("GEOMEAN", EvalGeoMean);
        FunctionRegistry.Register("HARMEAN", EvalHarMean);
        FunctionRegistry.Register("TRIMMEAN", EvalTrimMean);
        FunctionRegistry.Register("CORREL", EvalCorrel);
        FunctionRegistry.Register("PEARSON", EvalCorrel);
        FunctionRegistry.Register("COVARIANCE.P", (a, c) => EvalCovariance(a, c, false));
        FunctionRegistry.Register("COVARIANCE.S", (a, c) => EvalCovariance(a, c, true));
        FunctionRegistry.Register("SLOPE", EvalSlope);
        FunctionRegistry.Register("INTERCEPT", EvalIntercept);
        FunctionRegistry.Register("RSQ", EvalRsq);
        FunctionRegistry.Register("FORECAST", EvalForecast);
        FunctionRegistry.Register("FORECAST.LINEAR", EvalForecast);
        FunctionRegistry.Register("TREND", EvalTrend);
        FunctionRegistry.Register("FREQUENCY", EvalFrequency);

        FunctionRegistry.Register("NORM.DIST", EvalNormDist);
        FunctionRegistry.Register("NORM.S.DIST", EvalNormSDist);
        FunctionRegistry.Register("NORM.INV", EvalNormInv);
        FunctionRegistry.Register("NORM.S.INV", EvalNormSInv);
        FunctionRegistry.Register("BINOM.DIST", EvalBinomDist);
        FunctionRegistry.Register("POISSON.DIST", EvalPoissonDist);
        FunctionRegistry.Register("EXPON.DIST", EvalExponDist);
        FunctionRegistry.Register("CONFIDENCE.NORM", EvalConfidenceNorm);
        FunctionRegistry.Register("STANDARDIZE", EvalStandardize);
        FunctionRegistry.Register("SKEW", EvalSkew);
        FunctionRegistry.Register("KURT", EvalKurt);
        FunctionRegistry.Register("FISHER", EvalFisher);
        FunctionRegistry.Register("PROB", EvalProb);
    }

    private static FormulaValue EvalAverage(List<FormulaValue> args, FormulaContext ctx)
    {
        if (!FunctionRegistry.TryCollectNumbers(args, ctx, out var nums, out var err)) return err ?? FormulaValue.FromError(FormulaErrorKind.Value);
        return nums.Count == 0 ? FormulaValue.FromError(FormulaErrorKind.Div0) : FormulaValue.FromNumber(nums.Average());
    }

    private static FormulaValue EvalAverageA(List<FormulaValue> args, FormulaContext ctx)
    {
        var nums = CollectAllAsNumbers(args, ctx);
        return nums.Count == 0 ? FormulaValue.FromError(FormulaErrorKind.Div0) : FormulaValue.FromNumber(nums.Average());
    }

    private static List<double> CollectAllAsNumbers(List<FormulaValue> args, FormulaContext ctx)
    {
        var list = new List<double>();
        foreach (var item in FunctionRegistry.FlattenValues(args, ctx))
        {
            if (item.Kind == FormulaValueKind.Blank) continue;
            if (item.Kind == FormulaValueKind.Number) list.Add(item.NumberValue);
            else if (item.Kind == FormulaValueKind.Bool) list.Add(item.BoolValue ? 1.0 : 0.0);
            else if (item.Kind == FormulaValueKind.Text) list.Add(0.0);
        }

        return list;
    }

    private static FormulaValue EvalCount(List<FormulaValue> args, FormulaContext ctx)
    {
        if (!FunctionRegistry.TryCollectNumbers(args, ctx, out var nums, out var err)) return err ?? FormulaValue.FromError(FormulaErrorKind.Value);
        return FormulaValue.FromNumber(nums.Count);
    }

    private static FormulaValue EvalCountA(List<FormulaValue> args, FormulaContext ctx)
    {
        int count = 0;
        foreach (var item in FunctionRegistry.FlattenValues(args, ctx))
        {
            if (item.Kind != FormulaValueKind.Blank) count++;
        }

        return FormulaValue.FromNumber(count);
    }

    private static FormulaValue EvalCountBlank(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        int count = 0;
        foreach (var item in FunctionRegistry.FlattenValues(new[] { args[0] }, ctx))
        {
            if (item.Kind == FormulaValueKind.Blank || (item.Kind == FormulaValueKind.Text && string.IsNullOrEmpty(item.TextValue)))
            {
                count++;
            }
        }

        return FormulaValue.FromNumber(count);
    }

    private static FormulaValue EvalCountIf(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        var arr = FunctionRegistry.ToArray(args[0], ctx);
        var criteria = FunctionRegistry.ToScalar(args[1], ctx);
        int count = 0;
        for (int r = 0; r < arr.GetLength(0); r++)
        {
            for (int c = 0; c < arr.GetLength(1); c++)
            {
                if (FormulaValue.CheckCriteria(arr[r, c], criteria)) count++;
            }
        }

        return FormulaValue.FromNumber(count);
    }

    private static FormulaValue EvalCountIfs(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2 || args.Count % 2 != 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        var pairs = new List<(FormulaValue[,] Range, FormulaValue Crit)>();
        for (int i = 0; i < args.Count; i += 2)
        {
            pairs.Add((FunctionRegistry.ToArray(args[i], ctx), FunctionRegistry.ToScalar(args[i + 1], ctx)));
        }

        int rows = pairs[0].Range.GetLength(0);
        int cols = pairs[0].Range.GetLength(1);
        int count = 0;
        for (int r = 0; r < rows; r++)
        {
            for (int c = 0; c < cols; c++)
            {
                bool ok = pairs.All(p => r < p.Range.GetLength(0) && c < p.Range.GetLength(1) && FormulaValue.CheckCriteria(p.Range[r, c], p.Crit));
                if (ok) count++;
            }
        }

        return FormulaValue.FromNumber(count);
    }

    private static FormulaValue EvalAverageIf(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        var condArr = FunctionRegistry.ToArray(args[0], ctx);
        var crit = FunctionRegistry.ToScalar(args[1], ctx);
        var avgArr = args.Count >= 3 ? FunctionRegistry.ToArray(args[2], ctx) : condArr;
        double sum = 0;
        int count = 0;

        for (int r = 0; r < condArr.GetLength(0); r++)
        {
            for (int c = 0; c < condArr.GetLength(1); c++)
            {
                if (!FormulaValue.CheckCriteria(condArr[r, c], crit)) continue;
                if (r < avgArr.GetLength(0) && c < avgArr.GetLength(1) && avgArr[r, c].Kind == FormulaValueKind.Number)
                {
                    sum += avgArr[r, c].NumberValue;
                    count++;
                }
            }
        }

        return count == 0 ? FormulaValue.FromError(FormulaErrorKind.Div0) : FormulaValue.FromNumber(sum / count);
    }

    private static FormulaValue EvalAverageIfs(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 3 || args.Count % 2 == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        var avgArr = FunctionRegistry.ToArray(args[0], ctx);
        var pairs = new List<(FormulaValue[,] Range, FormulaValue Crit)>();
        for (int i = 1; i + 1 < args.Count; i += 2)
        {
            pairs.Add((FunctionRegistry.ToArray(args[i], ctx), FunctionRegistry.ToScalar(args[i + 1], ctx)));
        }

        double sum = 0;
        int count = 0;
        for (int r = 0; r < avgArr.GetLength(0); r++)
        {
            for (int c = 0; c < avgArr.GetLength(1); c++)
            {
                if (pairs.All(p => r < p.Range.GetLength(0) && c < p.Range.GetLength(1) && FormulaValue.CheckCriteria(p.Range[r, c], p.Crit)))
                {
                    if (avgArr[r, c].Kind == FormulaValueKind.Number)
                    {
                        sum += avgArr[r, c].NumberValue;
                        count++;
                    }
                }
            }
        }

        return count == 0 ? FormulaValue.FromError(FormulaErrorKind.Div0) : FormulaValue.FromNumber(sum / count);
    }

    private static FormulaValue EvalMinMaxIfs(List<FormulaValue> args, FormulaContext ctx, bool isMax)
    {
        if (args.Count < 3 || args.Count % 2 == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        var valArr = FunctionRegistry.ToArray(args[0], ctx);
        var pairs = new List<(FormulaValue[,] Range, FormulaValue Crit)>();
        for (int i = 1; i + 1 < args.Count; i += 2)
        {
            pairs.Add((FunctionRegistry.ToArray(args[i], ctx), FunctionRegistry.ToScalar(args[i + 1], ctx)));
        }

        double? best = null;
        for (int r = 0; r < valArr.GetLength(0); r++)
        {
            for (int c = 0; c < valArr.GetLength(1); c++)
            {
                if (pairs.All(p => r < p.Range.GetLength(0) && c < p.Range.GetLength(1) && FormulaValue.CheckCriteria(p.Range[r, c], p.Crit)))
                {
                    if (valArr[r, c].Kind == FormulaValueKind.Number)
                    {
                        double v = valArr[r, c].NumberValue;
                        best = !best.HasValue ? v : (isMax ? Math.Max(best.Value, v) : Math.Min(best.Value, v));
                    }
                }
            }
        }

        return FormulaValue.FromNumber(best ?? 0.0);
    }

    private static FormulaValue EvalMax(List<FormulaValue> args, FormulaContext ctx)
    {
        if (!FunctionRegistry.TryCollectNumbers(args, ctx, out var nums, out var err)) return err ?? FormulaValue.FromError(FormulaErrorKind.Value);
        return nums.Count == 0 ? FormulaValue.FromNumber(0) : FormulaValue.FromNumber(nums.Max());
    }

    private static FormulaValue EvalMaxA(List<FormulaValue> args, FormulaContext ctx)
    {
        var nums = CollectAllAsNumbers(args, ctx);
        return nums.Count == 0 ? FormulaValue.FromNumber(0) : FormulaValue.FromNumber(nums.Max());
    }

    private static FormulaValue EvalMin(List<FormulaValue> args, FormulaContext ctx)
    {
        if (!FunctionRegistry.TryCollectNumbers(args, ctx, out var nums, out var err)) return err ?? FormulaValue.FromError(FormulaErrorKind.Value);
        return nums.Count == 0 ? FormulaValue.FromNumber(0) : FormulaValue.FromNumber(nums.Min());
    }

    private static FormulaValue EvalMinA(List<FormulaValue> args, FormulaContext ctx)
    {
        var nums = CollectAllAsNumbers(args, ctx);
        return nums.Count == 0 ? FormulaValue.FromNumber(0) : FormulaValue.FromNumber(nums.Min());
    }

    private static FormulaValue EvalMedian(List<FormulaValue> args, FormulaContext ctx)
    {
        if (!FunctionRegistry.TryCollectNumbers(args, ctx, out var nums, out var err)) return err ?? FormulaValue.FromError(FormulaErrorKind.Value);
        if (nums.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Num);
        nums.Sort();
        int mid = nums.Count / 2;
        return FormulaValue.FromNumber(nums.Count % 2 == 1 ? nums[mid] : (nums[mid - 1] + nums[mid]) / 2.0);
    }

    private static FormulaValue EvalMode(List<FormulaValue> args, FormulaContext ctx)
    {
        if (!FunctionRegistry.TryCollectNumbers(args, ctx, out var nums, out var err)) return err ?? FormulaValue.FromError(FormulaErrorKind.Value);
        var grp = nums.GroupBy(x => x).OrderByDescending(g => g.Count()).FirstOrDefault();
        if (grp == null || grp.Count() <= 1) return FormulaValue.FromError(FormulaErrorKind.NA);
        return FormulaValue.FromNumber(grp.Key);
    }

    private static FormulaValue EvalNthExtreme(List<FormulaValue> args, FormulaContext ctx, bool isLarge)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.TryCollectNumbers(new List<FormulaValue> { args[0] }, ctx, out var nums, out var err)) return err!;
        if (!FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double kd)) return FormulaValue.FromError(FormulaErrorKind.Value);
        int k = (int)kd;
        if (k < 1 || k > nums.Count) return FormulaValue.FromError(FormulaErrorKind.Num);
        nums.Sort();
        if (isLarge) nums.Reverse();
        return FormulaValue.FromNumber(nums[k - 1]);
    }

    private static FormulaValue EvalRank(List<FormulaValue> args, FormulaContext ctx, bool isAvg)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double target)) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.TryCollectNumbers(new List<FormulaValue> { args[1] }, ctx, out var nums, out var err)) return err!;
        bool asc = args.Count >= 3 && FunctionRegistry.ToScalar(args[2], ctx).TryGetNumber(out double ord) && ord != 0;

        nums.Sort();
        if (!asc) nums.Reverse();
        int first = nums.IndexOf(target);
        if (first < 0) return FormulaValue.FromError(FormulaErrorKind.NA);
        if (!isAvg) return FormulaValue.FromNumber(first + 1);

        int last = nums.LastIndexOf(target);
        return FormulaValue.FromNumber((first + 1 + last + 1) / 2.0);
    }

    private static FormulaValue EvalPercentile(List<FormulaValue> args, FormulaContext ctx, bool inclusive)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.TryCollectNumbers(new List<FormulaValue> { args[0] }, ctx, out var nums, out var err)) return err!;
        if (!FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double k)) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (nums.Count == 0 || k < 0 || k > 1) return FormulaValue.FromError(FormulaErrorKind.Num);

        nums.Sort();
        int n = nums.Count;
        if (inclusive)
        {
            double idx = k * (n - 1);
            int lo = (int)Math.Floor(idx);
            int hi = (int)Math.Ceiling(idx);
            return FormulaValue.FromNumber(nums[lo] + (idx - lo) * (nums[hi] - nums[lo]));
        }

        double idxExc = k * (n + 1) - 1;
        if (idxExc < 0 || idxExc > n - 1) return FormulaValue.FromError(FormulaErrorKind.Num);
        int loE = (int)Math.Floor(idxExc);
        int hiE = (int)Math.Ceiling(idxExc);
        return FormulaValue.FromNumber(nums[loE] + (idxExc - loE) * (nums[hiE] - nums[loE]));
    }

    private static FormulaValue EvalQuartile(List<FormulaValue> args, FormulaContext ctx, bool inclusive)
    {
        if (args.Count < 2 || !FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double q))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        return EvalPercentile(new List<FormulaValue> { args[0], FormulaValue.FromNumber(q / 4.0) }, ctx, inclusive);
    }

    private static FormulaValue EvalPercentRank(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.TryCollectNumbers(new List<FormulaValue> { args[0] }, ctx, out var nums, out var err)) return err!;
        if (!FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double x)) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (nums.Count <= 1) return FormulaValue.FromError(FormulaErrorKind.Num);

        int less = nums.Count(v => v < x);
        return FormulaValue.FromNumber((double)less / (nums.Count - 1));
    }

    private static FormulaValue EvalVar(List<FormulaValue> args, FormulaContext ctx, bool isSample)
    {
        if (!FunctionRegistry.TryCollectNumbers(args, ctx, out var nums, out var err)) return err ?? FormulaValue.FromError(FormulaErrorKind.Value);
        int minCount = isSample ? 2 : 1;
        if (nums.Count < minCount) return FormulaValue.FromError(FormulaErrorKind.Div0);
        double avg = nums.Average();
        double ss = nums.Sum(v => (v - avg) * (v - avg));
        return FormulaValue.FromNumber(ss / (isSample ? nums.Count - 1 : nums.Count));
    }

    private static FormulaValue EvalStdev(List<FormulaValue> args, FormulaContext ctx, bool isSample)
    {
        var v = EvalVar(args, ctx, isSample);
        return v.Kind == FormulaValueKind.Number ? FormulaValue.FromNumber(Math.Sqrt(v.NumberValue)) : v;
    }

    private static FormulaValue EvalAveDev(List<FormulaValue> args, FormulaContext ctx)
    {
        if (!FunctionRegistry.TryCollectNumbers(args, ctx, out var nums, out var err)) return err!;
        if (nums.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Num);
        double avg = nums.Average();
        return FormulaValue.FromNumber(nums.Average(x => Math.Abs(x - avg)));
    }

    private static FormulaValue EvalDevSq(List<FormulaValue> args, FormulaContext ctx)
    {
        if (!FunctionRegistry.TryCollectNumbers(args, ctx, out var nums, out var err)) return err!;
        if (nums.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Num);
        double avg = nums.Average();
        return FormulaValue.FromNumber(nums.Sum(x => (x - avg) * (x - avg)));
    }

    private static FormulaValue EvalGeoMean(List<FormulaValue> args, FormulaContext ctx)
    {
        if (!FunctionRegistry.TryCollectNumbers(args, ctx, out var nums, out var err)) return err!;
        if (nums.Count == 0 || nums.Any(x => x <= 0)) return FormulaValue.FromError(FormulaErrorKind.Num);
        return FormulaValue.FromNumber(Math.Exp(nums.Average(Math.Log)));
    }

    private static FormulaValue EvalHarMean(List<FormulaValue> args, FormulaContext ctx)
    {
        if (!FunctionRegistry.TryCollectNumbers(args, ctx, out var nums, out var err)) return err!;
        if (nums.Count == 0 || nums.Any(x => x <= 0)) return FormulaValue.FromError(FormulaErrorKind.Num);
        return FormulaValue.FromNumber(nums.Count / nums.Sum(x => 1.0 / x));
    }

    private static FormulaValue EvalTrimMean(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.TryCollectNumbers(new List<FormulaValue> { args[0] }, ctx, out var nums, out var err)) return err!;
        if (!FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double pct) || pct < 0 || pct >= 1) return FormulaValue.FromError(FormulaErrorKind.Num);
        nums.Sort();
        int trimEach = (int)Math.Floor(nums.Count * pct / 2.0);
        var trimmed = nums.Skip(trimEach).Take(nums.Count - 2 * trimEach).ToList();
        return trimmed.Count == 0 ? FormulaValue.FromError(FormulaErrorKind.Num) : FormulaValue.FromNumber(trimmed.Average());
    }

    private static bool TryExtractPairs(FormulaValue a, FormulaValue b, FormulaContext ctx, out List<(double X, double Y)> pairs)
    {
        pairs = new List<(double, double)>();
        var listA = FunctionRegistry.FlattenValues(new[] { a }, ctx).ToList();
        var listB = FunctionRegistry.FlattenValues(new[] { b }, ctx).ToList();
        int n = Math.Min(listA.Count, listB.Count);
        for (int i = 0; i < n; i++)
        {
            if (listA[i].Kind == FormulaValueKind.Number && listB[i].Kind == FormulaValueKind.Number)
            {
                pairs.Add((listA[i].NumberValue, listB[i].NumberValue));
            }
        }

        return pairs.Count > 0;
    }

    private static FormulaValue EvalCorrel(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2 || !TryExtractPairs(args[0], args[1], ctx, out var pairs)) return FormulaValue.FromError(FormulaErrorKind.Div0);
        double mx = pairs.Average(p => p.X);
        double my = pairs.Average(p => p.Y);
        double num = pairs.Sum(p => (p.X - mx) * (p.Y - my));
        double den = Math.Sqrt(pairs.Sum(p => (p.X - mx) * (p.X - mx)) * pairs.Sum(p => (p.Y - my) * (p.Y - my)));
        return Math.Abs(den) < 1e-15 ? FormulaValue.FromError(FormulaErrorKind.Div0) : FormulaValue.FromNumber(num / den);
    }

    private static FormulaValue EvalCovariance(List<FormulaValue> args, FormulaContext ctx, bool sample)
    {
        if (args.Count < 2 || !TryExtractPairs(args[0], args[1], ctx, out var pairs)) return FormulaValue.FromError(FormulaErrorKind.Div0);
        int denom = sample ? pairs.Count - 1 : pairs.Count;
        if (denom <= 0) return FormulaValue.FromError(FormulaErrorKind.Div0);
        double mx = pairs.Average(p => p.X);
        double my = pairs.Average(p => p.Y);
        return FormulaValue.FromNumber(pairs.Sum(p => (p.X - mx) * (p.Y - my)) / denom);
    }

    private static FormulaValue EvalSlope(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2 || !TryExtractPairs(args[1], args[0], ctx, out var pairs)) return FormulaValue.FromError(FormulaErrorKind.Div0);
        double mx = pairs.Average(p => p.X);
        double my = pairs.Average(p => p.Y);
        double num = pairs.Sum(p => (p.X - mx) * (p.Y - my));
        double den = pairs.Sum(p => (p.X - mx) * (p.X - mx));
        return Math.Abs(den) < 1e-15 ? FormulaValue.FromError(FormulaErrorKind.Div0) : FormulaValue.FromNumber(num / den);
    }

    private static FormulaValue EvalIntercept(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2 || !TryExtractPairs(args[1], args[0], ctx, out var pairs)) return FormulaValue.FromError(FormulaErrorKind.Div0);
        var slopeVal = EvalSlope(args, ctx);
        if (slopeVal.Kind != FormulaValueKind.Number) return slopeVal;
        double mx = pairs.Average(p => p.X);
        double my = pairs.Average(p => p.Y);
        return FormulaValue.FromNumber(my - slopeVal.NumberValue * mx);
    }

    private static FormulaValue EvalRsq(List<FormulaValue> args, FormulaContext ctx)
    {
        var r = EvalCorrel(args, ctx);
        return r.Kind == FormulaValueKind.Number ? FormulaValue.FromNumber(r.NumberValue * r.NumberValue) : r;
    }

    private static FormulaValue EvalForecast(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 3 || !FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double x)) return FormulaValue.FromError(FormulaErrorKind.Value);
        var slope = EvalSlope(new List<FormulaValue> { args[1], args[2] }, ctx);
        var intercept = EvalIntercept(new List<FormulaValue> { args[1], args[2] }, ctx);
        if (slope.Kind != FormulaValueKind.Number || intercept.Kind != FormulaValueKind.Number) return slope;
        return FormulaValue.FromNumber(intercept.NumberValue + slope.NumberValue * x);
    }

    private static FormulaValue EvalTrend(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 1) return FormulaValue.FromError(FormulaErrorKind.Value);
        var yVals = FunctionRegistry.FlattenValues(new[] { args[0] }, ctx).Where(v => v.Kind == FormulaValueKind.Number).Select(v => v.NumberValue).ToList();
        if (yVals.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        var xVals = args.Count >= 2 && !args[1].IsOmitted
            ? FunctionRegistry.FlattenValues(new[] { args[1] }, ctx).Where(v => v.Kind == FormulaValueKind.Number).Select(v => v.NumberValue).ToList()
            : Enumerable.Range(1, yVals.Count).Select(i => (double)i).ToList();
        var newX = args.Count >= 3 && !args[2].IsOmitted ? FunctionRegistry.ToArray(args[2], ctx) : null;

        int n = Math.Min(xVals.Count, yVals.Count);
        double mx = xVals.Take(n).Average();
        double my = yVals.Take(n).Average();
        double num = 0, den = 0;
        for (int i = 0; i < n; i++)
        {
            num += (xVals[i] - mx) * (yVals[i] - my);
            den += (xVals[i] - mx) * (xVals[i] - mx);
        }

        double slope = Math.Abs(den) < 1e-15 ? 0 : num / den;
        double intercept = my - slope * mx;
        if (newX == null)
        {
            var res = new FormulaValue[n, 1];
            for (int i = 0; i < n; i++) res[i, 0] = FormulaValue.FromNumber(intercept + slope * xVals[i]);
            return FormulaValue.FromArray(res);
        }

        var outArr = new FormulaValue[newX.GetLength(0), newX.GetLength(1)];
        for (int r = 0; r < newX.GetLength(0); r++)
        {
            for (int c = 0; c < newX.GetLength(1); c++)
            {
                outArr[r, c] = newX[r, c].TryGetNumber(out double nx)
                    ? FormulaValue.FromNumber(intercept + slope * nx)
                    : FormulaValue.FromError(FormulaErrorKind.Value);
            }
        }

        return FormulaValue.FromArray(outArr);
    }

    private static FormulaValue EvalFrequency(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        FunctionRegistry.TryCollectNumbers(new List<FormulaValue> { args[0] }, ctx, out var data, out _);
        FunctionRegistry.TryCollectNumbers(new List<FormulaValue> { args[1] }, ctx, out var bins, out _);
        var sortedBins = bins.OrderBy(b => b).ToList();
        var counts = new int[sortedBins.Count + 1];

        foreach (double d in data)
        {
            int idx = sortedBins.FindIndex(b => d <= b);
            if (idx < 0) counts[sortedBins.Count]++;
            else counts[idx]++;
        }

        var res = new FormulaValue[counts.Length, 1];
        for (int i = 0; i < counts.Length; i++) res[i, 0] = FormulaValue.FromNumber(counts[i]);
        return FormulaValue.FromArray(res);
    }

    private static double StandardNormalPdf(double z) => Math.Exp(-0.5 * z * z) / Math.Sqrt(2.0 * Math.PI);

    private static double StandardNormalCdf(double z)
    {
        double t = 1.0 / (1.0 + 0.2316419 * Math.Abs(z));
        double d = 0.3989422804014327 * Math.Exp(-z * z / 2.0);
        double prob = d * t * (0.31938153 + t * (-0.356563782 + t * (1.781477937 + t * (-1.821255978 + t * 1.330274429))));
        return z >= 0 ? 1.0 - prob : prob;
    }

    private static double StandardNormalInv(double p)
    {
        double lo = -10.0, hi = 10.0;
        for (int i = 0; i < 80; i++)
        {
            double mid = (lo + hi) * 0.5;
            if (StandardNormalCdf(mid) < p) lo = mid;
            else hi = mid;
        }

        return (lo + hi) * 0.5;
    }

    private static FormulaValue EvalNormDist(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 4) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double x) ||
            !FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double mean) ||
            !FunctionRegistry.ToScalar(args[2], ctx).TryGetNumber(out double sd) ||
            !FunctionRegistry.ToScalar(args[3], ctx).TryGetBool(out bool cum))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        if (sd <= 0) return FormulaValue.FromError(FormulaErrorKind.Num);
        double z = (x - mean) / sd;
        return FormulaValue.FromNumber(cum ? StandardNormalCdf(z) : StandardNormalPdf(z) / sd);
    }

    private static FormulaValue EvalNormSDist(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 1 || !FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double z)) return FormulaValue.FromError(FormulaErrorKind.Value);
        bool cum = args.Count < 2 || (FunctionRegistry.ToScalar(args[1], ctx).TryGetBool(out bool c) && c);
        return FormulaValue.FromNumber(cum ? StandardNormalCdf(z) : StandardNormalPdf(z));
    }

    private static FormulaValue EvalNormInv(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 3) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double p) ||
            !FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double mean) ||
            !FunctionRegistry.ToScalar(args[2], ctx).TryGetNumber(out double sd))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        if (p <= 0 || p >= 1 || sd <= 0) return FormulaValue.FromError(FormulaErrorKind.Num);
        return FormulaValue.FromNumber(mean + sd * StandardNormalInv(p));
    }

    private static FormulaValue EvalNormSInv(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 1 || !FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double p)) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (p <= 0 || p >= 1) return FormulaValue.FromError(FormulaErrorKind.Num);
        return FormulaValue.FromNumber(StandardNormalInv(p));
    }

    private static FormulaValue EvalBinomDist(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 4) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double sD) ||
            !FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double nD) ||
            !FunctionRegistry.ToScalar(args[2], ctx).TryGetNumber(out double p) ||
            !FunctionRegistry.ToScalar(args[3], ctx).TryGetBool(out bool cum))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        int s = (int)sD, n = (int)nD;
        if (s < 0 || s > n || p < 0 || p > 1) return FormulaValue.FromError(FormulaErrorKind.Num);
        double Pmf(int k) => MathTrigFunctions.Binomial(n, k) * Math.Pow(p, k) * Math.Pow(1 - p, n - k);
        if (!cum) return FormulaValue.FromNumber(Pmf(s));
        double sum = 0;
        for (int i = 0; i <= s; i++) sum += Pmf(i);
        return FormulaValue.FromNumber(sum);
    }

    private static FormulaValue EvalPoissonDist(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 3) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double xD) ||
            !FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double mean) ||
            !FunctionRegistry.ToScalar(args[2], ctx).TryGetBool(out bool cum))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        int x = (int)xD;
        if (x < 0 || mean < 0) return FormulaValue.FromError(FormulaErrorKind.Num);
        double Fact(int k) { double r = 1; for (int i = 2; i <= k; i++) r *= i; return r; }
        double Pmf(int k) => Math.Exp(-mean) * Math.Pow(mean, k) / Fact(k);
        if (!cum) return FormulaValue.FromNumber(Pmf(x));
        double sum = 0;
        for (int i = 0; i <= x; i++) sum += Pmf(i);
        return FormulaValue.FromNumber(sum);
    }

    private static FormulaValue EvalExponDist(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 3) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double x) ||
            !FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double lam) ||
            !FunctionRegistry.ToScalar(args[2], ctx).TryGetBool(out bool cum))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        if (x < 0 || lam <= 0) return FormulaValue.FromError(FormulaErrorKind.Num);
        return FormulaValue.FromNumber(cum ? 1.0 - Math.Exp(-lam * x) : lam * Math.Exp(-lam * x));
    }

    private static FormulaValue EvalConfidenceNorm(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 3) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double alpha) ||
            !FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double sd) ||
            !FunctionRegistry.ToScalar(args[2], ctx).TryGetNumber(out double size))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        if (alpha <= 0 || alpha >= 1 || sd <= 0 || size < 1) return FormulaValue.FromError(FormulaErrorKind.Num);
        double z = StandardNormalInv(1.0 - alpha / 2.0);
        return FormulaValue.FromNumber(z * sd / Math.Sqrt(size));
    }

    private static FormulaValue EvalStandardize(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 3) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double x) ||
            !FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double mean) ||
            !FunctionRegistry.ToScalar(args[2], ctx).TryGetNumber(out double sd))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        if (sd <= 0) return FormulaValue.FromError(FormulaErrorKind.Num);
        return FormulaValue.FromNumber((x - mean) / sd);
    }

    private static FormulaValue EvalSkew(List<FormulaValue> args, FormulaContext ctx)
    {
        if (!FunctionRegistry.TryCollectNumbers(args, ctx, out var nums, out var err) || nums.Count < 3) return FormulaValue.FromError(FormulaErrorKind.Div0);
        int n = nums.Count;
        double mean = nums.Average();
        double sd = Math.Sqrt(nums.Sum(x => (x - mean) * (x - mean)) / (n - 1));
        if (sd == 0) return FormulaValue.FromError(FormulaErrorKind.Div0);
        double sum = nums.Sum(x => Math.Pow((x - mean) / sd, 3));
        return FormulaValue.FromNumber((n / ((double)(n - 1) * (n - 2))) * sum);
    }

    private static FormulaValue EvalKurt(List<FormulaValue> args, FormulaContext ctx)
    {
        if (!FunctionRegistry.TryCollectNumbers(args, ctx, out var nums, out var err) || nums.Count < 4) return FormulaValue.FromError(FormulaErrorKind.Div0);
        int n = nums.Count;
        double mean = nums.Average();
        double sd = Math.Sqrt(nums.Sum(x => (x - mean) * (x - mean)) / (n - 1));
        if (sd == 0) return FormulaValue.FromError(FormulaErrorKind.Div0);
        double sum = nums.Sum(x => Math.Pow((x - mean) / sd, 4));
        double term1 = ((double)n * (n + 1)) / ((n - 1) * (n - 2) * (n - 3)) * sum;
        double term2 = (3.0 * (n - 1) * (n - 1)) / ((n - 2) * (n - 3));
        return FormulaValue.FromNumber(term1 - term2);
    }

    private static FormulaValue EvalFisher(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0 || !FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double x) || x <= -1 || x >= 1)
        {
            return FormulaValue.FromError(FormulaErrorKind.Num);
        }

        return FormulaValue.FromNumber(0.5 * Math.Log((1 + x) / (1 - x)));
    }

    private static FormulaValue EvalProb(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 3) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!TryExtractPairs(args[0], args[1], ctx, out var pairs)) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[2], ctx).TryGetNumber(out double lo)) return FormulaValue.FromError(FormulaErrorKind.Value);
        double hi = args.Count >= 4 && FunctionRegistry.ToScalar(args[3], ctx).TryGetNumber(out double h) ? h : lo;
        return FormulaValue.FromNumber(pairs.Where(p => p.X >= lo && p.X <= hi).Sum(p => p.Y));
    }
}

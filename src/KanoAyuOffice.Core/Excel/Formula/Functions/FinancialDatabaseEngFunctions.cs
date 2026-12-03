using System.Numerics;

namespace KanoAyuOffice.Core.Excel.Formula.Functions;

public static class FinancialDatabaseEngFunctions
{
    public static void RegisterAll()
    {
        // Financial
        FunctionRegistry.Register("PMT", EvalPmt);
        FunctionRegistry.Register("PPMT", EvalPpmt);
        FunctionRegistry.Register("IPMT", EvalIpmt);
        FunctionRegistry.Register("FV", EvalFv);
        FunctionRegistry.Register("PV", EvalPv);
        FunctionRegistry.Register("NPER", EvalNper);
        FunctionRegistry.Register("RATE", EvalRate);
        FunctionRegistry.Register("NPV", EvalNpv);
        FunctionRegistry.Register("XNPV", EvalXnpv);
        FunctionRegistry.Register("IRR", EvalIrr);
        FunctionRegistry.Register("XIRR", EvalXirr);
        FunctionRegistry.Register("MIRR", EvalMirr);
        FunctionRegistry.Register("SLN", EvalSln);
        FunctionRegistry.Register("SYD", EvalSyd);
        FunctionRegistry.Register("DB", EvalDb);
        FunctionRegistry.Register("DDB", EvalDdb);
        FunctionRegistry.Register("EFFECT", EvalEffect);
        FunctionRegistry.Register("NOMINAL", EvalNominal);
        FunctionRegistry.Register("CUMIPMT", EvalCumIpmt);
        FunctionRegistry.Register("CUMPRINC", EvalCumPrinc);
        FunctionRegistry.Register("PDURATION", EvalPDuration);
        FunctionRegistry.Register("RRI", EvalRri);

        // Database
        FunctionRegistry.Register("DSUM", (a, c) => EvalDbFunc(a, c, "SUM"));
        FunctionRegistry.Register("DAVERAGE", (a, c) => EvalDbFunc(a, c, "AVERAGE"));
        FunctionRegistry.Register("DCOUNT", (a, c) => EvalDbFunc(a, c, "COUNT"));
        FunctionRegistry.Register("DCOUNTA", (a, c) => EvalDbFunc(a, c, "COUNTA"));
        FunctionRegistry.Register("DMAX", (a, c) => EvalDbFunc(a, c, "MAX"));
        FunctionRegistry.Register("DMIN", (a, c) => EvalDbFunc(a, c, "MIN"));
        FunctionRegistry.Register("DGET", (a, c) => EvalDbFunc(a, c, "GET"));
        FunctionRegistry.Register("DPRODUCT", (a, c) => EvalDbFunc(a, c, "PRODUCT"));
        FunctionRegistry.Register("DSTDEV", (a, c) => EvalDbFunc(a, c, "STDEV"));
        FunctionRegistry.Register("DSTDEVP", (a, c) => EvalDbFunc(a, c, "STDEVP"));
        FunctionRegistry.Register("DVAR", (a, c) => EvalDbFunc(a, c, "VAR"));
        FunctionRegistry.Register("DVARP", (a, c) => EvalDbFunc(a, c, "VARP"));

        // Engineering
        FunctionRegistry.Register("BIN2DEC", (a, c) => ConvertRadix(a, c, 2, 10));
        FunctionRegistry.Register("BIN2HEX", (a, c) => ConvertRadix(a, c, 2, 16));
        FunctionRegistry.Register("BIN2OCT", (a, c) => ConvertRadix(a, c, 2, 8));
        FunctionRegistry.Register("DEC2BIN", (a, c) => ConvertRadix(a, c, 10, 2));
        FunctionRegistry.Register("DEC2HEX", (a, c) => ConvertRadix(a, c, 10, 16));
        FunctionRegistry.Register("DEC2OCT", (a, c) => ConvertRadix(a, c, 10, 8));
        FunctionRegistry.Register("HEX2BIN", (a, c) => ConvertRadix(a, c, 16, 2));
        FunctionRegistry.Register("HEX2DEC", (a, c) => ConvertRadix(a, c, 16, 10));
        FunctionRegistry.Register("HEX2OCT", (a, c) => ConvertRadix(a, c, 16, 8));
        FunctionRegistry.Register("OCT2BIN", (a, c) => ConvertRadix(a, c, 8, 2));
        FunctionRegistry.Register("OCT2DEC", (a, c) => ConvertRadix(a, c, 8, 10));
        FunctionRegistry.Register("OCT2HEX", (a, c) => ConvertRadix(a, c, 8, 16));
        FunctionRegistry.Register("BITAND", (a, c) => EvalBitOp(a, c, 0));
        FunctionRegistry.Register("BITOR", (a, c) => EvalBitOp(a, c, 1));
        FunctionRegistry.Register("BITXOR", (a, c) => EvalBitOp(a, c, 2));
        FunctionRegistry.Register("BITLSHIFT", (a, c) => EvalBitShift(a, c, true));
        FunctionRegistry.Register("BITRSHIFT", (a, c) => EvalBitShift(a, c, false));
        FunctionRegistry.Register("CONVERT", EvalConvert);
        FunctionRegistry.Register("DELTA", EvalDelta);
        FunctionRegistry.Register("GESTEP", EvalGeStep);
        FunctionRegistry.Register("ERF", EvalErf);
        FunctionRegistry.Register("ERFC", EvalErfc);
        FunctionRegistry.Register("COMPLEX", EvalComplex);
        FunctionRegistry.Register("IMABS", EvalImAbs);
        FunctionRegistry.Register("IMAGINARY", EvalImaginary);
        FunctionRegistry.Register("IMREAL", EvalImReal);
        FunctionRegistry.Register("IMSUM", (a, c) => EvalImArith(a, c, '+'));
        FunctionRegistry.Register("IMSUB", (a, c) => EvalImArith(a, c, '-'));
        FunctionRegistry.Register("IMPRODUCT", (a, c) => EvalImArith(a, c, '*'));
        FunctionRegistry.Register("IMDIV", (a, c) => EvalImArith(a, c, '/'));
    }

    private static double ComputePmt(double rate, double nper, double pv, double fv, int type)
    {
        if (Math.Abs(rate) < 1e-12) return -(pv + fv) / nper;
        double pvif = Math.Pow(1 + rate, nper);
        double pmt = rate / (pvif - 1) * -(pv * pvif + fv);
        if (type == 1) pmt /= (1 + rate);
        return pmt;
    }

    private static FormulaValue EvalPmt(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 3) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double rate) ||
            !FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double nper) ||
            !FunctionRegistry.ToScalar(args[2], ctx).TryGetNumber(out double pv))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        double fv = args.Count >= 4 && !args[3].IsOmitted && FunctionRegistry.ToScalar(args[3], ctx).TryGetNumber(out double f) ? f : 0.0;
        int type = args.Count >= 5 && !args[4].IsOmitted && FunctionRegistry.ToScalar(args[4], ctx).TryGetNumber(out double t) ? (int)t : 0;
        return nper == 0 ? FormulaValue.FromError(FormulaErrorKind.Num) : FormulaValue.FromNumber(ComputePmt(rate, nper, pv, fv, type));
    }

    private static double ComputeIpmt(double rate, int per, double nper, double pv, double fv, int type)
    {
        double pmt = ComputePmt(rate, nper, pv, fv, type);
        if (per == 1 && type == 1) return 0;
        double f = Math.Pow(1 + rate, per - 1);
        double bal = -(pv * f + pmt * (type == 1 ? 1 + rate : 1) * (f - 1) / rate);
        return -bal * rate;
    }

    private static FormulaValue EvalIpmt(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 4) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double rate) ||
            !FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double perD) ||
            !FunctionRegistry.ToScalar(args[2], ctx).TryGetNumber(out double nper) ||
            !FunctionRegistry.ToScalar(args[3], ctx).TryGetNumber(out double pv))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        double fv = args.Count >= 5 && !args[4].IsOmitted && FunctionRegistry.ToScalar(args[4], ctx).TryGetNumber(out double f) ? f : 0.0;
        int type = args.Count >= 6 && !args[5].IsOmitted && FunctionRegistry.ToScalar(args[5], ctx).TryGetNumber(out double t) ? (int)t : 0;
        return FormulaValue.FromNumber(ComputeIpmt(rate, (int)perD, nper, pv, fv, type));
    }

    private static FormulaValue EvalPpmt(List<FormulaValue> args, FormulaContext ctx)
    {
        var pmt = EvalPmt(new List<FormulaValue> { args[0], args[2], args[3], args.Count >= 5 ? args[4] : FormulaValue.FromNumber(0), args.Count >= 6 ? args[5] : FormulaValue.FromNumber(0) }, ctx);
        var ipmt = EvalIpmt(args, ctx);
        if (pmt.Kind != FormulaValueKind.Number || ipmt.Kind != FormulaValueKind.Number) return FormulaValue.FromError(FormulaErrorKind.Value);
        return FormulaValue.FromNumber(pmt.NumberValue - ipmt.NumberValue);
    }

    private static FormulaValue EvalFv(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 3) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double rate) ||
            !FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double nper) ||
            !FunctionRegistry.ToScalar(args[2], ctx).TryGetNumber(out double pmt))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        double pv = args.Count >= 4 && !args[3].IsOmitted && FunctionRegistry.ToScalar(args[3], ctx).TryGetNumber(out double p) ? p : 0.0;
        int type = args.Count >= 5 && !args[4].IsOmitted && FunctionRegistry.ToScalar(args[4], ctx).TryGetNumber(out double t) ? (int)t : 0;
        if (Math.Abs(rate) < 1e-12) return FormulaValue.FromNumber(-(pv + pmt * nper));
        double pvif = Math.Pow(1 + rate, nper);
        return FormulaValue.FromNumber(-(pv * pvif + pmt * (1 + rate * type) * (pvif - 1) / rate));
    }

    private static FormulaValue EvalPv(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 3) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double rate) ||
            !FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double nper) ||
            !FunctionRegistry.ToScalar(args[2], ctx).TryGetNumber(out double pmt))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        double fv = args.Count >= 4 && !args[3].IsOmitted && FunctionRegistry.ToScalar(args[3], ctx).TryGetNumber(out double f) ? f : 0.0;
        int type = args.Count >= 5 && !args[4].IsOmitted && FunctionRegistry.ToScalar(args[4], ctx).TryGetNumber(out double t) ? (int)t : 0;
        if (Math.Abs(rate) < 1e-12) return FormulaValue.FromNumber(-(fv + pmt * nper));
        double pvif = Math.Pow(1 + rate, nper);
        return FormulaValue.FromNumber(-(fv + pmt * (1 + rate * type) * (pvif - 1) / rate) / pvif);
    }

    private static FormulaValue EvalNper(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 3) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double rate) ||
            !FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double pmt) ||
            !FunctionRegistry.ToScalar(args[2], ctx).TryGetNumber(out double pv))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        double fv = args.Count >= 4 && !args[3].IsOmitted && FunctionRegistry.ToScalar(args[3], ctx).TryGetNumber(out double f) ? f : 0.0;
        int type = args.Count >= 5 && !args[4].IsOmitted && FunctionRegistry.ToScalar(args[4], ctx).TryGetNumber(out double t) ? (int)t : 0;
        if (Math.Abs(rate) < 1e-12) return FormulaValue.FromNumber(-(pv + fv) / pmt);
        double num = pmt * (1 + rate * type) - fv * rate;
        double den = pmt * (1 + rate * type) + pv * rate;
        if (num / den <= 0) return FormulaValue.FromError(FormulaErrorKind.Num);
        return FormulaValue.FromNumber(Math.Log(num / den) / Math.Log(1 + rate));
    }

    private static FormulaValue EvalRate(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 3) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double nper) ||
            !FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double pmt) ||
            !FunctionRegistry.ToScalar(args[2], ctx).TryGetNumber(out double pv))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        double fv = args.Count >= 4 && !args[3].IsOmitted && FunctionRegistry.ToScalar(args[3], ctx).TryGetNumber(out double f) ? f : 0.0;
        int type = args.Count >= 5 && !args[4].IsOmitted && FunctionRegistry.ToScalar(args[4], ctx).TryGetNumber(out double t) ? (int)t : 0;
        double rate = args.Count >= 6 && !args[5].IsOmitted && FunctionRegistry.ToScalar(args[5], ctx).TryGetNumber(out double g) ? g : 0.1;

        for (int iter = 0; iter < 50; iter++)
        {
            double fVal = Math.Abs(rate) < 1e-9
                ? pv + pmt * nper + fv
                : pv * Math.Pow(1 + rate, nper) + pmt * (1 + rate * type) * (Math.Pow(1 + rate, nper) - 1) / rate + fv;
            double dRate = 1e-6;
            double fVal2 = (pv * Math.Pow(1 + rate + dRate, nper) + pmt * (1 + (rate + dRate) * type) * (Math.Pow(1 + rate + dRate, nper) - 1) / (rate + dRate) + fv);
            double deriv = (fVal2 - fVal) / dRate;
            if (Math.Abs(deriv) < 1e-14) break;
            double next = rate - fVal / deriv;
            if (Math.Abs(next - rate) < 1e-9) return FormulaValue.FromNumber(next);
            rate = next;
        }

        return FormulaValue.FromNumber(rate);
    }

    private static FormulaValue EvalNpv(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2 || !FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double rate))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        FunctionRegistry.TryCollectNumbers(args.Skip(1).ToList(), ctx, out var flows, out _);
        double npv = 0;
        for (int i = 0; i < flows.Count; i++) npv += flows[i] / Math.Pow(1 + rate, i + 1);
        return FormulaValue.FromNumber(npv);
    }

    private static FormulaValue EvalXnpv(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 3 || !FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double rate))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        FunctionRegistry.TryCollectNumbers(new List<FormulaValue> { args[1] }, ctx, out var vals, out _);
        var dates = FunctionRegistry.FlattenValues(new[] { args[2] }, ctx).Select(v => FormulaValue.TryParseDateOrSerial(v, out var dt) ? dt : (DateTime?)null).ToList();
        if (vals.Count == 0 || vals.Count != dates.Count || dates.Any(d => d == null)) return FormulaValue.FromError(FormulaErrorKind.Value);

        var d0 = dates[0]!.Value;
        double sum = 0;
        for (int i = 0; i < vals.Count; i++)
        {
            double years = (dates[i]!.Value - d0).TotalDays / 365.0;
            sum += vals[i] / Math.Pow(1 + rate, years);
        }

        return FormulaValue.FromNumber(sum);
    }

    private static FormulaValue EvalIrr(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 1) return FormulaValue.FromError(FormulaErrorKind.Value);
        FunctionRegistry.TryCollectNumbers(new List<FormulaValue> { args[0] }, ctx, out var flows, out _);
        if (flows.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Num);
        double irr = args.Count >= 2 && FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double g) ? g : 0.1;

        for (int iter = 0; iter < 100; iter++)
        {
            double f = 0, df = 0;
            for (int i = 0; i < flows.Count; i++)
            {
                double denom = Math.Pow(1 + irr, i);
                f += flows[i] / denom;
                if (i > 0) df -= i * flows[i] / (denom * (1 + irr));
            }

            if (Math.Abs(df) < 1e-14) break;
            double next = irr - f / df;
            if (Math.Abs(next - irr) < 1e-9) return FormulaValue.FromNumber(next);
            irr = next;
        }

        return FormulaValue.FromError(FormulaErrorKind.Num);
    }

    private static FormulaValue EvalXirr(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        FunctionRegistry.TryCollectNumbers(new List<FormulaValue> { args[0] }, ctx, out var vals, out _);
        var dates = FunctionRegistry.FlattenValues(new[] { args[1] }, ctx).Select(v => FormulaValue.TryParseDateOrSerial(v, out var dt) ? dt : (DateTime?)null).ToList();
        if (vals.Count < 2 || vals.Count != dates.Count || dates.Any(d => d == null)) return FormulaValue.FromError(FormulaErrorKind.Value);

        var d0 = dates[0]!.Value;
        double rate = args.Count >= 3 && FunctionRegistry.ToScalar(args[2], ctx).TryGetNumber(out double g) ? g : 0.1;
        for (int iter = 0; iter < 100; iter++)
        {
            double f = 0, df = 0;
            for (int i = 0; i < vals.Count; i++)
            {
                double yrs = (dates[i]!.Value - d0).TotalDays / 365.0;
                double d = Math.Pow(1 + rate, yrs);
                f += vals[i] / d;
                df -= yrs * vals[i] / (d * (1 + rate));
            }

            if (Math.Abs(df) < 1e-14) break;
            double next = rate - f / df;
            if (Math.Abs(next - rate) < 1e-9) return FormulaValue.FromNumber(next);
            rate = next;
        }

        return FormulaValue.FromError(FormulaErrorKind.Num);
    }

    private static FormulaValue EvalMirr(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 3) return FormulaValue.FromError(FormulaErrorKind.Value);
        FunctionRegistry.TryCollectNumbers(new List<FormulaValue> { args[0] }, ctx, out var flows, out _);
        if (!FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double finRate) ||
            !FunctionRegistry.ToScalar(args[2], ctx).TryGetNumber(out double reinvRate))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        int n = flows.Count;
        double posFv = 0, negPv = 0;
        for (int i = 0; i < n; i++)
        {
            if (flows[i] >= 0) posFv += flows[i] * Math.Pow(1 + reinvRate, n - 1 - i);
            else negPv += flows[i] / Math.Pow(1 + finRate, i);
        }

        if (negPv == 0 || posFv == 0) return FormulaValue.FromError(FormulaErrorKind.Div0);
        return FormulaValue.FromNumber(Math.Pow(-posFv / negPv, 1.0 / (n - 1)) - 1.0);
    }

    private static FormulaValue EvalSln(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 3) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double cost) ||
            !FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double salvage) ||
            !FunctionRegistry.ToScalar(args[2], ctx).TryGetNumber(out double life) || life <= 0)
        {
            return FormulaValue.FromError(FormulaErrorKind.Div0);
        }

        return FormulaValue.FromNumber((cost - salvage) / life);
    }

    private static FormulaValue EvalSyd(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 4) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double cost) ||
            !FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double salvage) ||
            !FunctionRegistry.ToScalar(args[2], ctx).TryGetNumber(out double life) ||
            !FunctionRegistry.ToScalar(args[3], ctx).TryGetNumber(out double per))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        return FormulaValue.FromNumber((cost - salvage) * (life - per + 1) * 2.0 / (life * (life + 1)));
    }

    private static FormulaValue EvalDb(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 4) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double cost) ||
            !FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double salvage) ||
            !FunctionRegistry.ToScalar(args[2], ctx).TryGetNumber(out double life) ||
            !FunctionRegistry.ToScalar(args[3], ctx).TryGetNumber(out double period))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        double month = args.Count >= 5 && FunctionRegistry.ToScalar(args[4], ctx).TryGetNumber(out double m) ? m : 12.0;
        double rate = Math.Round(1 - Math.Pow(salvage / cost, 1.0 / life), 3);
        double dep = cost * rate * month / 12.0;
        double totalDep = dep;
        if (period == 1) return FormulaValue.FromNumber(dep);

        for (int p = 2; p <= (int)period; p++)
        {
            dep = (p > life) ? (cost - totalDep) * rate * (12.0 - month) / 12.0 : (cost - totalDep) * rate;
            totalDep += dep;
        }

        return FormulaValue.FromNumber(dep);
    }

    private static FormulaValue EvalDdb(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 4) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double cost) ||
            !FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double salvage) ||
            !FunctionRegistry.ToScalar(args[2], ctx).TryGetNumber(out double life) ||
            !FunctionRegistry.ToScalar(args[3], ctx).TryGetNumber(out double period))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        double factor = args.Count >= 5 && FunctionRegistry.ToScalar(args[4], ctx).TryGetNumber(out double f) ? f : 2.0;
        double book = cost;
        double dep = 0;
        for (int p = 1; p <= (int)period; p++)
        {
            dep = Math.Min(book - salvage, book * (factor / life));
            book -= dep;
        }

        return FormulaValue.FromNumber(Math.Max(0, dep));
    }

    private static FormulaValue EvalEffect(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2 || !FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double nom) ||
            !FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double npery))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        int n = (int)npery;
        return FormulaValue.FromNumber(Math.Pow(1 + nom / n, n) - 1);
    }

    private static FormulaValue EvalNominal(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2 || !FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double eff) ||
            !FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double npery))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        int n = (int)npery;
        return FormulaValue.FromNumber(n * (Math.Pow(1 + eff, 1.0 / n) - 1));
    }

    private static FormulaValue EvalCumIpmt(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 6) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double rate) ||
            !FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double nper) ||
            !FunctionRegistry.ToScalar(args[2], ctx).TryGetNumber(out double pv) ||
            !FunctionRegistry.ToScalar(args[3], ctx).TryGetNumber(out double start) ||
            !FunctionRegistry.ToScalar(args[4], ctx).TryGetNumber(out double end) ||
            !FunctionRegistry.ToScalar(args[5], ctx).TryGetNumber(out double type))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        double total = 0;
        for (int p = (int)start; p <= (int)end; p++) total += ComputeIpmt(rate, p, nper, pv, 0, (int)type);
        return FormulaValue.FromNumber(total);
    }

    private static FormulaValue EvalCumPrinc(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 6) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double rate) ||
            !FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double nper) ||
            !FunctionRegistry.ToScalar(args[2], ctx).TryGetNumber(out double pv) ||
            !FunctionRegistry.ToScalar(args[3], ctx).TryGetNumber(out double start) ||
            !FunctionRegistry.ToScalar(args[4], ctx).TryGetNumber(out double end) ||
            !FunctionRegistry.ToScalar(args[5], ctx).TryGetNumber(out double type))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        double pmt = ComputePmt(rate, nper, pv, 0, (int)type);
        double total = 0;
        for (int p = (int)start; p <= (int)end; p++) total += (pmt - ComputeIpmt(rate, p, nper, pv, 0, (int)type));
        return FormulaValue.FromNumber(total);
    }

    private static FormulaValue EvalPDuration(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 3 || !FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double rate) ||
            !FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double pv) ||
            !FunctionRegistry.ToScalar(args[2], ctx).TryGetNumber(out double fv))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        return FormulaValue.FromNumber((Math.Log(fv) - Math.Log(pv)) / Math.Log(1 + rate));
    }

    private static FormulaValue EvalRri(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 3 || !FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double nper) ||
            !FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double pv) ||
            !FunctionRegistry.ToScalar(args[2], ctx).TryGetNumber(out double fv))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        return FormulaValue.FromNumber(Math.Pow(fv / pv, 1.0 / nper) - 1);
    }

    private static FormulaValue EvalDbFunc(List<FormulaValue> args, FormulaContext ctx, string op)
    {
        if (args.Count < 3) return FormulaValue.FromError(FormulaErrorKind.Value);
        var db = FunctionRegistry.ToArray(args[0], ctx);
        var fieldArg = FunctionRegistry.ToScalar(args[1], ctx);
        var critArr = FunctionRegistry.ToArray(args[2], ctx);

        int dbRows = db.GetLength(0), dbCols = db.GetLength(1);
        if (dbRows < 2 || critArr.GetLength(0) < 2) return FormulaValue.FromError(FormulaErrorKind.Value);

        int targetCol = -1;
        if (fieldArg.Kind == FormulaValueKind.Number)
        {
            targetCol = (int)fieldArg.NumberValue - 1;
        }
        else
        {
            string fieldName = fieldArg.AsString();
            for (int c = 0; c < dbCols; c++)
            {
                if (db[0, c].AsString().Equals(fieldName, StringComparison.OrdinalIgnoreCase))
                {
                    targetCol = c;
                    break;
                }
            }
        }

        if (targetCol < 0 || targetCol >= dbCols) return FormulaValue.FromError(FormulaErrorKind.Value);

        var matched = new List<FormulaValue>();
        for (int r = 1; r < dbRows; r++)
        {
            bool rowMatchesAnyCritRow = false;
            for (int cr = 1; cr < critArr.GetLength(0); cr++)
            {
                bool allColsMatch = true;
                for (int cc = 0; cc < critArr.GetLength(1); cc++)
                {
                    if (critArr[cr, cc].Kind == FormulaValueKind.Blank) continue;
                    string colHeader = critArr[0, cc].AsString();
                    int dbColIdx = -1;
                    for (int dc = 0; dc < dbCols; dc++)
                    {
                        if (db[0, dc].AsString().Equals(colHeader, StringComparison.OrdinalIgnoreCase)) { dbColIdx = dc; break; }
                    }

                    if (dbColIdx < 0 || !FormulaValue.CheckCriteria(db[r, dbColIdx], critArr[cr, cc]))
                    {
                        allColsMatch = false;
                        break;
                    }
                }

                if (allColsMatch) { rowMatchesAnyCritRow = true; break; }
            }

            if (rowMatchesAnyCritRow) matched.Add(db[r, targetCol]);
        }

        if (op == "GET")
        {
            if (matched.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
            if (matched.Count > 1) return FormulaValue.FromError(FormulaErrorKind.Num);
            return matched[0];
        }

        var arr = new FormulaValue[Math.Max(1, matched.Count), 1];
        for (int i = 0; i < matched.Count; i++) arr[i, 0] = matched[i];
        if (matched.Count == 0 && (op == "COUNT" || op == "COUNTA" || op == "SUM")) return FormulaValue.FromNumber(0);
        return FunctionRegistry.InvokeByName(op, new List<FormulaValue> { FormulaValue.FromArray(arr) }, ctx);
    }

    private static FormulaValue ConvertRadix(List<FormulaValue> args, FormulaContext ctx, int fromBase, int toBase)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        string raw = FunctionRegistry.ToScalar(args[0], ctx).AsString().Trim();
        int places = args.Count >= 2 && FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double p) ? (int)p : 0;

        try
        {
            long val = Convert.ToInt64(raw, fromBase);
            if (toBase == 10) return FormulaValue.FromNumber(val);
            string converted = Convert.ToString(val, toBase).ToUpperInvariant();
            if (places > 0 && converted.Length < places) converted = converted.PadLeft(places, '0');
            return FormulaValue.FromText(converted);
        }
        catch
        {
            return FormulaValue.FromError(FormulaErrorKind.Num);
        }
    }

    private static FormulaValue EvalBitOp(List<FormulaValue> args, FormulaContext ctx, int mode)
    {
        if (args.Count < 2 || !FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double aD) ||
            !FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double bD))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        long a = (long)aD, b = (long)bD;
        if (a < 0 || b < 0) return FormulaValue.FromError(FormulaErrorKind.Num);
        return FormulaValue.FromNumber(mode switch { 0 => a & b, 1 => a | b, _ => a ^ b });
    }

    private static FormulaValue EvalBitShift(List<FormulaValue> args, FormulaContext ctx, bool left)
    {
        if (args.Count < 2 || !FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double aD) ||
            !FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double sD))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        long a = (long)aD;
        int s = (int)sD;
        if (a < 0) return FormulaValue.FromError(FormulaErrorKind.Num);
        return FormulaValue.FromNumber(left ? (s >= 0 ? a << s : a >> -s) : (s >= 0 ? a >> s : a << -s));
    }

    private static FormulaValue EvalConvert(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 3 || !FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double num))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        string fromU = FunctionRegistry.ToScalar(args[1], ctx).AsString();
        string toU = FunctionRegistry.ToScalar(args[2], ctx).AsString();

        var lengthToMeter = new Dictionary<string, double>
        {
            ["m"] = 1.0, ["km"] = 1000.0, ["cm"] = 0.01, ["mm"] = 0.001,
            ["in"] = 0.0254, ["ft"] = 0.3048, ["yd"] = 0.9144, ["mi"] = 1609.344
        };
        var massToKg = new Dictionary<string, double>
        {
            ["kg"] = 1.0, ["g"] = 0.001, ["mg"] = 1e-6, ["lbm"] = 0.45359237, ["ozm"] = 0.028349523125
        };
        var timeToSec = new Dictionary<string, double>
        {
            ["sec"] = 1.0, ["mn"] = 60.0, ["hr"] = 3600.0, ["day"] = 86400.0, ["yr"] = 31557600.0
        };

        if (lengthToMeter.TryGetValue(fromU, out double fm) && lengthToMeter.TryGetValue(toU, out double tm))
            return FormulaValue.FromNumber(num * fm / tm);
        if (massToKg.TryGetValue(fromU, out double fk) && massToKg.TryGetValue(toU, out double tk))
            return FormulaValue.FromNumber(num * fk / tk);
        if (timeToSec.TryGetValue(fromU, out double fs) && timeToSec.TryGetValue(toU, out double ts))
            return FormulaValue.FromNumber(num * fs / ts);

        if ((fromU == "C" || fromU == "F" || fromU == "K") && (toU == "C" || toU == "F" || toU == "K"))
        {
            double c = fromU switch { "F" => (num - 32) * 5.0 / 9.0, "K" => num - 273.15, _ => num };
            double res = toU switch { "F" => c * 9.0 / 5.0 + 32, "K" => c + 273.15, _ => c };
            return FormulaValue.FromNumber(res);
        }

        return FormulaValue.FromError(FormulaErrorKind.NA);
    }

    private static FormulaValue EvalDelta(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 1 || !FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double n1)) return FormulaValue.FromError(FormulaErrorKind.Value);
        double n2 = args.Count >= 2 && FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double v) ? v : 0.0;
        return FormulaValue.FromNumber(Math.Abs(n1 - n2) < 1e-12 ? 1 : 0);
    }

    private static FormulaValue EvalGeStep(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 1 || !FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double n)) return FormulaValue.FromError(FormulaErrorKind.Value);
        double step = args.Count >= 2 && FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double s) ? s : 0.0;
        return FormulaValue.FromNumber(n >= step ? 1 : 0);
    }

    private static double ErfApprox(double x)
    {
        int sign = x < 0 ? -1 : 1;
        x = Math.Abs(x);
        double t = 1.0 / (1.0 + 0.3275911 * x);
        double y = 1.0 - (((((1.061405429 * t - 1.453152027) * t + 1.421413741) * t - 0.284496736) * t + 0.254829592) * t * Math.Exp(-x * x));
        return sign * y;
    }

    private static FormulaValue EvalErf(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 1 || !FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double lo)) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (args.Count >= 2 && FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double hi))
        {
            return FormulaValue.FromNumber(ErfApprox(hi) - ErfApprox(lo));
        }

        return FormulaValue.FromNumber(ErfApprox(lo));
    }

    private static FormulaValue EvalErfc(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 1 || !FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double x)) return FormulaValue.FromError(FormulaErrorKind.Value);
        return FormulaValue.FromNumber(1.0 - ErfApprox(x));
    }

    private static bool TryParseComplex(string s, out Complex c)
    {
        s = s.Replace(" ", string.Empty);
        if (string.IsNullOrEmpty(s)) { c = Complex.Zero; return false; }
        if (double.TryParse(s, out double realOnly)) { c = new Complex(realOnly, 0); return true; }
        char unit = s[^1];
        if (unit != 'i' && unit != 'j') { c = Complex.Zero; return false; }
        string body = s.Substring(0, s.Length - 1);
        if (string.IsNullOrEmpty(body) || body == "+") { c = new Complex(0, 1); return true; }
        if (body == "-") { c = new Complex(0, -1); return true; }

        int splitIdx = -1;
        for (int i = body.Length - 1; i > 0; i--)
        {
            if ((body[i] == '+' || body[i] == '-') && body[i - 1] != 'e' && body[i - 1] != 'E')
            {
                splitIdx = i;
                break;
            }
        }

        if (splitIdx < 0)
        {
            if (double.TryParse(body, out double im))
            {
                c = new Complex(0, im);
                return true;
            }

            c = Complex.Zero;
            return false;
        }

        if (double.TryParse(body.Substring(0, splitIdx), out double re))
        {
            string imPart = body.Substring(splitIdx);
            double im = imPart == "+" ? 1 : (imPart == "-" ? -1 : (double.TryParse(imPart, out double v) ? v : 0));
            c = new Complex(re, im);
            return true;
        }

        c = Complex.Zero;
        return false;
    }

    private static string FormatComplex(Complex c)
    {
        if (Math.Abs(c.Imaginary) < 1e-12) return FormulaValue.FormatNumberRaw(c.Real);
        if (Math.Abs(c.Real) < 1e-12) return $"{FormulaValue.FormatNumberRaw(c.Imaginary)}i";
        string sign = c.Imaginary >= 0 ? "+" : "";
        return $"{FormulaValue.FormatNumberRaw(c.Real)}{sign}{FormulaValue.FormatNumberRaw(c.Imaginary)}i";
    }

    private static FormulaValue EvalComplex(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2 || !FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double re) ||
            !FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double im))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        string suffix = args.Count >= 3 ? FunctionRegistry.ToScalar(args[2], ctx).AsString() : "i";
        string res = FormatComplex(new Complex(re, im));
        return FormulaValue.FromText(suffix == "j" ? res.Replace("i", "j") : res);
    }

    private static FormulaValue EvalImAbs(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0 || !TryParseComplex(FunctionRegistry.ToScalar(args[0], ctx).AsString(), out var c)) return FormulaValue.FromError(FormulaErrorKind.Num);
        return FormulaValue.FromNumber(c.Magnitude);
    }

    private static FormulaValue EvalImaginary(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0 || !TryParseComplex(FunctionRegistry.ToScalar(args[0], ctx).AsString(), out var c)) return FormulaValue.FromError(FormulaErrorKind.Num);
        return FormulaValue.FromNumber(c.Imaginary);
    }

    private static FormulaValue EvalImReal(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0 || !TryParseComplex(FunctionRegistry.ToScalar(args[0], ctx).AsString(), out var c)) return FormulaValue.FromError(FormulaErrorKind.Num);
        return FormulaValue.FromNumber(c.Real);
    }

    private static FormulaValue EvalImArith(List<FormulaValue> args, FormulaContext ctx, char op)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!TryParseComplex(FunctionRegistry.ToScalar(args[0], ctx).AsString(), out var res)) return FormulaValue.FromError(FormulaErrorKind.Num);
        for (int i = 1; i < args.Count; i++)
        {
            if (!TryParseComplex(FunctionRegistry.ToScalar(args[i], ctx).AsString(), out var next)) return FormulaValue.FromError(FormulaErrorKind.Num);
            res = op switch
            {
                '+' => res + next,
                '-' => res - next,
                '*' => res * next,
                _ => res / next
            };
        }

        return FormulaValue.FromText(FormatComplex(res));
    }
}

using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using KanoAyuOffice.Core.Common;

namespace KanoAyuOffice.Core.Excel.Formula.Functions;

public static class TextFunctions
{
    public static void RegisterAll()
    {
        FunctionRegistry.Register("CONCAT", EvalConcat);
        FunctionRegistry.Register("CONCATENATE", EvalConcat);
        FunctionRegistry.Register("TEXTJOIN", EvalTextJoin);
        FunctionRegistry.Register("LEFT", EvalLeft);
        FunctionRegistry.Register("LEFTB", EvalLeft);
        FunctionRegistry.Register("RIGHT", EvalRight);
        FunctionRegistry.Register("RIGHTB", EvalRight);
        FunctionRegistry.Register("MID", EvalMid);
        FunctionRegistry.Register("MIDB", EvalMid);
        FunctionRegistry.Register("LEN", EvalLen);
        FunctionRegistry.Register("LENB", EvalLenB);
        FunctionRegistry.Register("FIND", (a, c) => EvalFindSearch(a, c, StringComparison.Ordinal));
        FunctionRegistry.Register("FINDB", (a, c) => EvalFindSearch(a, c, StringComparison.Ordinal));
        FunctionRegistry.Register("SEARCH", (a, c) => EvalFindSearch(a, c, StringComparison.OrdinalIgnoreCase));
        FunctionRegistry.Register("SEARCHB", (a, c) => EvalFindSearch(a, c, StringComparison.OrdinalIgnoreCase));
        FunctionRegistry.Register("SUBSTITUTE", EvalSubstitute);
        FunctionRegistry.Register("REPLACE", EvalReplace);
        FunctionRegistry.Register("REPLACEB", EvalReplace);
        FunctionRegistry.Register("TRIM", EvalTrim);
        FunctionRegistry.Register("CLEAN", EvalClean);
        FunctionRegistry.Register("UPPER", (a, c) => TransformText(a, c, s => s.ToUpper()));
        FunctionRegistry.Register("LOWER", (a, c) => TransformText(a, c, s => s.ToLower()));
        FunctionRegistry.Register("PROPER", EvalProper);
        FunctionRegistry.Register("EXACT", EvalExact);
        FunctionRegistry.Register("REPT", EvalRept);
        FunctionRegistry.Register("TEXT", EvalText);
        FunctionRegistry.Register("VALUE", EvalValue);
        FunctionRegistry.Register("NUMBERVALUE", EvalNumberValue);
        FunctionRegistry.Register("FIXED", EvalFixed);
        FunctionRegistry.Register("DOLLAR", (a, c) => EvalCurrencyText(a, c, "$"));
        FunctionRegistry.Register("YEN", (a, c) => EvalCurrencyText(a, c, "¥"));
        FunctionRegistry.Register("CHAR", EvalChar);
        FunctionRegistry.Register("UNICHAR", EvalUnichar);
        FunctionRegistry.Register("CODE", EvalCode);
        FunctionRegistry.Register("UNICODE", EvalUnicode);
        FunctionRegistry.Register("T", EvalT);
        FunctionRegistry.Register("ASC", EvalAsc);
        FunctionRegistry.Register("JIS", EvalJis);
        FunctionRegistry.Register("PHONETIC", EvalT);
        FunctionRegistry.Register("ENCODEURL", EvalEncodeUrl);
        FunctionRegistry.Register("VALUETOTEXT", EvalValueToText);
        FunctionRegistry.Register("ARRAYTOTEXT", EvalArrayToText);
    }

    private static FormulaValue TransformText(List<FormulaValue> args, FormulaContext ctx, Func<string, string> fn)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        var s = FunctionRegistry.ToScalar(args[0], ctx);
        if (s.Kind == FormulaValueKind.Error) return s;
        return FormulaValue.FromText(fn(s.AsString()));
    }

    private static FormulaValue EvalConcat(List<FormulaValue> args, FormulaContext ctx)
    {
        var sb = new StringBuilder();
        foreach (var item in FunctionRegistry.FlattenValues(args, ctx))
        {
            if (item.Kind == FormulaValueKind.Error) return item;
            sb.Append(item.AsString());
        }

        return FormulaValue.FromText(sb.ToString());
    }

    private static FormulaValue EvalTextJoin(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 3) return FormulaValue.FromError(FormulaErrorKind.Value);
        string delim = FunctionRegistry.ToScalar(args[0], ctx).AsString();
        if (!FunctionRegistry.ToScalar(args[1], ctx).TryGetBool(out bool ignoreEmpty)) ignoreEmpty = true;

        var items = new List<string>();
        foreach (var item in FunctionRegistry.FlattenValues(args.Skip(2), ctx))
        {
            if (item.Kind == FormulaValueKind.Error) return item;
            string s = item.AsString();
            if (ignoreEmpty && string.IsNullOrEmpty(s)) continue;
            items.Add(s);
        }

        return FormulaValue.FromText(string.Join(delim, items));
    }

    private static FormulaValue EvalLeft(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        string text = FunctionRegistry.ToScalar(args[0], ctx).AsString();
        int len = args.Count >= 2 && FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double n) ? (int)n : 1;
        if (len < 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        return FormulaValue.FromText(len >= text.Length ? text : text.Substring(0, len));
    }

    private static FormulaValue EvalRight(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        string text = FunctionRegistry.ToScalar(args[0], ctx).AsString();
        int len = args.Count >= 2 && FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double n) ? (int)n : 1;
        if (len < 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        return FormulaValue.FromText(len >= text.Length ? text : text.Substring(text.Length - len));
    }

    private static FormulaValue EvalMid(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 3) return FormulaValue.FromError(FormulaErrorKind.Value);
        string text = FunctionRegistry.ToScalar(args[0], ctx).AsString();
        if (!FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double stD) ||
            !FunctionRegistry.ToScalar(args[2], ctx).TryGetNumber(out double lenD))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        int start = (int)stD - 1;
        int len = (int)lenD;
        if (start < 0 || len < 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (start >= text.Length || len == 0) return FormulaValue.FromText(string.Empty);
        int actualLen = Math.Min(len, text.Length - start);
        return FormulaValue.FromText(text.Substring(start, actualLen));
    }

    private static FormulaValue EvalLen(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        return FormulaValue.FromNumber(FunctionRegistry.ToScalar(args[0], ctx).AsString().Length);
    }

    private static FormulaValue EvalLenB(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        string s = FunctionRegistry.ToScalar(args[0], ctx).AsString();
        return FormulaValue.FromNumber(EncodingInit.GetCp932().GetByteCount(s));
    }

    private static FormulaValue EvalFindSearch(List<FormulaValue> args, FormulaContext ctx, StringComparison cmp)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        string findText = FunctionRegistry.ToScalar(args[0], ctx).AsString();
        string withinText = FunctionRegistry.ToScalar(args[1], ctx).AsString();
        int start = args.Count >= 3 && FunctionRegistry.ToScalar(args[2], ctx).TryGetNumber(out double stD) ? (int)stD - 1 : 0;

        if (start < 0 || start > withinText.Length) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (cmp == StringComparison.OrdinalIgnoreCase && (findText.Contains('*') || findText.Contains('?')))
        {
            string rxPattern = FormulaValue.WildcardToRegex(findText).Trim('^', '$');
            var m = Regex.Match(withinText.Substring(start), rxPattern, RegexOptions.IgnoreCase);
            return m.Success ? FormulaValue.FromNumber(start + m.Index + 1) : FormulaValue.FromError(FormulaErrorKind.Value);
        }

        int idx = withinText.IndexOf(findText, start, cmp);
        return idx >= 0 ? FormulaValue.FromNumber(idx + 1) : FormulaValue.FromError(FormulaErrorKind.Value);
    }

    private static FormulaValue EvalSubstitute(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 3) return FormulaValue.FromError(FormulaErrorKind.Value);
        string text = FunctionRegistry.ToScalar(args[0], ctx).AsString();
        string oldText = FunctionRegistry.ToScalar(args[1], ctx).AsString();
        string newText = FunctionRegistry.ToScalar(args[2], ctx).AsString();
        if (string.IsNullOrEmpty(oldText)) return FormulaValue.FromText(text);

        if (args.Count >= 4 && FunctionRegistry.ToScalar(args[3], ctx).TryGetNumber(out double instD))
        {
            int instanceNum = (int)instD;
            if (instanceNum <= 0) return FormulaValue.FromError(FormulaErrorKind.Value);
            int count = 0;
            int idx = 0;
            while (idx <= text.Length - oldText.Length)
            {
                int found = text.IndexOf(oldText, idx, StringComparison.Ordinal);
                if (found < 0) break;
                count++;
                if (count == instanceNum)
                {
                    return FormulaValue.FromText(text.Substring(0, found) + newText + text.Substring(found + oldText.Length));
                }

                idx = found + oldText.Length;
            }

            return FormulaValue.FromText(text);
        }

        return FormulaValue.FromText(text.Replace(oldText, newText, StringComparison.Ordinal));
    }

    private static FormulaValue EvalReplace(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 4) return FormulaValue.FromError(FormulaErrorKind.Value);
        string oldText = FunctionRegistry.ToScalar(args[0], ctx).AsString();
        if (!FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double stD) ||
            !FunctionRegistry.ToScalar(args[2], ctx).TryGetNumber(out double numD))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        string newText = FunctionRegistry.ToScalar(args[3], ctx).AsString();
        int start = (int)stD - 1;
        int len = (int)numD;
        if (start < 0 || len < 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (start >= oldText.Length) return FormulaValue.FromText(oldText + newText);
        int removeLen = Math.Min(len, oldText.Length - start);
        return FormulaValue.FromText(oldText.Remove(start, removeLen).Insert(start, newText));
    }

    private static FormulaValue EvalTrim(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        string text = FunctionRegistry.ToScalar(args[0], ctx).AsString();
        return FormulaValue.FromText(Regex.Replace(text.Trim(), @"\s+", " "));
    }

    private static FormulaValue EvalClean(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        string text = FunctionRegistry.ToScalar(args[0], ctx).AsString();
        var sb = new StringBuilder(text.Length);
        foreach (char c in text)
        {
            if (c >= 32) sb.Append(c);
        }

        return FormulaValue.FromText(sb.ToString());
    }

    private static FormulaValue EvalProper(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        string text = FunctionRegistry.ToScalar(args[0], ctx).AsString();
        return FormulaValue.FromText(CultureInfo.InvariantCulture.TextInfo.ToTitleCase(text.ToLowerInvariant()));
    }

    private static FormulaValue EvalExact(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        string a = FunctionRegistry.ToScalar(args[0], ctx).AsString();
        string b = FunctionRegistry.ToScalar(args[1], ctx).AsString();
        return FormulaValue.FromBool(string.Equals(a, b, StringComparison.Ordinal));
    }

    private static FormulaValue EvalRept(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        string text = FunctionRegistry.ToScalar(args[0], ctx).AsString();
        if (!FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double nD)) return FormulaValue.FromError(FormulaErrorKind.Value);
        int count = (int)nD;
        if (count < 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (count == 0) return FormulaValue.FromText(string.Empty);
        var sb = new StringBuilder(text.Length * Math.Min(count, 4096));
        for (int i = 0; i < count; i++) sb.Append(text);
        return FormulaValue.FromText(sb.ToString());
    }

    private static FormulaValue EvalText(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        var val = FunctionRegistry.ToScalar(args[0], ctx);
        string fmt = FunctionRegistry.ToScalar(args[1], ctx).AsString();
        return FormulaValue.FromText(CellFormatter.FormatValue(val.AsString(), fmt));
    }

    private static FormulaValue EvalValue(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        var s = FunctionRegistry.ToScalar(args[0], ctx);
        if (s.TryGetNumber(out double d)) return FormulaValue.FromNumber(d);
        return FormulaValue.FromError(FormulaErrorKind.Value);
    }

    private static FormulaValue EvalNumberValue(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        string text = FunctionRegistry.ToScalar(args[0], ctx).AsString().Replace(" ", string.Empty);
        string dec = args.Count >= 2 ? FunctionRegistry.ToScalar(args[1], ctx).AsString() : ".";
        string grp = args.Count >= 3 ? FunctionRegistry.ToScalar(args[2], ctx).AsString() : ",";
        if (!string.IsNullOrEmpty(grp)) text = text.Replace(grp, string.Empty);
        if (!string.IsNullOrEmpty(dec) && dec != ".") text = text.Replace(dec, ".");
        bool pct = text.EndsWith('%');
        if (pct) text = text.TrimEnd('%');
        if (double.TryParse(text, NumberStyles.Any, CultureInfo.InvariantCulture, out double d))
        {
            return FormulaValue.FromNumber(pct ? d / 100.0 : d);
        }

        return FormulaValue.FromError(FormulaErrorKind.Value);
    }

    private static FormulaValue EvalFixed(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double num)) return FormulaValue.FromError(FormulaErrorKind.Value);
        int dec = args.Count >= 2 && FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double d) ? (int)d : 2;
        bool noCommas = args.Count >= 3 && FunctionRegistry.ToScalar(args[2], ctx).TryGetBool(out bool nc) && nc;
        double rounded = Math.Round(num, Math.Max(0, dec), MidpointRounding.AwayFromZero);
        return FormulaValue.FromText(rounded.ToString(noCommas ? $"F{Math.Max(0, dec)}" : $"N{Math.Max(0, dec)}", CultureInfo.InvariantCulture));
    }

    private static FormulaValue EvalCurrencyText(List<FormulaValue> args, FormulaContext ctx, string sym)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double num)) return FormulaValue.FromError(FormulaErrorKind.Value);
        int dec = args.Count >= 2 && FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double d) ? (int)d : (sym == "¥" ? 0 : 2);
        return FormulaValue.FromText($"{sym}{Math.Round(num, Math.Max(0, dec), MidpointRounding.AwayFromZero).ToString($"N{Math.Max(0, dec)}", CultureInfo.InvariantCulture)}");
    }

    private static FormulaValue EvalChar(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0 || !FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double d)) return FormulaValue.FromError(FormulaErrorKind.Value);
        int code = (int)d;
        if (code < 1 || code > 255) return FormulaValue.FromError(FormulaErrorKind.Value);
        return FormulaValue.FromText(((char)code).ToString());
    }

    private static FormulaValue EvalUnichar(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0 || !FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double d)) return FormulaValue.FromError(FormulaErrorKind.Value);
        int code = (int)d;
        if (code <= 0 || code > 0x10FFFF) return FormulaValue.FromError(FormulaErrorKind.Value);
        return FormulaValue.FromText(char.ConvertFromUtf32(code));
    }

    private static FormulaValue EvalCode(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        string s = FunctionRegistry.ToScalar(args[0], ctx).AsString();
        if (string.IsNullOrEmpty(s)) return FormulaValue.FromError(FormulaErrorKind.Value);
        return FormulaValue.FromNumber((int)s[0]);
    }

    private static FormulaValue EvalUnicode(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        string s = FunctionRegistry.ToScalar(args[0], ctx).AsString();
        if (string.IsNullOrEmpty(s)) return FormulaValue.FromError(FormulaErrorKind.Value);
        return FormulaValue.FromNumber(char.ConvertToUtf32(s, 0));
    }

    private static FormulaValue EvalT(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromText(string.Empty);
        var s = FunctionRegistry.ToScalar(args[0], ctx);
        return s.Kind == FormulaValueKind.Text ? s : (s.Kind == FormulaValueKind.Error ? s : FormulaValue.FromText(string.Empty));
    }

    private static FormulaValue EvalAsc(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        string text = FunctionRegistry.ToScalar(args[0], ctx).AsString();
        return FormulaValue.FromText(text.Normalize(NormalizationForm.FormKC));
    }

    private static FormulaValue EvalJis(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        string text = FunctionRegistry.ToScalar(args[0], ctx).AsString();
        var sb = new StringBuilder(text.Length);
        foreach (char c in text)
        {
            if (c >= '!' && c <= '~') sb.Append((char)(c - '!' + '！'));
            else if (c == ' ') sb.Append('　');
            else sb.Append(c);
        }

        return FormulaValue.FromText(sb.ToString());
    }

    private static FormulaValue EvalEncodeUrl(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        string text = FunctionRegistry.ToScalar(args[0], ctx).AsString();
        return FormulaValue.FromText(Uri.EscapeDataString(text));
    }

    private static FormulaValue EvalValueToText(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        var val = FunctionRegistry.ToScalar(args[0], ctx);
        int format = args.Count >= 2 && FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double f) ? (int)f : 0;
        if (format == 1 && val.Kind == FormulaValueKind.Text)
        {
            return FormulaValue.FromText($"\"{val.TextValue.Replace("\"", "\"\"")}\"");
        }

        return FormulaValue.FromText(val.ToResultString());
    }

    private static FormulaValue EvalArrayToText(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        var arr = FunctionRegistry.ToArray(args[0], ctx);
        int format = args.Count >= 2 && FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double f) ? (int)f : 0;
        int rows = arr.GetLength(0);
        int cols = arr.GetLength(1);

        if (format == 0)
        {
            var items = new List<string>();
            for (int r = 0; r < rows; r++)
            {
                for (int c = 0; c < cols; c++) items.Add(arr[r, c].ToResultString());
            }

            return FormulaValue.FromText(string.Join(", ", items));
        }

        var rowStrings = new List<string>();
        for (int r = 0; r < rows; r++)
        {
            var colStrings = new List<string>();
            for (int c = 0; c < cols; c++)
            {
                var item = arr[r, c];
                colStrings.Add(item.Kind == FormulaValueKind.Text ? $"\"{item.TextValue}\"" : item.ToResultString());
            }

            rowStrings.Add(string.Join(",", colStrings));
        }

        return FormulaValue.FromText("{" + string.Join(";", rowStrings) + "}");
    }
}

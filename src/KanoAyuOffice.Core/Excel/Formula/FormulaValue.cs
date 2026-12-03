using System.Globalization;
using System.Text.RegularExpressions;

namespace KanoAyuOffice.Core.Excel.Formula;

public enum FormulaValueKind
{
    Blank,
    Number,
    Text,
    Bool,
    Error,
    Array,
    RangeRef,
    Lambda
}

public enum FormulaDisplayHint
{
    None,
    Date,
    Time,
    DateTime,
    Currency,
    Percent
}

public enum FormulaErrorKind
{
    None,
    Div0,
    NA,
    Name,
    Null,
    Num,
    Ref,
    Value,
    Calc,
    Spill
}

public readonly record struct FormulaRangeAddress(
    string? SheetName,
    string? EndSheetName,
    int StartRow,
    int StartCol,
    int EndRow,
    int EndCol)
{
    public bool IsSingleCell => StartRow == EndRow && StartCol == EndCol && string.IsNullOrEmpty(EndSheetName);
}

public sealed record FormulaLambdaData(
    List<string> Parameters,
    FormulaExpr Body,
    Dictionary<string, FormulaValue> CapturedScope);

public sealed class FormulaValue
{
    public FormulaValueKind Kind { get; init; }
    public FormulaDisplayHint DisplayHint { get; init; } = FormulaDisplayHint.None;
    public double NumberValue { get; init; }
    public string TextValue { get; init; } = string.Empty;
    public bool BoolValue { get; init; }
    public FormulaErrorKind ErrorKind { get; init; } = FormulaErrorKind.None;
    public FormulaValue[,]? ArrayValue { get; init; }
    public FormulaRangeAddress RangeValue { get; init; }
    public FormulaLambdaData? LambdaValue { get; init; }
    public bool IsOmitted { get; init; }

    public static readonly FormulaValue Blank = new() { Kind = FormulaValueKind.Blank };
    public static readonly FormulaValue Omitted = new() { Kind = FormulaValueKind.Blank, IsOmitted = true };
    public static readonly FormulaValue True = new() { Kind = FormulaValueKind.Bool, BoolValue = true };
    public static readonly FormulaValue False = new() { Kind = FormulaValueKind.Bool, BoolValue = false };

    public static FormulaValue FromNumber(double value, FormulaDisplayHint hint = FormulaDisplayHint.None)
    {
        if (double.IsNaN(value) || double.IsInfinity(value))
        {
            return FromError(FormulaErrorKind.Num);
        }

        return new FormulaValue
        {
            Kind = FormulaValueKind.Number,
            NumberValue = value,
            DisplayHint = hint
        };
    }

    public static FormulaValue FromText(string? value)
    {
        return new FormulaValue
        {
            Kind = FormulaValueKind.Text,
            TextValue = value ?? string.Empty
        };
    }

    public static FormulaValue FromBool(bool value) => value ? True : False;

    public static FormulaValue FromError(FormulaErrorKind kind)
    {
        return new FormulaValue
        {
            Kind = FormulaValueKind.Error,
            ErrorKind = kind
        };
    }

    public static FormulaValue FromArray(FormulaValue[,] items)
    {
        return new FormulaValue
        {
            Kind = FormulaValueKind.Array,
            ArrayValue = items
        };
    }

    public static FormulaValue FromRange(FormulaRangeAddress range)
    {
        return new FormulaValue
        {
            Kind = FormulaValueKind.RangeRef,
            RangeValue = range
        };
    }

    public static FormulaValue FromLambda(FormulaLambdaData lambda)
    {
        return new FormulaValue
        {
            Kind = FormulaValueKind.Lambda,
            LambdaValue = lambda
        };
    }

    public static FormulaValue FromErrorString(string text)
    {
        return text.ToUpperInvariant() switch
        {
            "#DIV/0!" => FromError(FormulaErrorKind.Div0),
            "#N/A" => FromError(FormulaErrorKind.NA),
            "#NAME?" => FromError(FormulaErrorKind.Name),
            "#NULL!" => FromError(FormulaErrorKind.Null),
            "#NUM!" => FromError(FormulaErrorKind.Num),
            "#REF!" => FromError(FormulaErrorKind.Ref),
            "#VALUE!" => FromError(FormulaErrorKind.Value),
            "#CALC!" => FromError(FormulaErrorKind.Calc),
            "#SPILL!" => FromError(FormulaErrorKind.Spill),
            _ => FromError(FormulaErrorKind.Value)
        };
    }

    public static string ErrorToString(FormulaErrorKind kind)
    {
        return kind switch
        {
            FormulaErrorKind.Div0 => "#DIV/0!",
            FormulaErrorKind.NA => "#N/A",
            FormulaErrorKind.Name => "#NAME?",
            FormulaErrorKind.Null => "#NULL!",
            FormulaErrorKind.Num => "#NUM!",
            FormulaErrorKind.Ref => "#REF!",
            FormulaErrorKind.Value => "#VALUE!",
            FormulaErrorKind.Calc => "#CALC!",
            FormulaErrorKind.Spill => "#SPILL!",
            _ => "#VALUE!"
        };
    }

    public bool TryGetNumber(out double num)
    {
        switch (Kind)
        {
            case FormulaValueKind.Number:
                num = NumberValue;
                return true;
            case FormulaValueKind.Bool:
                num = BoolValue ? 1.0 : 0.0;
                return true;
            case FormulaValueKind.Blank:
                num = 0.0;
                return true;
            case FormulaValueKind.Text:
                if (string.IsNullOrWhiteSpace(TextValue))
                {
                    num = 0.0;
                    return false;
                }

                if (double.TryParse(TextValue, NumberStyles.Any, CultureInfo.InvariantCulture, out num))
                {
                    return true;
                }

                if (DateTime.TryParse(TextValue, CultureInfo.InvariantCulture, DateTimeStyles.None, out var dt) ||
                    DateTime.TryParse(TextValue, CultureInfo.CurrentCulture, DateTimeStyles.None, out dt))
                {
                    num = DateTimeToSerial(dt);
                    return true;
                }

                return false;
            default:
                num = 0.0;
                return false;
        }
    }

    public bool TryGetBool(out bool b)
    {
        switch (Kind)
        {
            case FormulaValueKind.Bool:
                b = BoolValue;
                return true;
            case FormulaValueKind.Number:
                b = Math.Abs(NumberValue) > 1e-12;
                return true;
            case FormulaValueKind.Blank:
                b = false;
                return true;
            case FormulaValueKind.Text:
                if (TextValue.Equals("TRUE", StringComparison.OrdinalIgnoreCase))
                {
                    b = true;
                    return true;
                }

                if (TextValue.Equals("FALSE", StringComparison.OrdinalIgnoreCase))
                {
                    b = false;
                    return true;
                }

                b = false;
                return false;
            default:
                b = false;
                return false;
        }
    }

    public string AsString()
    {
        return Kind switch
        {
            FormulaValueKind.Blank => string.Empty,
            FormulaValueKind.Number => FormatNumberRaw(NumberValue),
            FormulaValueKind.Text => TextValue,
            FormulaValueKind.Bool => BoolValue ? "TRUE" : "FALSE",
            FormulaValueKind.Error => ErrorToString(ErrorKind),
            FormulaValueKind.Lambda => "#CALC!",
            _ => string.Empty
        };
    }

    public string ToResultString()
    {
        if (Kind == FormulaValueKind.Array && ArrayValue != null)
        {
            if (ArrayValue.GetLength(0) > 0 && ArrayValue.GetLength(1) > 0)
            {
                return ArrayValue[0, 0].ToResultString();
            }

            return string.Empty;
        }

        if (Kind == FormulaValueKind.Number)
        {
            if (DisplayHint == FormulaDisplayHint.Date && TrySerialToDateTime(NumberValue, out var dt))
            {
                return dt.ToString("yyyy/MM/dd", CultureInfo.InvariantCulture);
            }

            if (DisplayHint == FormulaDisplayHint.Time)
            {
                double frac = NumberValue >= 1.0 ? NumberValue % 1.0 : NumberValue;
                if (frac < 0) frac += 1.0;
                var ts = TimeSpan.FromDays(frac);
                return $"{(int)ts.TotalHours:D2}:{ts.Minutes:D2}:{ts.Seconds:D2}";
            }

            if (DisplayHint == FormulaDisplayHint.DateTime && TrySerialToDateTime(NumberValue, out var dtFull))
            {
                return dtFull.ToString("yyyy/MM/dd HH:mm", CultureInfo.InvariantCulture);
            }
        }

        return AsString();
    }

    public static string FormatNumberRaw(double value)
    {
        if (Math.Abs(value) < 1e-14)
        {
            return "0";
        }

        double rounded = Math.Round(value, 12);
        if (Math.Abs(value - rounded) < 1e-12)
        {
            return rounded.ToString("G15", CultureInfo.InvariantCulture);
        }

        return value.ToString("G15", CultureInfo.InvariantCulture);
    }

    public static double DateTimeToSerial(DateTime dt)
    {
        var baseDate = new DateTime(1899, 12, 30);
        return (dt - baseDate).TotalDays;
    }

    public static bool TrySerialToDateTime(double serial, out DateTime dt)
    {
        if (serial < 0 || serial > 2958465)
        {
            dt = default;
            return false;
        }

        try
        {
            var baseDate = new DateTime(1899, 12, 30);
            dt = baseDate.AddDays(serial);
            return true;
        }
        catch
        {
            dt = default;
            return false;
        }
    }

    public static bool TryParseDateOrSerial(FormulaValue val, out DateTime dt)
    {
        if (val.Kind == FormulaValueKind.Number)
        {
            return TrySerialToDateTime(val.NumberValue, out dt);
        }

        string s = val.AsString().Trim();
        if (DateTime.TryParse(s, CultureInfo.CurrentCulture, DateTimeStyles.None, out dt) ||
            DateTime.TryParse(s, CultureInfo.InvariantCulture, DateTimeStyles.None, out dt))
        {
            return true;
        }

        if (double.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, out double ser))
        {
            return TrySerialToDateTime(ser, out dt);
        }

        dt = default;
        return false;
    }

    public static FormulaValue ParseCellRaw(string? raw)
    {
        if (string.IsNullOrEmpty(raw))
        {
            return Blank;
        }

        if (raw.StartsWith('#'))
        {
            return FromErrorString(raw);
        }

        if (raw.Equals("TRUE", StringComparison.OrdinalIgnoreCase))
        {
            return True;
        }

        if (raw.Equals("FALSE", StringComparison.OrdinalIgnoreCase))
        {
            return False;
        }

        if (double.TryParse(raw, NumberStyles.Any, CultureInfo.InvariantCulture, out double d))
        {
            return FromNumber(d);
        }

        return FromText(raw);
    }

    public static int Compare(FormulaValue a, FormulaValue b)
    {
        if (a.Kind == FormulaValueKind.Blank && b.Kind == FormulaValueKind.Blank) return 0;
        if (a.Kind == FormulaValueKind.Blank)
        {
            if (b.Kind == FormulaValueKind.Number) return 0.0.CompareTo(b.NumberValue);
            if (b.Kind == FormulaValueKind.Bool) return false.CompareTo(b.BoolValue);
            return string.Compare(string.Empty, b.AsString(), StringComparison.OrdinalIgnoreCase);
        }

        if (b.Kind == FormulaValueKind.Blank)
        {
            return -Compare(b, a);
        }

        if (a.Kind == FormulaValueKind.Number && b.Kind == FormulaValueKind.Number)
        {
            if (Math.Abs(a.NumberValue - b.NumberValue) < 1e-11) return 0;
            return a.NumberValue.CompareTo(b.NumberValue);
        }

        if (a.Kind == FormulaValueKind.Bool && b.Kind == FormulaValueKind.Bool)
        {
            return a.BoolValue.CompareTo(b.BoolValue);
        }

        if (a.Kind == FormulaValueKind.Number && b.Kind == FormulaValueKind.Text)
        {
            if (double.TryParse(b.TextValue, NumberStyles.Any, CultureInfo.InvariantCulture, out double bn))
            {
                if (Math.Abs(a.NumberValue - bn) < 1e-11) return 0;
                return a.NumberValue.CompareTo(bn);
            }

            return -1;
        }

        if (a.Kind == FormulaValueKind.Text && b.Kind == FormulaValueKind.Number)
        {
            if (double.TryParse(a.TextValue, NumberStyles.Any, CultureInfo.InvariantCulture, out double an))
            {
                if (Math.Abs(an - b.NumberValue) < 1e-11) return 0;
                return an.CompareTo(b.NumberValue);
            }

            return 1;
        }

        if (a.Kind == FormulaValueKind.Bool || b.Kind == FormulaValueKind.Bool)
        {
            return a.Kind == FormulaValueKind.Bool ? 1 : -1;
        }

        return string.Compare(a.AsString(), b.AsString(), StringComparison.OrdinalIgnoreCase);
    }

    public static bool MatchWildcard(string text, string pattern)
    {
        string regexStr = WildcardToRegex(pattern);
        return Regex.IsMatch(text, regexStr, RegexOptions.IgnoreCase | RegexOptions.Singleline);
    }

    public static string WildcardToRegex(string pattern)
    {
        var sb = new System.Text.StringBuilder("^");
        for (int i = 0; i < pattern.Length; i++)
        {
            char c = pattern[i];
            if (c == '~' && i + 1 < pattern.Length)
            {
                char next = pattern[++i];
                sb.Append(Regex.Escape(next.ToString()));
                continue;
            }

            if (c == '*') sb.Append(".*");
            else if (c == '?') sb.Append('.');
            else sb.Append(Regex.Escape(c.ToString()));
        }

        sb.Append('$');
        return sb.ToString();
    }

    public static bool CheckCriteria(FormulaValue val, FormulaValue criteriaVal)
    {
        if (criteriaVal.Kind == FormulaValueKind.Blank)
        {
            return val.Kind == FormulaValueKind.Blank || string.IsNullOrEmpty(val.AsString());
        }

        string criteria = criteriaVal.AsString();
        if (string.IsNullOrEmpty(criteria))
        {
            return val.Kind == FormulaValueKind.Blank || string.IsNullOrEmpty(val.AsString());
        }

        string op = string.Empty;
        string[] ops = { ">=", "<=", "<>", ">", "<", "=" };
        foreach (string o in ops)
        {
            if (criteria.StartsWith(o, StringComparison.Ordinal))
            {
                op = o;
                break;
            }
        }

        if (string.IsNullOrEmpty(op))
        {
            if (criteriaVal.Kind == FormulaValueKind.Number && val.TryGetNumber(out double vn))
            {
                return Math.Abs(vn - criteriaVal.NumberValue) < 1e-11;
            }

            if (criteria.Contains('*') || criteria.Contains('?') || criteria.Contains('~'))
            {
                return MatchWildcard(val.AsString(), criteria);
            }

            if (double.TryParse(criteria, NumberStyles.Any, CultureInfo.InvariantCulture, out double cn) &&
                val.TryGetNumber(out double vn2) && val.Kind != FormulaValueKind.Blank)
            {
                return Math.Abs(vn2 - cn) < 1e-11;
            }

            return string.Equals(val.AsString(), criteria, StringComparison.OrdinalIgnoreCase);
        }

        string targetStr = criteria.Substring(op.Length).Trim();
        if (string.IsNullOrEmpty(targetStr))
        {
            bool isBlank = val.Kind == FormulaValueKind.Blank || string.IsNullOrEmpty(val.AsString());
            return op == "=" ? isBlank : op == "<>" && !isBlank;
        }

        if ((op == "=" || op == "<>") && (targetStr.Contains('*') || targetStr.Contains('?')))
        {
            bool matched = MatchWildcard(val.AsString(), targetStr);
            return op == "=" ? matched : !matched;
        }

        if (double.TryParse(targetStr, NumberStyles.Any, CultureInfo.InvariantCulture, out double tNum))
        {
            if (val.Kind == FormulaValueKind.Blank || !val.TryGetNumber(out double vNum))
            {
                return op == "<>";
            }

            return op switch
            {
                ">" => vNum > tNum,
                "<" => vNum < tNum,
                ">=" => vNum >= tNum,
                "<=" => vNum <= tNum,
                "=" => Math.Abs(vNum - tNum) < 1e-11,
                "<>" => Math.Abs(vNum - tNum) >= 1e-11,
                _ => false
            };
        }

        int cmp = string.Compare(val.AsString(), targetStr, StringComparison.OrdinalIgnoreCase);
        return op switch
        {
            ">" => cmp > 0,
            "<" => cmp < 0,
            ">=" => cmp >= 0,
            "<=" => cmp <= 0,
            "=" => cmp == 0,
            "<>" => cmp != 0,
            _ => false
        };
    }
}

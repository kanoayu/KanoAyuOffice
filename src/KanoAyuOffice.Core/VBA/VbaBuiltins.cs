using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;

namespace KanoAyuOffice.Core.VBA;

public static class VbaBuiltins
{
    private static Random _rng = new();

    public static readonly Dictionary<string, object?> Constants = new(StringComparer.OrdinalIgnoreCase)
    {
        // Strings & whitespace
        ["vbCrLf"] = "\r\n",
        ["vbNewLine"] = "\r\n",
        ["vbCr"] = "\r",
        ["vbLf"] = "\n",
        ["vbTab"] = "\t",
        ["vbNullString"] = string.Empty,
        ["vbNullChar"] = "\0",
        ["vbBack"] = "\b",
        ["vbFormFeed"] = "\f",
        ["vbVerticalTab"] = "\v",

        // Booleans / Tristate
        ["vbTrue"] = -1,
        ["vbFalse"] = 0,
        ["vbUseDefault"] = -2,

        // MsgBox styles & return values
        ["vbOKOnly"] = 0,
        ["vbOKCancel"] = 1,
        ["vbAbortRetryIgnore"] = 2,
        ["vbYesNoCancel"] = 3,
        ["vbYesNo"] = 4,
        ["vbRetryCancel"] = 5,
        ["vbCritical"] = 16,
        ["vbQuestion"] = 32,
        ["vbExclamation"] = 48,
        ["vbInformation"] = 64,
        ["vbOK"] = 1,
        ["vbCancel"] = 2,
        ["vbAbort"] = 3,
        ["vbRetry"] = 4,
        ["vbIgnore"] = 5,
        ["vbYes"] = 6,
        ["vbNo"] = 7,

        // Comparison & StrConv
        ["vbBinaryCompare"] = 0,
        ["vbTextCompare"] = 1,
        ["vbUpperCase"] = 1,
        ["vbLowerCase"] = 2,
        ["vbProperCase"] = 3,
        ["vbWide"] = 4,
        ["vbNarrow"] = 8,
        ["vbKatakana"] = 16,
        ["vbHiragana"] = 32,

        // Weekdays
        ["vbSunday"] = 1,
        ["vbMonday"] = 2,
        ["vbTuesday"] = 3,
        ["vbWednesday"] = 4,
        ["vbThursday"] = 5,
        ["vbFriday"] = 6,
        ["vbSaturday"] = 7,

        // Colors (BGR COLORREF)
        ["vbBlack"] = 0x000000,
        ["vbRed"] = 0x0000FF,
        ["vbGreen"] = 0x00FF00,
        ["vbYellow"] = 0x00FFFF,
        ["vbBlue"] = 0xFF0000,
        ["vbMagenta"] = 0xFF00FF,
        ["vbCyan"] = 0xFFFF00,
        ["vbWhite"] = 0xFFFFFF,

        // Excel constants
        ["xlUp"] = -4162,
        ["xlDown"] = -4121,
        ["xlToLeft"] = -4159,
        ["xlToRight"] = -4161,
        ["xlNone"] = -4142,
        ["xlAutomatic"] = -4105,
        ["xlCalculationAutomatic"] = -4105,
        ["xlCalculationManual"] = -4135,
        ["xlContinuous"] = 1,
        ["xlDash"] = -4115,
        ["xlDot"] = -4118,
        ["xlDouble"] = -4119,
        ["xlHairline"] = 1,
        ["xlThin"] = 2,
        ["xlMedium"] = -4138,
        ["xlThick"] = 4,
        ["xlLeft"] = -4131,
        ["xlCenter"] = -4108,
        ["xlRight"] = -4152,
        ["xlTop"] = -4160,
        ["xlBottom"] = -4107,
        ["xlValues"] = -4163,
        ["xlFormulas"] = -4123,
        ["xlNotes"] = -4144,
        ["xlWhole"] = 1,
        ["xlPart"] = 2,
        ["xlAscending"] = 1,
        ["xlDescending"] = 2,
        ["msoTrue"] = -1,
        ["msoFalse"] = 0
    };

    private static readonly Dictionary<string, Func<List<object?>, VbaRuntime, object?>> BuiltinFuncs = BuildMap();

    public static bool IsBuiltin(string name)
    {
        if (string.IsNullOrWhiteSpace(name)) return false;
        string clean = NormalizeName(name);
        return BuiltinFuncs.ContainsKey(clean);
    }

    public static object? Invoke(string name, List<object?> args, VbaRuntime runtime)
    {
        string clean = NormalizeName(name);
        if (BuiltinFuncs.TryGetValue(clean, out var fn))
        {
            return fn(args, runtime);
        }

        throw new VbaRuntimeException($"Unknown builtin function: {name}");
    }

    private static string NormalizeName(string name)
    {
        return name.EndsWith('$') ? name.Substring(0, name.Length - 1) : name;
    }

    private static object? Arg(List<object?> args, int index)
    {
        return index >= 0 && index < args.Count && args[index] is not VbaMissingValue ? args[index] : null;
    }

    private static bool HasArg(List<object?> args, int index)
    {
        return index >= 0 && index < args.Count && args[index] is not VbaMissingValue;
    }

    private static Dictionary<string, Func<List<object?>, VbaRuntime, object?>> BuildMap()
    {
        var map = new Dictionary<string, Func<List<object?>, VbaRuntime, object?>>(StringComparer.OrdinalIgnoreCase);

        // String functions
        map["LEN"] = (a, _) =>
        {
            object? val = Arg(a, 0);
            if (val is VbaArray arr) return arr.Rank > 0 ? arr.GetUBound(1) - arr.GetLBound(1) + 1 : 0;
            return VbaValueHelper.ToStr(val).Length;
        };
        map["LEFT"] = (a, _) =>
        {
            string s = VbaValueHelper.ToStr(Arg(a, 0));
            int n = Math.Max(0, VbaValueHelper.ToInt(Arg(a, 1)));
            return n >= s.Length ? s : s.Substring(0, n);
        };
        map["RIGHT"] = (a, _) =>
        {
            string s = VbaValueHelper.ToStr(Arg(a, 0));
            int n = Math.Max(0, VbaValueHelper.ToInt(Arg(a, 1)));
            return n >= s.Length ? s : s.Substring(s.Length - n);
        };
        map["MID"] = (a, _) =>
        {
            string s = VbaValueHelper.ToStr(Arg(a, 0));
            int start = Math.Max(1, VbaValueHelper.ToInt(Arg(a, 1))) - 1;
            if (start >= s.Length) return string.Empty;
            if (HasArg(a, 2))
            {
                int len = Math.Max(0, VbaValueHelper.ToInt(Arg(a, 2)));
                return s.Substring(start, Math.Min(len, s.Length - start));
            }

            return s.Substring(start);
        };
        map["INSTR"] = (a, _) => CallInStr(a);
        map["INSTRREV"] = (a, _) => CallInStrRev(a);
        map["REPLACE"] = (a, _) => CallReplace(a);
        map["SPLIT"] = (a, _) => CallSplit(a);
        map["JOIN"] = (a, _) => CallJoin(a);
        map["TRIM"] = (a, _) => VbaValueHelper.ToStr(Arg(a, 0)).Trim();
        map["LTRIM"] = (a, _) => VbaValueHelper.ToStr(Arg(a, 0)).TrimStart();
        map["RTRIM"] = (a, _) => VbaValueHelper.ToStr(Arg(a, 0)).TrimEnd();
        map["UCASE"] = (a, _) => VbaValueHelper.ToStr(Arg(a, 0)).ToUpperInvariant();
        map["LCASE"] = (a, _) => VbaValueHelper.ToStr(Arg(a, 0)).ToLowerInvariant();
        map["STRCONV"] = (a, _) => CallStrConv(a);
        map["STRCOMP"] = (a, _) =>
        {
            string s1 = VbaValueHelper.ToStr(Arg(a, 0));
            string s2 = VbaValueHelper.ToStr(Arg(a, 1));
            int mode = HasArg(a, 2) ? VbaValueHelper.ToInt(Arg(a, 2)) : 0;
            int cmp = string.Compare(s1, s2, mode == 1 ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal);
            return cmp < 0 ? -1 : (cmp > 0 ? 1 : 0);
        };
        map["SPACE"] = (a, _) => new string(' ', Math.Max(0, VbaValueHelper.ToInt(Arg(a, 0))));
        map["STRING"] = (a, _) =>
        {
            int count = Math.Max(0, VbaValueHelper.ToInt(Arg(a, 0)));
            object? chArg = VbaValueHelper.Unwrap(Arg(a, 1));
            char ch = chArg is string cs && cs.Length > 0 ? cs[0] : (char)Math.Clamp(VbaValueHelper.ToInt(chArg), 0, 65535);
            return new string(ch, count);
        };
        map["ASC"] = (a, _) => { string s = VbaValueHelper.ToStr(Arg(a, 0)); return s.Length > 0 ? (int)s[0] : 0; };
        map["ASCW"] = map["ASC"];
        map["CHR"] = (a, _) => ((char)Math.Clamp(VbaValueHelper.ToInt(Arg(a, 0)), 0, 65535)).ToString();
        map["CHRW"] = map["CHR"];
        map["STRREVERSE"] = (a, _) => new string(VbaValueHelper.ToStr(Arg(a, 0)).Reverse().ToArray());
        map["FORMAT"] = (a, _) => CallFormat(a);
        map["STR"] = (a, _) => { double d = VbaValueHelper.ToDouble(Arg(a, 0)); return d >= 0 ? " " + d.ToString(CultureInfo.InvariantCulture) : d.ToString(CultureInfo.InvariantCulture); };
        map["VAL"] = (a, _) => ParseVal(VbaValueHelper.ToStr(Arg(a, 0)));
        map["HEX"] = (a, _) => ((long)Math.Truncate(VbaValueHelper.ToDouble(Arg(a, 0)))).ToString("X", CultureInfo.InvariantCulture);
        map["OCT"] = (a, _) => Convert.ToString((long)Math.Truncate(VbaValueHelper.ToDouble(Arg(a, 0))), 8);

        // Math functions
        map["ABS"] = (a, _) => Math.Abs(VbaValueHelper.ToDouble(Arg(a, 0)));
        map["INT"] = (a, _) => Math.Floor(VbaValueHelper.ToDouble(Arg(a, 0)));
        map["FIX"] = (a, _) => Math.Truncate(VbaValueHelper.ToDouble(Arg(a, 0)));
        map["ROUND"] = (a, _) => Math.Round(VbaValueHelper.ToDouble(Arg(a, 0)), HasArg(a, 1) ? Math.Clamp(VbaValueHelper.ToInt(Arg(a, 1)), 0, 15) : 0, MidpointRounding.ToEven);
        map["SGN"] = (a, _) => Math.Sign(VbaValueHelper.ToDouble(Arg(a, 0)));
        map["SQR"] = (a, _) => Math.Sqrt(Math.Max(0, VbaValueHelper.ToDouble(Arg(a, 0))));
        map["EXP"] = (a, _) => Math.Exp(VbaValueHelper.ToDouble(Arg(a, 0)));
        map["LOG"] = (a, _) => Math.Log(VbaValueHelper.ToDouble(Arg(a, 0)));
        map["SIN"] = (a, _) => Math.Sin(VbaValueHelper.ToDouble(Arg(a, 0)));
        map["COS"] = (a, _) => Math.Cos(VbaValueHelper.ToDouble(Arg(a, 0)));
        map["TAN"] = (a, _) => Math.Tan(VbaValueHelper.ToDouble(Arg(a, 0)));
        map["ATN"] = (a, _) => Math.Atan(VbaValueHelper.ToDouble(Arg(a, 0)));
        map["RND"] = (a, _) => _rng.NextDouble();
        map["RANDOMIZE"] = (a, _) => { _rng = HasArg(a, 0) ? new Random(VbaValueHelper.ToInt(Arg(a, 0))) : new Random(); return null; };

        // Date/Time functions
        map["NOW"] = (_, _) => DateTime.Now;
        map["DATE"] = (a, _) => a.Count >= 3 ? BuildDate(a) : DateTime.Today;
        map["DATA"] = map["DATE"];
        map["TIME"] = (_, _) => DateTime.Now.ToString("HH:mm:ss");
        map["TIMER"] = (_, _) => DateTime.Now.TimeOfDay.TotalSeconds;
        map["DATESERIAL"] = (a, _) => BuildDate(a);
        map["TIMESERIAL"] = (a, _) => new DateTime(1899, 12, 30,
            Math.Clamp(VbaValueHelper.ToInt(Arg(a, 0)), 0, 23),
            Math.Clamp(VbaValueHelper.ToInt(Arg(a, 1)), 0, 59),
            Math.Clamp(VbaValueHelper.ToInt(Arg(a, 2)), 0, 59));
        map["DATEVALUE"] = (a, _) => TryParseDate(Arg(a, 0), out var dt) ? dt.Date : DateTime.Today;
        map["TIMEVALUE"] = (a, _) => TryParseDate(Arg(a, 0), out var dt) ? dt : DateTime.Today;
        map["YEAR"] = (a, _) => TryParseDate(Arg(a, 0), out var dt) ? dt.Year : 0;
        map["MONTH"] = (a, _) => TryParseDate(Arg(a, 0), out var dt) ? dt.Month : 0;
        map["DAY"] = (a, _) => TryParseDate(Arg(a, 0), out var dt) ? dt.Day : 0;
        map["HOUR"] = (a, _) => TryParseDate(Arg(a, 0), out var dt) ? dt.Hour : 0;
        map["MINUTE"] = (a, _) => TryParseDate(Arg(a, 0), out var dt) ? dt.Minute : 0;
        map["SECOND"] = (a, _) => TryParseDate(Arg(a, 0), out var dt) ? dt.Second : 0;
        map["WEEKDAY"] = (a, _) => TryParseDate(Arg(a, 0), out var dt) ? ((int)dt.DayOfWeek + 1) : 0;
        map["WEEKDAYNAME"] = (a, _) => CultureInfo.CurrentCulture.DateTimeFormat.GetDayName((DayOfWeek)((VbaValueHelper.ToInt(Arg(a, 0)) - 1 + 7) % 7));
        map["MONTHNAME"] = (a, _) => CultureInfo.CurrentCulture.DateTimeFormat.GetMonthName(Math.Clamp(VbaValueHelper.ToInt(Arg(a, 0)), 1, 12));
        map["DATEADD"] = (a, _) => CallDateAdd(a);
        map["DATEDIFF"] = (a, _) => CallDateDiff(a);
        map["DATEPART"] = (a, _) => CallDatePart(a);
        map["ISDATE"] = (a, _rt) => TryParseDate(Arg(a, 0), out _);

        // Conversion & Inspection
        map["CBOOL"] = (a, _) => VbaValueHelper.ToBool(Arg(a, 0));
        map["CBYTE"] = (a, _) => (int)Math.Clamp(VbaValueHelper.ToDouble(Arg(a, 0)), 0, 255);
        map["CINT"] = (a, _) => (int)Math.Round(VbaValueHelper.ToDouble(Arg(a, 0)), MidpointRounding.ToEven);
        map["CLNG"] = (a, _) => (double)(long)Math.Round(VbaValueHelper.ToDouble(Arg(a, 0)), MidpointRounding.ToEven);
        map["CSNG"] = (a, _) => VbaValueHelper.ToDouble(Arg(a, 0));
        map["CDBL"] = (a, _) => VbaValueHelper.ToDouble(Arg(a, 0));
        map["CDEC"] = (a, _) => VbaValueHelper.ToDouble(Arg(a, 0));
        map["CCUR"] = (a, _) => Math.Round(VbaValueHelper.ToDouble(Arg(a, 0)), 4);
        map["CSTR"] = (a, _) => VbaValueHelper.ToStr(Arg(a, 0));
        map["CDATE"] = (a, _) => TryParseDate(Arg(a, 0), out var dt) ? dt : DateTime.Today;
        map["CVAR"] = (a, _) => VbaValueHelper.Unwrap(Arg(a, 0));
        map["ISNUMERIC"] = (a, _rt) =>
        {
            object? v = VbaValueHelper.Unwrap(Arg(a, 0));
            return v is int or long or double or float or decimal || (v is string s && !string.IsNullOrWhiteSpace(s) && double.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, out _));
        };
        map["ISEMPTY"] = (a, _) => { object? v = VbaValueHelper.Unwrap(Arg(a, 0)); return v == null || (v is string s && s.Length == 0 && a[0] is not string); };
        map["ISNULL"] = (a, _) => Arg(a, 0) == DBNull.Value;
        map["ISARRAY"] = (a, _) => Arg(a, 0) is VbaArray;
        map["ISOBJECT"] = (a, _) => Arg(a, 0) is IVbaObject and not VbaArray;
        map["ISERROR"] = (a, _) => Arg(a, 0) is VbaErrObject || VbaValueHelper.ToStr(Arg(a, 0)).StartsWith('#');
        map["ISMISSING"] = (a, _) => a.Count == 0 || a[0] is VbaMissingValue;
        map["TYPENAME"] = (a, _) => CallTypeName(Arg(a, 0));
        map["VARTYPE"] = (a, _) => CallVarType(Arg(a, 0));

        // Array, UI & Misc
        map["ARRAY"] = (a, _) => VbaArray.From1D(a.ToList(), 0);
        map["LBOUND"] = (a, _) => Arg(a, 0) is VbaArray arr ? arr.GetLBound(HasArg(a, 1) ? VbaValueHelper.ToInt(Arg(a, 1)) : 1) : 0;
        map["UBOUND"] = (a, _) => Arg(a, 0) is VbaArray arr ? arr.GetUBound(HasArg(a, 1) ? VbaValueHelper.ToInt(Arg(a, 1)) : 1) : -1;
        map["FILTER"] = (a, _) => CallArrayFilter(a);
        map["IIF"] = (a, _) => VbaValueHelper.ToBool(Arg(a, 0)) ? Arg(a, 1) : Arg(a, 2);
        map["CHOOSE"] = (a, _) =>
        {
            int idx = VbaValueHelper.ToInt(Arg(a, 0));
            return idx >= 1 && idx < a.Count ? a[idx] : null;
        };
        map["SWITCH"] = (a, _) =>
        {
            for (int i = 0; i + 1 < a.Count; i += 2)
            {
                if (VbaValueHelper.ToBool(a[i])) return a[i + 1];
            }
            return null;
        };
        map["RGB"] = (a, _) =>
        {
            int r = Math.Clamp(VbaValueHelper.ToInt(Arg(a, 0)), 0, 255);
            int g = Math.Clamp(VbaValueHelper.ToInt(Arg(a, 1)), 0, 255);
            int b = Math.Clamp(VbaValueHelper.ToInt(Arg(a, 2)), 0, 255);
            return r | (g << 8) | (b << 16);
        };
        map["QBCOLOR"] = (a, _) => VbaValueHelper.ToInt(Arg(a, 0)) switch
        {
            0 => 0x000000, 1 => 0x800000, 2 => 0x008000, 3 => 0x808000, 4 => 0x000080,
            5 => 0x800080, 6 => 0x008080, 7 => 0xC0C0C0, 8 => 0x808080, 9 => 0xFF0000,
            10 => 0x00FF00, 11 => 0xFFFF00, 12 => 0x0000FF, 13 => 0xFF00FF, 14 => 0x00FFFF,
            _ => 0xFFFFFF
        };
        map["CREATEOBJECT"] = (a, _) =>
        {
            string progId = VbaValueHelper.ToStr(Arg(a, 0));
            if (progId.Contains("Dictionary", StringComparison.OrdinalIgnoreCase)) return new VbaDictionary();
            if (progId.Contains("Collection", StringComparison.OrdinalIgnoreCase)) return new VbaCollection();
            return new VbaDictionary();
        };
        map["MSGBOX"] = (a, rt) => CallMsgBox(a, rt);
        map["INPUTBOX"] = (a, rt) =>
        {
            string msg = VbaValueHelper.ToStr(Arg(a, 0));
            return rt.OnInputBox?.Invoke(msg) ?? string.Empty;
        };
        map["DOEVENTS"] = (_, _) => 0;
        map["BEEP"] = (_, _) => null;
        map["ENVIRON"] = (a, _) => Environment.GetEnvironmentVariable(VbaValueHelper.ToStr(Arg(a, 0))) ?? string.Empty;
        map["DEBUG.PRINT"] = (a, rt) => { rt.DebugPrint(string.Join(" ", a.Select(VbaValueHelper.ToStr))); return null; };
        map["PRINT"] = map["DEBUG.PRINT"];
        map["STOP"] = (_, _) => null;

        return map;
    }

    private static object CallMsgBox(List<object?> a, VbaRuntime rt)
    {
        string msg = VbaValueHelper.ToStr(Arg(a, 0));
        string title = "KanoAyu VBA";
        if (HasArg(a, 2))
        {
            title = VbaValueHelper.ToStr(Arg(a, 2));
        }
        else if (HasArg(a, 1) && Arg(a, 1) is string s && !int.TryParse(s, out _))
        {
            title = s;
        }

        string? res = rt.OnMsgBox?.Invoke(msg, title);
        if (int.TryParse(res, out int code)) return code;
        return 1; // vbOK
    }

    private static int CallInStr(List<object?> a)
    {
        int start = 1;
        int strIdx = 0;
        if (a.Count >= 3 && (Arg(a, 0) is int or long or double))
        {
            start = Math.Max(1, VbaValueHelper.ToInt(Arg(a, 0)));
            strIdx = 1;
        }

        string s1 = VbaValueHelper.ToStr(Arg(a, strIdx));
        string s2 = VbaValueHelper.ToStr(Arg(a, strIdx + 1));
        int cmpMode = HasArg(a, strIdx + 2) ? VbaValueHelper.ToInt(Arg(a, strIdx + 2)) : 0;
        if (start - 1 > s1.Length) return 0;
        if (s2.Length == 0) return start;
        var sc = cmpMode == 1 ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal;
        int found = s1.IndexOf(s2, start - 1, sc);
        return found >= 0 ? found + 1 : 0;
    }

    private static int CallInStrRev(List<object?> a)
    {
        string s1 = VbaValueHelper.ToStr(Arg(a, 0));
        string s2 = VbaValueHelper.ToStr(Arg(a, 1));
        int start = HasArg(a, 2) ? VbaValueHelper.ToInt(Arg(a, 2)) : -1;
        int cmpMode = HasArg(a, 3) ? VbaValueHelper.ToInt(Arg(a, 3)) : 0;
        if (s1.Length == 0) return 0;
        int searchIdx = start < 0 ? s1.Length - 1 : Math.Min(s1.Length - 1, start - 1);
        if (searchIdx < 0) return 0;
        var sc = cmpMode == 1 ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal;
        int found = s1.LastIndexOf(s2, searchIdx, sc);
        return found >= 0 ? found + 1 : 0;
    }

    private static string CallReplace(List<object?> a)
    {
        string expr = VbaValueHelper.ToStr(Arg(a, 0));
        string find = VbaValueHelper.ToStr(Arg(a, 1));
        string replace = VbaValueHelper.ToStr(Arg(a, 2));
        if (string.IsNullOrEmpty(find)) return expr;
        int compare = HasArg(a, 5) ? VbaValueHelper.ToInt(Arg(a, 5)) : 0;
        return expr.Replace(find, replace, compare == 1 ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal);
    }

    private static VbaArray CallSplit(List<object?> a)
    {
        string expr = VbaValueHelper.ToStr(Arg(a, 0));
        string delim = HasArg(a, 1) ? VbaValueHelper.ToStr(Arg(a, 1)) : " ";
        int limit = HasArg(a, 2) ? VbaValueHelper.ToInt(Arg(a, 2)) : -1;
        if (string.IsNullOrEmpty(expr)) return new VbaArray(new VbaArray.DimBound(0, -1));

        string[] parts = delim.Length == 0
            ? new[] { expr }
            : (limit > 0 ? expr.Split(new[] { delim }, limit, StringSplitOptions.None) : expr.Split(new[] { delim }, StringSplitOptions.None));
        return VbaArray.From1D(parts.Cast<object?>().ToList(), 0);
    }

    private static string CallJoin(List<object?> a)
    {
        string delim = HasArg(a, 1) ? VbaValueHelper.ToStr(Arg(a, 1)) : " ";
        if (Arg(a, 0) is VbaArray arr)
        {
            return string.Join(delim, arr.Select(VbaValueHelper.ToStr));
        }

        return VbaValueHelper.ToStr(Arg(a, 0));
    }

    private static string CallStrConv(List<object?> a)
    {
        string s = VbaValueHelper.ToStr(Arg(a, 0));
        int conv = VbaValueHelper.ToInt(Arg(a, 1));
        if ((conv & 1) != 0) s = s.ToUpperInvariant();
        if ((conv & 2) != 0) s = s.ToLowerInvariant();
        if ((conv & 3) == 3) s = CultureInfo.CurrentCulture.TextInfo.ToTitleCase(s.ToLowerInvariant());
        return s;
    }

    private static string CallFormat(List<object?> a)
    {
        object? val = VbaValueHelper.Unwrap(Arg(a, 0));
        string fmt = HasArg(a, 1) ? VbaValueHelper.ToStr(Arg(a, 1)) : string.Empty;
        if (string.IsNullOrEmpty(fmt)) return VbaValueHelper.ToStr(val);

        if (val is DateTime dt)
        {
            string dotnetFmt = fmt.Replace("yyyy", "yyyy").Replace("yy", "yy").Replace("mm", "MM").Replace("dd", "dd").Replace("hh", "HH").Replace("nn", "mm").Replace("ss", "ss");
            return dt.ToString(dotnetFmt, CultureInfo.CurrentCulture);
        }

        double num = VbaValueHelper.ToDouble(val);
        if (fmt.Contains('#') || fmt.Contains('0') || fmt.Contains('%'))
        {
            return num.ToString(fmt, CultureInfo.InvariantCulture);
        }

        return Excel.CellFormatter.FormatValue(VbaValueHelper.ToStr(val), fmt);
    }

    private static double ParseVal(string s)
    {
        s = s.TrimStart();
        var sb = new StringBuilder();
        bool hasDot = false;
        for (int i = 0; i < s.Length; i++)
        {
            char c = s[i];
            if ((c == '-' || c == '+') && i == 0) sb.Append(c);
            else if (char.IsDigit(c)) sb.Append(c);
            else if (c == '.' && !hasDot) { hasDot = true; sb.Append(c); }
            else if (!char.IsWhiteSpace(c)) break;
        }

        return double.TryParse(sb.ToString(), NumberStyles.Any, CultureInfo.InvariantCulture, out double v) ? v : 0.0;
    }

    private static DateTime BuildDate(List<object?> a)
    {
        int y = VbaValueHelper.ToInt(Arg(a, 0));
        int m = VbaValueHelper.ToInt(Arg(a, 1));
        int d = VbaValueHelper.ToInt(Arg(a, 2));
        if (y < 100) y += 2000;
        try { return new DateTime(y, 1, 1).AddMonths(m - 1).AddDays(d - 1); }
        catch { return DateTime.Today; }
    }

    private static bool TryParseDate(object? val, out DateTime dt)
    {
        val = VbaValueHelper.Unwrap(val);
        if (val is DateTime dVal) { dt = dVal; return true; }
        if (val is double dNum)
        {
            try { dt = DateTime.FromOADate(dNum); return true; } catch { }
        }

        string s = VbaValueHelper.ToStr(val);
        return DateTime.TryParse(s, CultureInfo.CurrentCulture, DateTimeStyles.None, out dt)
            || DateTime.TryParse(s, CultureInfo.InvariantCulture, DateTimeStyles.None, out dt);
    }

    private static DateTime CallDateAdd(List<object?> a)
    {
        string interval = VbaValueHelper.ToStr(Arg(a, 0)).ToLowerInvariant();
        int num = VbaValueHelper.ToInt(Arg(a, 1));
        if (!TryParseDate(Arg(a, 2), out var dt)) dt = DateTime.Today;
        return interval switch
        {
            "yyyy" => dt.AddYears(num),
            "q" => dt.AddMonths(num * 3),
            "m" => dt.AddMonths(num),
            "y" or "d" or "w" => dt.AddDays(num),
            "ww" => dt.AddDays(num * 7),
            "h" => dt.AddHours(num),
            "n" => dt.AddMinutes(num),
            "s" => dt.AddSeconds(num),
            _ => dt
        };
    }

    private static long CallDateDiff(List<object?> a)
    {
        string interval = VbaValueHelper.ToStr(Arg(a, 0)).ToLowerInvariant();
        if (!TryParseDate(Arg(a, 1), out var d1)) d1 = DateTime.Today;
        if (!TryParseDate(Arg(a, 2), out var d2)) d2 = DateTime.Today;
        return interval switch
        {
            "yyyy" => d2.Year - d1.Year,
            "m" => (d2.Year - d1.Year) * 12 + d2.Month - d1.Month,
            "d" or "y" => (long)(d2.Date - d1.Date).TotalDays,
            "ww" => (long)((d2.Date - d1.Date).TotalDays / 7),
            "h" => (long)(d2 - d1).TotalHours,
            "n" => (long)(d2 - d1).TotalMinutes,
            "s" => (long)(d2 - d1).TotalSeconds,
            _ => 0
        };
    }

    private static int CallDatePart(List<object?> a)
    {
        string interval = VbaValueHelper.ToStr(Arg(a, 0)).ToLowerInvariant();
        if (!TryParseDate(Arg(a, 1), out var dt)) return 0;
        return interval switch
        {
            "yyyy" => dt.Year,
            "q" => (dt.Month - 1) / 3 + 1,
            "m" => dt.Month,
            "y" => dt.DayOfYear,
            "d" => dt.Day,
            "w" => (int)dt.DayOfWeek + 1,
            "h" => dt.Hour,
            "n" => dt.Minute,
            "s" => dt.Second,
            _ => 0
        };
    }

    private static string CallTypeName(object? val)
    {
        if (val == null) return "Empty";
        if (val == DBNull.Value) return "Null";
        if (val is bool) return "Boolean";
        if (val is int) return "Long";
        if (val is double) return "Double";
        if (val is string) return "String";
        if (val is DateTime) return "Date";
        if (val is VbaArray) return "Variant()";
        if (val is VbaRange) return "Range";
        if (val is VbaDictionary) return "Dictionary";
        if (val is VbaCollection) return "Collection";
        return val.GetType().Name;
    }

    private static int CallVarType(object? val) => val switch
    {
        null => 0,
        DBNull => 1,
        int => 3,
        double => 5,
        DateTime => 7,
        string => 8,
        IVbaObject and not VbaArray => 9,
        bool => 11,
        VbaArray => 8204,
        _ => 12
    };

    private static VbaArray CallArrayFilter(List<object?> a)
    {
        if (Arg(a, 0) is not VbaArray arr) return new VbaArray(new VbaArray.DimBound(0, -1));
        string match = VbaValueHelper.ToStr(Arg(a, 1));
        bool include = !HasArg(a, 2) || VbaValueHelper.ToBool(Arg(a, 2));
        int cmpMode = HasArg(a, 3) ? VbaValueHelper.ToInt(Arg(a, 3)) : 0;
        var sc = cmpMode == 1 ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal;

        var filtered = new List<object?>();
        foreach (var item in arr)
        {
            string s = VbaValueHelper.ToStr(item);
            bool contains = s.Contains(match, sc);
            if (contains == include) filtered.Add(s);
        }

        return VbaArray.From1D(filtered, 0);
    }
}

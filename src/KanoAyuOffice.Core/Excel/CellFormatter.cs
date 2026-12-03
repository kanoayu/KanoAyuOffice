using System.Globalization;
using System.Text.RegularExpressions;

namespace KanoAyuOffice.Core.Excel;

public static class CellFormatter
{
    private static readonly string[] JapaneseDayOfWeekShort = { "日", "月", "火", "水", "木", "金", "土" };
    private static readonly string[] JapaneseDayOfWeekFull = { "日曜日", "月曜日", "火曜日", "水曜日", "木曜日", "金曜日", "土曜日" };

    private static readonly Dictionary<uint, string> BuiltinFormats = new()
    {
        [0] = "General",
        [1] = "0",
        [2] = "0.00",
        [3] = "#,##0",
        [4] = "#,##0.00",
        [5] = "\"$\"#,##0_);(\"$\"#,##0)",
        [6] = "\"$\"#,##0_);[Red](\"$\"#,##0)",
        [7] = "\"$\"#,##0.00_);(\"$\"#,##0.00)",
        [8] = "\"$\"#,##0.00_);[Red](\"$\"#,##0.00)",
        [9] = "0%",
        [10] = "0.00%",
        [11] = "0.00E+00",
        [12] = "# ?/?",
        [13] = "# ??/??",
        [14] = "yyyy/mm/dd",
        [15] = "d-mmm-yy",
        [16] = "d-mmm",
        [17] = "mmm-yy",
        [18] = "h:mm AM/PM",
        [19] = "h:mm:ss AM/PM",
        [20] = "h:mm",
        [21] = "h:mm:ss",
        [22] = "yyyy/m/d h:mm",
        [37] = "#,##0 ;(#,##0)",
        [38] = "#,##0 ;[Red](#,##0)",
        [39] = "#,##0.00;(#,##0.00)",
        [40] = "#,##0.00;[Red](#,##0.00)",
        [45] = "mm:ss",
        [46] = "[h]:mm:ss",
        [47] = "mmss.0",
        [48] = "##0.0E+0",
        [49] = "@"
    };

    public static string GetBuiltinFormat(uint numFmtId)
    {
        return BuiltinFormats.TryGetValue(numFmtId, out var code) ? code : string.Empty;
    }

    public static string FormatValue(string rawValue, string formatCode)
    {
        if (string.IsNullOrEmpty(rawValue))
        {
            return string.Empty;
        }

        if (string.IsNullOrWhiteSpace(formatCode) || formatCode.Equals("General", StringComparison.OrdinalIgnoreCase))
        {
            return rawValue;
        }

        string section = SelectSection(rawValue, formatCode, out bool isNegConverted);
        string cleanFmt = CleanFormatTokens(section);

        if (double.TryParse(rawValue, NumberStyles.Any, CultureInfo.InvariantCulture, out var num))
        {
            if (isNegConverted) num = Math.Abs(num);
            return FormatNumeric(num, cleanFmt);
        }

        if (DateTime.TryParse(rawValue, out var parsedDt))
        {
            return FormatDateTime(parsedDt, cleanFmt) ?? rawValue;
        }

        if (cleanFmt.Contains('@'))
        {
            return cleanFmt.Replace("@", rawValue);
        }

        return rawValue;
    }

    private static string SelectSection(string rawValue, string formatCode, out bool isNegConverted)
    {
        isNegConverted = false;
        var sections = SplitSectionsOutsideQuotes(formatCode);
        if (sections.Count <= 1) return formatCode;

        if (!double.TryParse(rawValue, NumberStyles.Any, CultureInfo.InvariantCulture, out double num))
        {
            return sections.Count >= 4 ? sections[3] : sections[0];
        }

        if (num > 0) return sections[0];
        if (num < 0)
        {
            isNegConverted = sections.Count >= 2;
            return sections.Count >= 2 ? sections[1] : sections[0];
        }

        return sections.Count >= 3 ? sections[2] : sections[0];
    }

    private static List<string> SplitSectionsOutsideQuotes(string fmt)
    {
        var list = new List<string>();
        bool inQuotes = false;
        int start = 0;

        for (int i = 0; i < fmt.Length; i++)
        {
            if (fmt[i] == '"') inQuotes = !inQuotes;
            else if (fmt[i] == ';' && !inQuotes)
            {
                list.Add(fmt.Substring(start, i - start));
                start = i + 1;
            }
        }

        list.Add(fmt.Substring(start));
        return list;
    }

    private static string CleanFormatTokens(string fmt)
    {
        string s = Regex.Replace(fmt, @"\[[^\]]*\]", m =>
        {
            string val = m.Value.ToLowerInvariant();
            if (val.StartsWith("[h") || val.StartsWith("[m") || val.StartsWith("[s") || val.StartsWith("[$-"))
            {
                return m.Value;
            }

            return string.Empty;
        });

        s = Regex.Replace(s, @"_.", string.Empty);
        s = Regex.Replace(s, @"\*.", string.Empty);
        return s.Trim();
    }

    private static string FormatNumeric(double num, string trimmedFmt)
    {
        if (string.IsNullOrEmpty(trimmedFmt) || trimmedFmt.Equals("General", StringComparison.OrdinalIgnoreCase))
        {
            return num.ToString("G15", CultureInfo.InvariantCulture);
        }

        if (trimmedFmt.StartsWith("General\"", StringComparison.OrdinalIgnoreCase) ||
            (trimmedFmt.Contains('"') && !Regex.IsMatch(trimmedFmt, @"[0#?.,%Eeymdhs]")))
        {
            var match = Regex.Match(trimmedFmt, @"""(.*?)""");
            if (match.Success)
            {
                return $"{num:0}{match.Groups[1].Value}";
            }
        }

        if (trimmedFmt.Contains("ggg", StringComparison.OrdinalIgnoreCase) ||
            trimmedFmt.Contains("eee", StringComparison.OrdinalIgnoreCase) ||
            trimmedFmt.Contains("ge.", StringComparison.OrdinalIgnoreCase) ||
            trimmedFmt.Contains("yy", StringComparison.OrdinalIgnoreCase) ||
            trimmedFmt.Contains("mm/dd", StringComparison.OrdinalIgnoreCase) ||
            trimmedFmt.Contains("m/d", StringComparison.OrdinalIgnoreCase) ||
            trimmedFmt.Equals("d", StringComparison.OrdinalIgnoreCase) ||
            trimmedFmt.Equals("dd", StringComparison.OrdinalIgnoreCase) ||
            trimmedFmt.Equals("aaa", StringComparison.OrdinalIgnoreCase) ||
            trimmedFmt.Equals("aaaa", StringComparison.OrdinalIgnoreCase) ||
            trimmedFmt.Equals("ddd", StringComparison.OrdinalIgnoreCase) ||
            trimmedFmt.Equals("dddd", StringComparison.OrdinalIgnoreCase))
        {
            var dt = SerialToDateTime(num);
            if (dt.HasValue)
            {
                string? formattedDt = FormatDateTime(dt.Value, trimmedFmt);
                if (formattedDt != null) return formattedDt;
            }
        }

        if (trimmedFmt.Contains("[h]", StringComparison.OrdinalIgnoreCase))
        {
            var ts = TimeSpan.FromDays(num);
            int totalH = (int)Math.Floor(ts.TotalHours);
            return trimmedFmt.Contains(":ss", StringComparison.OrdinalIgnoreCase)
                ? $"{totalH}:{ts.Minutes:D2}:{ts.Seconds:D2}"
                : $"{totalH}:{ts.Minutes:D2}";
        }

        if (trimmedFmt.Contains("h:mm", StringComparison.OrdinalIgnoreCase) ||
            trimmedFmt.Contains("hh:mm", StringComparison.OrdinalIgnoreCase) ||
            trimmedFmt.Equals("mm:ss", StringComparison.OrdinalIgnoreCase))
        {
            double fraction = num >= 1.0 ? num % 1.0 : num;
            if (fraction < 0) fraction += 1.0;
            var ts = TimeSpan.FromDays(fraction);
            if (trimmedFmt.Equals("mm:ss", StringComparison.OrdinalIgnoreCase))
            {
                return $"{ts.Minutes:D2}:{ts.Seconds:D2}";
            }

            if (trimmedFmt.Contains("AM/PM", StringComparison.OrdinalIgnoreCase))
            {
                int h12 = ts.Hours % 12;
                if (h12 == 0) h12 = 12;
                string ampm = ts.Hours >= 12 ? "PM" : "AM";
                return trimmedFmt.Contains(":ss", StringComparison.OrdinalIgnoreCase)
                    ? $"{h12}:{ts.Minutes:D2}:{ts.Seconds:D2} {ampm}"
                    : $"{h12}:{ts.Minutes:D2} {ampm}";
            }

            bool padHour = trimmedFmt.Contains("hh", StringComparison.OrdinalIgnoreCase);
            string hStr = padHour ? $"{ts.Hours:D2}" : ts.Hours.ToString(CultureInfo.InvariantCulture);
            return trimmedFmt.Contains(":ss", StringComparison.OrdinalIgnoreCase)
                ? $"{hStr}:{ts.Minutes:D2}:{ts.Seconds:D2}"
                : $"{hStr}:{ts.Minutes:D2}";
        }

        if (trimmedFmt.Contains('%'))
        {
            int dec = CountDecimalPlaces(trimmedFmt);
            return (num * 100.0).ToString($"F{dec}", CultureInfo.InvariantCulture) + "%";
        }

        if (trimmedFmt.Contains("E+", StringComparison.OrdinalIgnoreCase))
        {
            int dec = CountDecimalPlaces(trimmedFmt);
            return num.ToString($"E{dec}", CultureInfo.InvariantCulture);
        }

        string prefix = string.Empty;
        string suffix = string.Empty;
        if (trimmedFmt.Contains('¥') || trimmedFmt.Contains(@"\#") || trimmedFmt.Contains("\\¥"))
        {
            prefix = "¥";
        }
        else if (trimmedFmt.Contains('$'))
        {
            prefix = "$";
        }

        var quoteMatches = Regex.Matches(trimmedFmt, @"""([^""]*)""");
        if (quoteMatches.Count > 0 && string.IsNullOrEmpty(prefix))
        {
            string lit = quoteMatches[^1].Groups[1].Value;
            if (trimmedFmt.TrimEnd().EndsWith('"')) suffix = lit;
            else prefix = lit;
        }

        int decPlaces = CountDecimalPlaces(trimmedFmt);
        bool useCommas = trimmedFmt.Contains(',');
        string numStr = useCommas
            ? num.ToString($"N{decPlaces}", CultureInfo.InvariantCulture)
            : num.ToString($"F{decPlaces}", CultureInfo.InvariantCulture);

        return $"{prefix}{numStr}{suffix}";
    }

    private static int CountDecimalPlaces(string fmt)
    {
        int dot = fmt.IndexOf('.');
        if (dot < 0) return 0;
        int count = 0;
        for (int i = dot + 1; i < fmt.Length; i++)
        {
            char c = fmt[i];
            if (c == '0' || c == '#' || c == '?') count++;
            else if (c != ',') break;
        }

        return count;
    }

    private static string? FormatDateTime(DateTime dt, string fmt)
    {
        if (fmt.Equals("d", StringComparison.OrdinalIgnoreCase)) return dt.Day.ToString();
        if (fmt.Equals("dd", StringComparison.OrdinalIgnoreCase)) return dt.Day.ToString("D2");
        if (fmt.Equals("aaa", StringComparison.OrdinalIgnoreCase)) return JapaneseDayOfWeekShort[(int)dt.DayOfWeek];
        if (fmt.Equals("aaaa", StringComparison.OrdinalIgnoreCase)) return JapaneseDayOfWeekFull[(int)dt.DayOfWeek];
        if (fmt.Equals("ddd", StringComparison.OrdinalIgnoreCase)) return dt.ToString("ddd", CultureInfo.InvariantCulture);
        if (fmt.Equals("dddd", StringComparison.OrdinalIgnoreCase)) return dt.ToString("dddd", CultureInfo.InvariantCulture);

        if (fmt.Contains("ggg", StringComparison.OrdinalIgnoreCase) || fmt.Contains("ge.", StringComparison.OrdinalIgnoreCase))
        {
            var jp = new CultureInfo("ja-JP");
            jp.DateTimeFormat.Calendar = new JapaneseCalendar();
            string eraName = dt.ToString("gg", jp);
            int eraYear = jp.DateTimeFormat.Calendar.GetYear(dt);
            return $"{eraName}{eraYear}年{dt.Month}月{dt.Day}日";
        }

        if (fmt.Contains("m/d", StringComparison.OrdinalIgnoreCase) && !fmt.Contains("yy", StringComparison.OrdinalIgnoreCase))
        {
            return $"{dt.Month}/{dt.Day}";
        }

        if (fmt.Contains("yy", StringComparison.OrdinalIgnoreCase))
        {
            if (fmt.Contains("年"))
            {
                return $"{dt.Year}年{dt.Month}月{dt.Day}日";
            }

            string netFmt = ConvertExcelDateFormat(fmt);
            if (!string.IsNullOrEmpty(netFmt))
            {
                try
                {
                    return dt.ToString(netFmt, CultureInfo.InvariantCulture);
                }
                catch
                {
                }
            }

            if (fmt.Contains("h:mm", StringComparison.OrdinalIgnoreCase))
            {
                return dt.ToString("yyyy/MM/dd HH:mm", CultureInfo.InvariantCulture);
            }

            return dt.ToString("yyyy/MM/dd", CultureInfo.InvariantCulture);
        }

        return null;
    }

    private static string ConvertExcelDateFormat(string excelFmt)
    {
        string clean = Regex.Replace(excelFmt, @"\[[^\]]*\]", string.Empty)
            .Replace("\\-", "-")
            .Replace("\\/", "/")
            .Replace("\\ ", " ")
            .Trim();

        if (string.IsNullOrEmpty(clean))
        {
            return string.Empty;
        }

        var sb = new System.Text.StringBuilder();
        bool inQuotes = false;
        bool sawHour = false;

        for (int i = 0; i < clean.Length;)
        {
            char c = clean[i];
            if (c == '"')
            {
                inQuotes = !inQuotes;
                sb.Append('\'');
                i++;
                continue;
            }

            if (inQuotes)
            {
                sb.Append(c);
                i++;
                continue;
            }

            char lower = char.ToLowerInvariant(c);
            if (lower is 'y' or 'm' or 'd' or 'h' or 's')
            {
                int start = i;
                while (i < clean.Length && char.ToLowerInvariant(clean[i]) == lower) i++;
                int count = i - start;

                if (lower == 'y') sb.Append(count >= 4 ? "yyyy" : "yy");
                else if (lower == 'd') sb.Append(count >= 4 ? "dddd" : (count == 3 ? "ddd" : (count == 2 ? "dd" : "d")));
                else if (lower == 'h') { sawHour = true; sb.Append(count >= 2 ? "HH" : "H"); }
                else if (lower == 's') sb.Append(count >= 2 ? "ss" : "s");
                else if (lower == 'm')
                {
                    bool isMinute = sawHour || (i < clean.Length && clean[i] == ':');
                    if (isMinute) sb.Append(count >= 2 ? "mm" : "m");
                    else sb.Append(count >= 4 ? "MMMM" : (count == 3 ? "MMM" : (count == 2 ? "MM" : "M")));
                }

                continue;
            }

            if (c == ';') break;
            if (c == '/' || c == '-') sb.Append('\'').Append(c).Append('\'');
            else sb.Append(c);
            i++;
        }

        return sb.ToString();
    }

    public static DateTime? SerialToDateTime(double serial)
    {
        if (serial < 0 || serial > 2958465)
        {
            return null;
        }

        try
        {
            var baseDate = new DateTime(1899, 12, 30);
            return baseDate.AddDays(serial);
        }
        catch
        {
            return null;
        }
    }
}

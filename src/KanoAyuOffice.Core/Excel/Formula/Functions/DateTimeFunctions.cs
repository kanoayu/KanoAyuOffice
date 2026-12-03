namespace KanoAyuOffice.Core.Excel.Formula.Functions;

public static class DateTimeFunctions
{
    public static void RegisterAll()
    {
        FunctionRegistry.Register("TODAY", (_, _) =>
            FormulaValue.FromNumber(FormulaValue.DateTimeToSerial(DateTime.Today), FormulaDisplayHint.Date));
        FunctionRegistry.Register("NOW", (_, _) =>
            FormulaValue.FromNumber(FormulaValue.DateTimeToSerial(DateTime.Now), FormulaDisplayHint.DateTime));
        FunctionRegistry.Register("DATE", EvalDate);
        FunctionRegistry.Register("DATA", EvalDate); // 既存テスト互換エイリアス
        FunctionRegistry.Register("TIME", EvalTime);
        FunctionRegistry.Register("DATEVALUE", EvalDateValue);
        FunctionRegistry.Register("TIMEVALUE", EvalTimeValue);
        FunctionRegistry.Register("YEAR", (a, c) => ExtractPart(a, c, dt => dt.Year));
        FunctionRegistry.Register("MONTH", (a, c) => ExtractPart(a, c, dt => dt.Month));
        FunctionRegistry.Register("DAY", (a, c) => ExtractPart(a, c, dt => dt.Day));
        FunctionRegistry.Register("HOUR", EvalHour);
        FunctionRegistry.Register("MINUTE", EvalMinute);
        FunctionRegistry.Register("SECOND", EvalSecond);
        FunctionRegistry.Register("WEEKDAY", EvalWeekday);
        FunctionRegistry.Register("WEEKNUM", EvalWeekNum);
        FunctionRegistry.Register("ISOWEEKNUM", EvalIsoWeekNum);
        FunctionRegistry.Register("EDATE", (a, c) => AddMonthsHelper(a, c, false));
        FunctionRegistry.Register("EOMONTH", (a, c) => AddMonthsHelper(a, c, true));
        FunctionRegistry.Register("DATEDIF", EvalDateDif);
        FunctionRegistry.Register("DAYS", EvalDays);
        FunctionRegistry.Register("DAYS360", EvalDays360);
        FunctionRegistry.Register("NETWORKDAYS", EvalNetworkDays);
        FunctionRegistry.Register("NETWORKDAYS.INTL", EvalNetworkDaysIntl);
        FunctionRegistry.Register("WORKDAY", EvalWorkday);
        FunctionRegistry.Register("WORKDAY.INTL", EvalWorkdayIntl);
        FunctionRegistry.Register("YEARFRAC", EvalYearFrac);
    }

    private static FormulaValue EvalDate(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 3) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double yd) ||
            !FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double md) ||
            !FunctionRegistry.ToScalar(args[2], ctx).TryGetNumber(out double dd))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        int y = (int)yd;
        int m = (int)md;
        int d = (int)dd;
        if (y < 0 || y >= 10000) return FormulaValue.FromError(FormulaErrorKind.Num);
        if (y < 1900) y += 1900;
        if (y < 100) y += 2000;

        try
        {
            var dt = new DateTime(y, 1, 1).AddMonths(m - 1).AddDays(d - 1);
            return FormulaValue.FromNumber(FormulaValue.DateTimeToSerial(dt), FormulaDisplayHint.Date);
        }
        catch
        {
            return FormulaValue.FromError(FormulaErrorKind.Num);
        }
    }

    private static FormulaValue EvalTime(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 3) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FunctionRegistry.ToScalar(args[0], ctx).TryGetNumber(out double hd) ||
            !FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double md) ||
            !FunctionRegistry.ToScalar(args[2], ctx).TryGetNumber(out double sd))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        double totalSeconds = ((int)hd * 3600.0) + ((int)md * 60.0) + (int)sd;
        if (totalSeconds < 0) return FormulaValue.FromError(FormulaErrorKind.Num);
        double frac = (totalSeconds % 86400.0) / 86400.0;
        return FormulaValue.FromNumber(frac, FormulaDisplayHint.Time);
    }

    private static FormulaValue EvalDateValue(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        var val = FunctionRegistry.ToScalar(args[0], ctx);
        if (!FormulaValue.TryParseDateOrSerial(val, out var dt)) return FormulaValue.FromError(FormulaErrorKind.Value);
        return FormulaValue.FromNumber(Math.Floor(FormulaValue.DateTimeToSerial(dt)));
    }

    private static FormulaValue EvalTimeValue(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        var val = FunctionRegistry.ToScalar(args[0], ctx);
        if (TimeSpan.TryParse(val.AsString(), out var ts))
        {
            return FormulaValue.FromNumber(ts.TotalDays % 1.0);
        }

        if (FormulaValue.TryParseDateOrSerial(val, out var dt))
        {
            return FormulaValue.FromNumber(dt.TimeOfDay.TotalDays);
        }

        return FormulaValue.FromError(FormulaErrorKind.Value);
    }

    private static FormulaValue ExtractPart(List<FormulaValue> args, FormulaContext ctx, Func<DateTime, int> picker)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        var val = FunctionRegistry.ToScalar(args[0], ctx);
        if (!FormulaValue.TryParseDateOrSerial(val, out var dt)) return FormulaValue.FromError(FormulaErrorKind.Value);
        return FormulaValue.FromNumber(picker(dt));
    }

    private static FormulaValue EvalHour(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        var val = FunctionRegistry.ToScalar(args[0], ctx);
        if (TimeSpan.TryParse(val.AsString(), out var ts)) return FormulaValue.FromNumber(ts.Hours);
        if (FormulaValue.TryParseDateOrSerial(val, out var dt)) return FormulaValue.FromNumber(dt.Hour);
        return FormulaValue.FromError(FormulaErrorKind.Value);
    }

    private static FormulaValue EvalMinute(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        var val = FunctionRegistry.ToScalar(args[0], ctx);
        if (TimeSpan.TryParse(val.AsString(), out var ts)) return FormulaValue.FromNumber(ts.Minutes);
        if (FormulaValue.TryParseDateOrSerial(val, out var dt)) return FormulaValue.FromNumber(dt.Minute);
        return FormulaValue.FromError(FormulaErrorKind.Value);
    }

    private static FormulaValue EvalSecond(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        var val = FunctionRegistry.ToScalar(args[0], ctx);
        if (TimeSpan.TryParse(val.AsString(), out var ts)) return FormulaValue.FromNumber(ts.Seconds);
        if (FormulaValue.TryParseDateOrSerial(val, out var dt)) return FormulaValue.FromNumber(dt.Second);
        return FormulaValue.FromError(FormulaErrorKind.Value);
    }

    private static FormulaValue EvalWeekday(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FormulaValue.TryParseDateOrSerial(FunctionRegistry.ToScalar(args[0], ctx), out var dt))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        int returnType = args.Count >= 2 && FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double rt) ? (int)rt : 1;
        int dow = (int)dt.DayOfWeek; // Sun=0..Sat=6
        int res = returnType switch
        {
            1 or 17 => dow + 1,
            2 or 11 => ((dow + 6) % 7) + 1,
            3 => (dow + 6) % 7,
            12 => ((dow + 5) % 7) + 1,
            13 => ((dow + 4) % 7) + 1,
            14 => ((dow + 3) % 7) + 1,
            15 => ((dow + 2) % 7) + 1,
            16 => ((dow + 1) % 7) + 1,
            _ => -1
        };

        return res >= 0 ? FormulaValue.FromNumber(res) : FormulaValue.FromError(FormulaErrorKind.Num);
    }

    private static FormulaValue EvalWeekNum(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0 || !FormulaValue.TryParseDateOrSerial(FunctionRegistry.ToScalar(args[0], ctx), out var dt))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        int rt = args.Count >= 2 && FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double r) ? (int)r : 1;
        if (rt == 21) return FormulaValue.FromNumber(System.Globalization.ISOWeek.GetWeekOfYear(dt));
        var firstDay = rt == 2 || rt == 11 ? DayOfWeek.Monday : DayOfWeek.Sunday;
        int week = System.Globalization.CultureInfo.InvariantCulture.Calendar.GetWeekOfYear(
            dt, System.Globalization.CalendarWeekRule.FirstDay, firstDay);
        return FormulaValue.FromNumber(week);
    }

    private static FormulaValue EvalIsoWeekNum(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count == 0 || !FormulaValue.TryParseDateOrSerial(FunctionRegistry.ToScalar(args[0], ctx), out var dt))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        return FormulaValue.FromNumber(System.Globalization.ISOWeek.GetWeekOfYear(dt));
    }

    private static FormulaValue AddMonthsHelper(List<FormulaValue> args, FormulaContext ctx, bool endOfMonth)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FormulaValue.TryParseDateOrSerial(FunctionRegistry.ToScalar(args[0], ctx), out var dt) ||
            !FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double monthsD))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        var moved = dt.AddMonths((int)monthsD);
        if (endOfMonth)
        {
            moved = new DateTime(moved.Year, moved.Month, DateTime.DaysInMonth(moved.Year, moved.Month));
        }

        return FormulaValue.FromNumber(FormulaValue.DateTimeToSerial(moved), FormulaDisplayHint.Date);
    }

    private static FormulaValue EvalDateDif(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 3) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FormulaValue.TryParseDateOrSerial(FunctionRegistry.ToScalar(args[0], ctx), out var d1) ||
            !FormulaValue.TryParseDateOrSerial(FunctionRegistry.ToScalar(args[1], ctx), out var d2))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        d1 = d1.Date;
        d2 = d2.Date;
        if (d1 > d2) return FormulaValue.FromError(FormulaErrorKind.Num);

        string unit = FunctionRegistry.ToScalar(args[2], ctx).AsString().Trim().ToUpperInvariant();
        int years = d2.Year - d1.Year;
        if (d2.Month < d1.Month || (d2.Month == d1.Month && d2.Day < d1.Day)) years--;

        int totalMonths = (d2.Year - d1.Year) * 12 + (d2.Month - d1.Month);
        if (d2.Day < d1.Day) totalMonths--;

        return unit switch
        {
            "Y" => FormulaValue.FromNumber(years),
            "M" => FormulaValue.FromNumber(totalMonths),
            "D" => FormulaValue.FromNumber((d2 - d1).TotalDays),
            "YM" => FormulaValue.FromNumber(totalMonths - years * 12),
            "MD" => FormulaValue.FromNumber((d2 - d1.AddMonths(totalMonths)).TotalDays),
            "YD" => FormulaValue.FromNumber((d2 - d1.AddYears(years)).TotalDays),
            _ => FormulaValue.FromError(FormulaErrorKind.Num)
        };
    }

    private static FormulaValue EvalDays(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FormulaValue.TryParseDateOrSerial(FunctionRegistry.ToScalar(args[0], ctx), out var endDt) ||
            !FormulaValue.TryParseDateOrSerial(FunctionRegistry.ToScalar(args[1], ctx), out var startDt))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        return FormulaValue.FromNumber((endDt.Date - startDt.Date).TotalDays);
    }

    private static FormulaValue EvalDays360(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FormulaValue.TryParseDateOrSerial(FunctionRegistry.ToScalar(args[0], ctx), out var s) ||
            !FormulaValue.TryParseDateOrSerial(FunctionRegistry.ToScalar(args[1], ctx), out var e))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        bool euro = args.Count >= 3 && FunctionRegistry.ToScalar(args[2], ctx).TryGetBool(out bool b) && b;
        int d1 = s.Day, d2 = e.Day;
        if (euro)
        {
            if (d1 == 31) d1 = 30;
            if (d2 == 31) d2 = 30;
        }
        else
        {
            if (d1 == 31) d1 = 30;
            if (d2 == 31 && d1 == 30) d2 = 30;
        }

        return FormulaValue.FromNumber((e.Year - s.Year) * 360 + (e.Month - s.Month) * 30 + (d2 - d1));
    }

    private static FormulaValue EvalNetworkDays(List<FormulaValue> args, FormulaContext ctx)
    {
        return ComputeNetworkDays(args, ctx, 1, 2);
    }

    private static FormulaValue EvalNetworkDaysIntl(List<FormulaValue> args, FormulaContext ctx)
    {
        int weekendCode = args.Count >= 3 && FunctionRegistry.ToScalar(args[2], ctx).TryGetNumber(out double wc) ? (int)wc : 1;
        return ComputeNetworkDays(args, ctx, weekendCode, 3);
    }

    private static FormulaValue ComputeNetworkDays(List<FormulaValue> args, FormulaContext ctx, int weekendCode, int holidayIdx)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FormulaValue.TryParseDateOrSerial(FunctionRegistry.ToScalar(args[0], ctx), out var d1) ||
            !FormulaValue.TryParseDateOrSerial(FunctionRegistry.ToScalar(args[1], ctx), out var d2))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        var holidays = CollectHolidays(args, holidayIdx, ctx);
        var weekend = GetWeekendSet(weekendCode);

        int sign = d1.Date <= d2.Date ? 1 : -1;
        var cur = d1.Date;
        var end = d2.Date;
        int count = 0;

        while (true)
        {
            if (!weekend.Contains(cur.DayOfWeek) && !holidays.Contains(cur))
            {
                count += sign;
            }

            if (cur == end) break;
            cur = cur.AddDays(sign);
        }

        return FormulaValue.FromNumber(count);
    }

    private static FormulaValue EvalWorkday(List<FormulaValue> args, FormulaContext ctx)
    {
        return ComputeWorkday(args, ctx, 1, 2);
    }

    private static FormulaValue EvalWorkdayIntl(List<FormulaValue> args, FormulaContext ctx)
    {
        int weekendCode = args.Count >= 3 && FunctionRegistry.ToScalar(args[2], ctx).TryGetNumber(out double wc) ? (int)wc : 1;
        return ComputeWorkday(args, ctx, weekendCode, 3);
    }

    private static FormulaValue ComputeWorkday(List<FormulaValue> args, FormulaContext ctx, int weekendCode, int holidayIdx)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FormulaValue.TryParseDateOrSerial(FunctionRegistry.ToScalar(args[0], ctx), out var start) ||
            !FunctionRegistry.ToScalar(args[1], ctx).TryGetNumber(out double daysD))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        int targetDays = (int)daysD;
        var holidays = CollectHolidays(args, holidayIdx, ctx);
        var weekend = GetWeekendSet(weekendCode);
        var cur = start.Date;
        int dir = targetDays >= 0 ? 1 : -1;
        int remaining = Math.Abs(targetDays);

        while (remaining > 0)
        {
            cur = cur.AddDays(dir);
            if (!weekend.Contains(cur.DayOfWeek) && !holidays.Contains(cur))
            {
                remaining--;
            }
        }

        return FormulaValue.FromNumber(FormulaValue.DateTimeToSerial(cur), FormulaDisplayHint.Date);
    }

    private static FormulaValue EvalYearFrac(List<FormulaValue> args, FormulaContext ctx)
    {
        if (args.Count < 2) return FormulaValue.FromError(FormulaErrorKind.Value);
        if (!FormulaValue.TryParseDateOrSerial(FunctionRegistry.ToScalar(args[0], ctx), out var d1) ||
            !FormulaValue.TryParseDateOrSerial(FunctionRegistry.ToScalar(args[1], ctx), out var d2))
        {
            return FormulaValue.FromError(FormulaErrorKind.Value);
        }

        int basis = args.Count >= 3 && FunctionRegistry.ToScalar(args[2], ctx).TryGetNumber(out double b) ? (int)b : 0;
        double days = Math.Abs((d2.Date - d1.Date).TotalDays);
        double denom = basis switch
        {
            2 => 360.0,
            3 => 365.0,
            _ => 365.25
        };

        return FormulaValue.FromNumber(days / denom);
    }

    private static HashSet<DateTime> CollectHolidays(List<FormulaValue> args, int idx, FormulaContext ctx)
    {
        var set = new HashSet<DateTime>();
        if (args.Count <= idx || args[idx].IsOmitted) return set;

        foreach (var item in FunctionRegistry.FlattenValues(new[] { args[idx] }, ctx))
        {
            if (FormulaValue.TryParseDateOrSerial(item, out var dt))
            {
                set.Add(dt.Date);
            }
        }

        return set;
    }

    private static HashSet<DayOfWeek> GetWeekendSet(int code)
    {
        return code switch
        {
            2 => new HashSet<DayOfWeek> { DayOfWeek.Sunday, DayOfWeek.Monday },
            3 => new HashSet<DayOfWeek> { DayOfWeek.Monday, DayOfWeek.Tuesday },
            4 => new HashSet<DayOfWeek> { DayOfWeek.Tuesday, DayOfWeek.Wednesday },
            5 => new HashSet<DayOfWeek> { DayOfWeek.Wednesday, DayOfWeek.Thursday },
            6 => new HashSet<DayOfWeek> { DayOfWeek.Thursday, DayOfWeek.Friday },
            7 => new HashSet<DayOfWeek> { DayOfWeek.Friday, DayOfWeek.Saturday },
            11 => new HashSet<DayOfWeek> { DayOfWeek.Sunday },
            12 => new HashSet<DayOfWeek> { DayOfWeek.Monday },
            13 => new HashSet<DayOfWeek> { DayOfWeek.Tuesday },
            14 => new HashSet<DayOfWeek> { DayOfWeek.Wednesday },
            15 => new HashSet<DayOfWeek> { DayOfWeek.Thursday },
            16 => new HashSet<DayOfWeek> { DayOfWeek.Friday },
            17 => new HashSet<DayOfWeek> { DayOfWeek.Saturday },
            _ => new HashSet<DayOfWeek> { DayOfWeek.Saturday, DayOfWeek.Sunday }
        };
    }
}

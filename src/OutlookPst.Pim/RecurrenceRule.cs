using System;
using System.Collections.Generic;
using System.Linq;
using System.Numerics;
using OutlookPst.Messaging;

namespace OutlookPst.Pim;

/// <summary>The occurrence a rule starts from, and the zones its times are in.</summary>
/// <param name="Utc">When it starts.</param>
/// <param name="Zone">The zone the series is laid out in.</param>
/// <param name="ZoneId">The TZID of the start.</param>
/// <param name="Home">The zone of the calendar, for a time in no zone or an unknown one; null is UTC.</param>
internal readonly record struct SeriesStart(DateTime Utc, PstTimeZone Zone, string? ZoneId, TimeZoneInfo? Home)
{
    /// <summary>When it starts, by the clocks of its zone.</summary>
    public DateTime Local { get; } = Zone.ToLocal(Utc);
}

/// <summary>
/// Reads the recurrence rule of an event or task (RRULE, RFC 5545 3.3.10) and says it as a pattern of a PST: every n
/// days; every n weeks on some weekdays; or every n months or years on the day of the month the series starts on, or on
/// the first to fourth or last of some weekdays.
/// </summary>
internal sealed class RecurrenceRule
{
    private const RecurrenceDays EveryDay = (RecurrenceDays)0x7F;

    private readonly SeriesStart _start;
    private readonly Recurrence _pattern = new() { FirstDayOfWeek = DayOfWeek.Monday }; // what a rule without WKST means
    private bool _hasFrequency;

    // The parts of the rule that pick days within its period.
    private RecurrenceDays _days;
    private int? _dayPosition;      // the number in BYDAY=2TU
    private int? _setPosition;      // BYSETPOS
    private List<int>? _monthDays;
    private List<int>? _months;

    private RecurrenceRule(SeriesStart start) => _start = start;

    /// <summary>
    /// Null for a rule a PST cannot hold, so that it does not become another one: the event then keeps its first
    /// occurrence.
    /// </summary>
    public static Recurrence? Parse(string value, SeriesStart start)
    {
        var rule = new RecurrenceRule(start);
        foreach (var part in value.Split(';'))
        {
            int eq = part.IndexOf('=');
            if (eq > 0 && !rule.Read(part[..eq].Trim().ToUpperInvariant(), part[(eq + 1)..].Trim())) return null;
        }
        return rule._hasFrequency && rule.ToPattern() && rule._pattern.Interval <= LongestInterval(rule._pattern.Frequency) ? rule._pattern : null;
    }

    // The largest interval a series may have: 999 days, 99 weeks or 99 months (Period, MS-OXOCAL 2.2.1.44.1). It names
    // none for years; RecurrenceBuilder writes up to 999.
    private static int LongestInterval(RecurrenceFrequency frequency) =>
        frequency is RecurrenceFrequency.Daily or RecurrenceFrequency.Yearly ? 999 : 99;

    // ----- The parts of the rule -----

    // Takes a part of the rule. False when a PST has nothing for it.
    private bool Read(string key, string value)
    {
        switch (key)
        {
            case "FREQ": return ReadFrequency(value);
            case "INTERVAL": return ReadInterval(value);
            case "COUNT":
                if (IcalValues.TryParseInt(value, out int count) && count > 0)
                {
                    _pattern.End = RecurrenceEnd.AfterCount;
                    _pattern.Count = count;
                }
                return true;
            case "UNTIL":
                ReadUntil(value);
                return true;
            case "BYDAY": return ParseByDay(value, out _days, out _dayPosition);
            case "BYSETPOS":
                // One position, which BYDAY then needs no number for. Several ("the first and the last")
                // are more than a PST can say.
                if (value.Contains(',')) return false;
                if (IcalValues.TryParseInt(value, out int position) && position != 0) _setPosition = position;
                return true;
            case "BYMONTHDAY":
                _monthDays = ParseNumbers(value);
                return _monthDays != null;
            case "BYMONTH":
                _months = ParseNumbers(value);
                return _months != null && _months.All(m => m is >= 1 and <= 12);
            // The time of day is that of the start; a rule that gives others has several times a day.
            case "BYHOUR": return IsNumber(value, _start.Local.Hour);
            case "BYMINUTE": return IsNumber(value, _start.Local.Minute);
            case "BYSECOND": return IsNumber(value, _start.Local.Second);
            case "BYYEARDAY":
            case "BYWEEKNO":
                return false;
            case "WKST":
                _pattern.FirstDayOfWeek = ParseDay(value) ?? _pattern.FirstDayOfWeek;
                return true;
            default: return true;
        }
    }

    private static bool IsNumber(string value, int expected) => IcalValues.TryParseInt(value, out int number) && number == expected;

    private bool ReadFrequency(string value)
    {
        RecurrenceFrequency? frequency = value.ToUpperInvariant() switch
        {
            "DAILY" => RecurrenceFrequency.Daily,
            "WEEKLY" => RecurrenceFrequency.Weekly,
            "MONTHLY" => RecurrenceFrequency.Monthly,
            "YEARLY" => RecurrenceFrequency.Yearly,
            _ => null, // HOURLY, MINUTELY, SECONDLY or no frequency at all
        };
        if (frequency == null) return false;
        _pattern.Frequency = frequency.Value;
        _hasFrequency = true;
        return true;
    }

    private bool ReadInterval(string value)
    {
        if (IcalValues.TryParseInt(value, out int interval) && interval > 0) _pattern.Interval = interval;
        else if (value.Length > 9 && value.All(char.IsAsciiDigit)) return false; // more than an int holds
        return true;
    }

    // A floating end is in the zone of the start. An end that cannot be read ends nothing: the series goes on rather
    // than stop on the day it was imported.
    private void ReadUntil(string value)
    {
        if (!IcalTime.TryParse(value, _start.ZoneId, _start.Home, out var until, out bool wholeDay)
            && !IcalTime.TryParse(value.Replace("-", string.Empty).Replace(":", string.Empty), _start.ZoneId, _start.Home, out until, out wholeDay))
            return;

        _pattern.End = RecurrenceEnd.ByDate;
        _pattern.UntilUtc = until;
        // A PST ends a series by the day. When the time is before that of the occurrence on its day, that occurrence is
        // past the end, and the day before is the last one.
        DateTime local = _start.Zone.ToLocal(until);
        if (!wholeDay && local.TimeOfDay < _start.Local.TimeOfDay && local.Date > _start.Local.Date)
            _pattern.UntilUtc = _start.Zone.ToUtc(local.Date.AddDays(-1).AddHours(12));
    }

    // ----- What they pick, as a pattern -----

    private bool Yearly => _pattern.Frequency == RecurrenceFrequency.Yearly;

    // Says what the parts of the rule pick as a pattern of a PST. False for a rule that is none.
    private bool ToPattern()
    {
        // Every month is no limit; but a yearly rule has a day in each month it names.
        if (!Yearly && _months is { Count: 12 }) _months = null;

        if (_pattern.Frequency is RecurrenceFrequency.Daily or RecurrenceFrequency.Weekly) return InDaysOrWeeks();
        bool holds = _days != RecurrenceDays.None ? OnWeekdays()
            : _monthDays != null ? OnMonthDays(_monthDays)
            // The first or last of the one day a period has is that day.
            : _setPosition is null || (_setPosition is 1 or -1 && (!Yearly || _months is null or { Count: 1 }));
        return holds && (_months == null || InMonths(_months));
    }

    private bool InDaysOrWeeks()
    {
        if (_months != null || _monthDays != null || _dayPosition.HasValue) return false;
        bool daily = _pattern.Frequency == RecurrenceFrequency.Daily;
        // The first or last of the one day a period has is that day.
        bool oneDay = daily || BitOperations.PopCount((uint)_days) <= 1;
        if (_setPosition.HasValue && !(oneDay && _setPosition is 1 or -1)) return false;
        if (daily) return _days is RecurrenceDays.None or EveryDay || EveryWeek();
        _pattern.Days = _days;
        return true;
    }

    // On the first to fourth or last of some weekdays of a month.
    private bool OnWeekdays()
    {
        if (_monthDays != null) return false; // Friday the 13th
        int? position = _dayPosition;
        if (position.HasValue)
        {
            // "The first Monday and the first Tuesday" are two days, where a PST takes the earlier.
            if (BitOperations.PopCount((uint)_days) > 1 || _setPosition is not (null or 1 or -1)) return false;
        }
        else
        {
            position = _setPosition;
            if (position == null) return _months == null && EveryWeek(); // every Monday of the month
            // BYSETPOS counts through the year of a yearly rule, not through each of its months.
            if (Yearly && _months is { Count: > 1 }) return false;
        }
        // There is not always a fifth, and a PST knows no second to last.
        if (position is not (-1 or 1 or 2 or 3 or 4)) return false;
        // Without a month it counts through the year: its first Monday is one of January, its last one of December.
        if (Yearly && _months == null && _start.Local.Month != (position > 0 ? 1 : 12)) return false;
        _pattern.WeekOfMonth = position == -1 ? 5 : position.Value;
        _pattern.Days = _days;
        return true;
    }

    // On the day of the month the series starts on, or on the last.
    private bool OnMonthDays(List<int> days)
    {
        bool oneMonth = !Yearly || _months is { Count: 1 };
        // The last of the days 28 to 31 a month has is its last day.
        bool lastDay = days.Count == 1 ? days[0] == -1
            : _setPosition == -1 && oneMonth && days.Count == 4 && days.All(d => d is >= 28 and <= 31);
        if (days.Count == 1 && _setPosition.HasValue && !(oneMonth && _setPosition is 1 or -1)) return false;
        if (lastDay)
        {
            _pattern.WeekOfMonth = 5;
            _pattern.Days = EveryDay;
        }
        else if (days.Count != 1 || days[0] != _start.Local.Day)
        {
            return false;
        }

        // A yearly rule with a day and no month has that day in every month.
        if (!Yearly || _months != null) return true;
        if (_pattern.Interval != 1) return false;
        _pattern.Frequency = RecurrenceFrequency.Monthly;
        return true;
    }

    // Every day, or every month, on some weekdays is every week on them, when none is left out in between.
    private bool EveryWeek()
    {
        if (_pattern.Interval != 1) return false;
        _pattern.Frequency = RecurrenceFrequency.Weekly;
        _pattern.Days = _days;
        return true;
    }

    // Limits a monthly or yearly rule to some months: one is every year, and several are every n months when they
    // are as far apart from each other, over the turn of the year too (March and September).
    private bool InMonths(List<int> months)
    {
        if (!months.Contains(_start.Local.Month)) return false;
        bool monthly = _pattern.Frequency == RecurrenceFrequency.Monthly;
        // Every twelfth month is every year; any other interval of a monthly rule may pass over the months.
        if (monthly && _pattern.Interval != 1) return months.Count == 1 && _pattern.Interval % 12 == 0;
        if (months.Count == 1)
        {
            _pattern.Frequency = RecurrenceFrequency.Yearly;
            return true;
        }
        int step = 12 / months.Count;
        if (_pattern.Interval != 1 || 12 % months.Count != 0 || months.Any(m => (m - _start.Local.Month) % step != 0)) return false;
        _pattern.Frequency = RecurrenceFrequency.Monthly;
        _pattern.Interval = step;
        return true;
    }

    // The different numbers of a list; null when one of them is none.
    private static List<int>? ParseNumbers(string value)
    {
        var numbers = new List<int>();
        foreach (var token in value.Split(','))
        {
            if (!IcalValues.TryParseInt(token, out int number)) return null;
            if (!numbers.Contains(number)) numbers.Add(number);
        }
        return numbers;
    }

    // The weekdays of BYDAY, and the position they share ("2TU" is the second Tuesday). False when they
    // have different positions: BYDAY=1MO,3MO.
    private static bool ParseByDay(string value, out RecurrenceDays days, out int? position)
    {
        days = RecurrenceDays.None;
        position = null;
        bool first = true;
        foreach (var token in value.Split(','))
        {
            string t = token.Trim().ToUpperInvariant();
            if (t.Length < 2) continue;
            var day = ParseDay(t[^2..]);
            if (day == null) continue;
            days |= (RecurrenceDays)(1 << (int)day.Value);
            int? n = t.Length > 2 && IcalValues.TryParseInt(t[..^2], out int number) ? number : null;
            if (first) position = n;
            else if (n != position) return false;
            first = false;
        }
        return true;
    }

    private static DayOfWeek? ParseDay(string value) => value.Trim().ToUpperInvariant() switch
    {
        "SU" => DayOfWeek.Sunday,
        "MO" => DayOfWeek.Monday,
        "TU" => DayOfWeek.Tuesday,
        "WE" => DayOfWeek.Wednesday,
        "TH" => DayOfWeek.Thursday,
        "FR" => DayOfWeek.Friday,
        "SA" => DayOfWeek.Saturday,
        _ => null,
    };
}

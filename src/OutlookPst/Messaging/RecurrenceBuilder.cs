using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;

namespace OutlookPst.Messaging;

/// <summary>
/// Builds the binary value of PidLidAppointmentRecur (MS-OXOCAL 2.2.1.44): a RecurrencePattern
/// followed by the AppointmentRecurrencePattern fields. Supports daily, weekly, monthly and yearly
/// series (by day of the month or by "the second Tuesday"), an interval, a Never/AfterCount/ByDate
/// end, deleted occurrences and occurrences that were moved or renamed.
/// </summary>
/// <remarks>
/// Everything in the value is in the local time of the appointment's time zone: the pattern says
/// "at nine o'clock", and the zone says what that is in UTC on a given day.
/// </remarks>
internal static class RecurrenceBuilder
{
    private static readonly DateTime Epoch1601 = new DateTime(1601, 1, 1, 0, 0, 0, DateTimeKind.Unspecified);
    private const uint NeverEndDate = 0x5AE980DF;

    // The largest interval Outlook lets a series have. A rule that names more (INTERVAL=134217728) made the
    // period, counted in minutes or months, wrap around to zero.
    private const int MaxInterval = 999;

    // The last day a series can name: NeverEndDate, the last day of the year 4500 (MS-OXOCAL 2.2.1.44.1).
    private static readonly DateTime LastDate = new DateTime(4500, 12, 31, 0, 0, 0, DateTimeKind.Unspecified);

    // What the fields of the blob can count: exceptions, and the characters of a subject or location, whose 8-bit
    // copy gives its length with the terminating zero in 16 bits. A value past these would wrap, and the rest of the
    // blob would be read as a structure the text chose.
    private const int MaxExceptions = ushort.MaxValue;
    private const int MaxExceptionText = ushort.MaxValue - 1;

    private const ushort OverrideSubject = 0x0001;
    private const ushort OverrideLocation = 0x0010;

    /// <summary>Builds the PidLidAppointmentRecur blob for a series whose times are laid out in UTC.</summary>
    public static byte[] Build(Recurrence r, DateTime startUtc, DateTime endUtc) =>
        Build(r, startUtc, endUtc, PstTimeZone.Utc);

    /// <summary>
    /// Builds the PidLidAppointmentRecur blob for the given rule, the times of the first occurrence
    /// (UTC) and the time zone the series is laid out in.
    /// </summary>
    public static byte[] Build(Recurrence r, DateTime startUtc, DateTime endUtc, PstTimeZone zone) =>
        Build(r, startUtc, endUtc, zone, patternOnly: false);

    /// <summary>
    /// Builds the value of PidLidTaskRecurrence for a repeating task: the recurrence pattern alone,
    /// without the times of day and exceptions an appointment adds (MS-OXOTASK 2.2.2.2.15).
    /// </summary>
    /// <param name="r">The rule.</param>
    /// <param name="firstUtc">A time on the day of the first occurrence (UTC).</param>
    /// <param name="zone">The time zone that says which day that is.</param>
    public static byte[] BuildTaskPattern(Recurrence r, DateTime firstUtc, PstTimeZone zone) =>
        Build(r, firstUtc, firstUtc, zone, patternOnly: true);

    private static byte[] Build(Recurrence r, DateTime startUtc, DateTime endUtc, PstTimeZone zone, bool patternOnly)
    {
        if (r == null) throw new ArgumentNullException(nameof(r));
        if (zone == null) throw new ArgumentNullException(nameof(zone));

        DateTime start = zone.ToLocal(startUtc);
        int durationMinutes = (int)Math.Max(0, (endUtc - startUtc).TotalMinutes);
        int interval = Math.Clamp(r.Interval, 1, MaxInterval);
        uint dayMask = (uint)(r.Days != RecurrenceDays.None ? r.Days : (RecurrenceDays)(1 << (int)start.DayOfWeek));
        bool nth = r.WeekOfMonth > 0 && (r.Frequency == RecurrenceFrequency.Monthly || r.Frequency == RecurrenceFrequency.Yearly);

        ushort recurFrequency, patternType;
        uint period;
        byte[] patternTypeSpecific;
        switch (r.Frequency)
        {
            case RecurrenceFrequency.Daily:
                recurFrequency = 0x200A; patternType = 0x0000; period = (uint)(interval * 1440);
                patternTypeSpecific = Array.Empty<byte>();
                break;
            case RecurrenceFrequency.Weekly:
                recurFrequency = 0x200B; patternType = 0x0001; period = (uint)interval;
                patternTypeSpecific = BitConverter.GetBytes(dayMask);
                break;
            default: // Monthly, and Yearly as "every twelfth month"
                recurFrequency = r.Frequency == RecurrenceFrequency.Monthly ? (ushort)0x200C : (ushort)0x200D;
                period = (uint)(r.Frequency == RecurrenceFrequency.Monthly ? interval : interval * 12);
                if (nth)
                {
                    patternType = 0x0003;
                    patternTypeSpecific = BitConverter.GetBytes(dayMask).Concat(BitConverter.GetBytes((uint)Math.Min(r.WeekOfMonth, 5))).ToArray();
                }
                else
                {
                    patternType = 0x0002;
                    patternTypeSpecific = BitConverter.GetBytes((uint)start.Day);
                }
                break;
        }

        uint startDate = Minutes1601(start.Date);
        uint firstDateTime = FirstDateTime(r, start, period, startDate);

        uint endType;
        uint occurrenceCount;
        uint endDate;
        switch (r.End)
        {
            case RecurrenceEnd.AfterCount:
            {
                endType = 0x00002022;
                // Counted, not listed: a series may have hundreds of thousands of occurrences. One that would go
                // past the last day a series can name ends there, and says how many it has up to then.
                var (count, last) = CountOccurrences(Occurrences(r, start, dayMask, nth).Take(Math.Max(1, r.Count)), start.Date);
                occurrenceCount = count;
                endDate = Minutes1601(last);
                break;
            }
            case RecurrenceEnd.ByDate:
            {
                endType = 0x00002021;
                DateTime until = Until(r, zone);
                var (count, last) = CountOccurrences(Occurrences(r, start, dayMask, nth).TakeWhile(d => d <= until), start.Date);
                occurrenceCount = Math.Max(1, count);
                endDate = Minutes1601(last);
                break;
            }
            default:
                endType = 0x00002023;
                occurrenceCount = 0x0000000A;
                endDate = NeverEndDate;
                break;
        }

        // A moved occurrence is listed both as deleted (on its original day) and as modified (on its new day).
        // An original day is listed once however often it was changed, and there may be no more modified than deleted
        // occurrences (MS-OXOCAL 2.2.1.44.1), so of several changes to one day the last is kept.
        // The blob counts its exceptions in 16 bits: of more, the first are kept.
        var exceptions = r.Exceptions.GroupBy(e => zone.ToLocal(e.OriginalStartUtc).Date).Select(g => g.Last())
            .OrderBy(e => e.OriginalStartUtc).Take(MaxExceptions).ToList();
        var deletedDates = r.DeletedOccurrencesUtc.Select(d => zone.ToLocal(d).Date)
            .Concat(exceptions.Select(e => zone.ToLocal(e.OriginalStartUtc).Date))
            .Distinct().OrderBy(d => d).ToList();
        var modifiedDates = exceptions.Select(e => zone.ToLocal(e.StartUtc).Date).OrderBy(d => d).ToList();

        using var ms = new MemoryStream();
        using var w = new BinaryWriter(ms); // BinaryWriter is little-endian
        // RecurrencePattern
        w.Write((ushort)0x3004); // ReaderVersion
        w.Write((ushort)0x3004); // WriterVersion
        w.Write(recurFrequency);
        w.Write(patternType);
        w.Write((ushort)0x0000); // CalendarType
        w.Write(firstDateTime);
        w.Write(period);
        w.Write((uint)0);        // SlidingFlag
        w.Write(patternTypeSpecific);
        w.Write(endType);
        w.Write(occurrenceCount);
        w.Write((uint)r.FirstDayOfWeek);
        w.Write((uint)deletedDates.Count);
        foreach (var d in deletedDates) w.Write(Minutes1601(d));
        w.Write((uint)modifiedDates.Count);
        foreach (var d in modifiedDates) w.Write(Minutes1601(d));
        w.Write(startDate);
        w.Write(endDate);
        if (patternOnly)
        {
            w.Flush();
            return ms.ToArray();
        }
        // AppointmentRecurrencePattern
        w.Write((uint)0x00003006); // ReaderVersion2
        w.Write((uint)0x00003008); // WriterVersion2 (< 0x3009 => no ChangeHighlight blocks)
        w.Write((uint)start.TimeOfDay.TotalMinutes);                       // StartTimeOffset
        w.Write((uint)(start.TimeOfDay.TotalMinutes + durationMinutes));  // EndTimeOffset
        w.Write((ushort)exceptions.Count);
        foreach (var e in exceptions) WriteExceptionInfo(w, e, zone);
        w.Write((uint)0);        // ReservedBlock1Size
        foreach (var e in exceptions) WriteExtendedException(w, e, zone);
        w.Write((uint)0);        // ReservedBlock2Size
        w.Flush();
        return ms.ToArray();
    }

    /// <summary>
    /// Lists when the occurrences of a series start (UTC), from the first one on, ignoring its deleted
    /// and moved occurrences. Useful for finding the occurrence an exception belongs to.
    /// </summary>
    /// <param name="r">The rule.</param>
    /// <param name="startUtc">The start of the first occurrence (UTC).</param>
    /// <param name="zone">The time zone the series is laid out in.</param>
    /// <param name="maxCount">The most occurrences to return; a series without an end has no last one.</param>
    public static IReadOnlyList<DateTime> GetOccurrenceStartsUtc(Recurrence r, DateTime startUtc, PstTimeZone zone, int maxCount)
    {
        if (r == null) throw new ArgumentNullException(nameof(r));
        if (zone == null) throw new ArgumentNullException(nameof(zone));

        DateTime start = zone.ToLocal(startUtc);
        uint dayMask = (uint)(r.Days != RecurrenceDays.None ? r.Days : (RecurrenceDays)(1 << (int)start.DayOfWeek));
        bool nth = r.WeekOfMonth > 0 && (r.Frequency == RecurrenceFrequency.Monthly || r.Frequency == RecurrenceFrequency.Yearly);

        IEnumerable<DateTime> dates = Occurrences(r, start, dayMask, nth);
        if (r.End == RecurrenceEnd.AfterCount) dates = dates.Take(Math.Max(1, r.Count));
        if (r.End == RecurrenceEnd.ByDate)
        {
            DateTime until = Until(r, zone);
            dates = dates.TakeWhile(d => d <= until);
        }
        return dates.Take(Math.Max(0, maxCount)).Select(d => zone.ToUtc(d + start.TimeOfDay)).ToList();
    }

    // The last day (local) a series that ends by a date may have an occurrence on; "until the year 9999" is the
    // last day a series can name.
    private static DateTime Until(Recurrence r, PstTimeZone zone) =>
        r.UntilUtc >= LastDate ? LastDate : zone.ToLocal(r.UntilUtc).Date;

    // How many dates there are, and the last of them (the first occurrence when there are none).
    private static (uint Count, DateTime Last) CountOccurrences(IEnumerable<DateTime> dates, DateTime first)
    {
        uint count = 0;
        DateTime last = first;
        foreach (var day in dates)
        {
            count++;
            last = day;
        }
        return (count, last);
    }

    // ExceptionInfo: the new times, the original start and what else differs, with the strings in
    // the 8-bit form old readers use.
    private static void WriteExceptionInfo(BinaryWriter w, RecurrenceException e, PstTimeZone zone)
    {
        w.Write(Minutes1601(zone.ToLocal(e.StartUtc)));
        w.Write(Minutes1601(zone.ToLocal(e.EndUtc)));
        w.Write(Minutes1601(zone.ToLocal(e.OriginalStartUtc)));
        w.Write(OverrideFlags(e));
        if (e.Subject != null) WriteNarrow(w, e.Subject);
        if (e.Location != null) WriteNarrow(w, e.Location);
    }

    // ExtendedException: the same strings in Unicode, which is what Outlook shows.
    private static void WriteExtendedException(BinaryWriter w, RecurrenceException e, PstTimeZone zone)
    {
        w.Write((uint)0); // ReservedBlockEE1Size
        if (e.Subject == null && e.Location == null) return;

        w.Write(Minutes1601(zone.ToLocal(e.StartUtc)));
        w.Write(Minutes1601(zone.ToLocal(e.EndUtc)));
        w.Write(Minutes1601(zone.ToLocal(e.OriginalStartUtc)));
        if (e.Subject != null) WriteWide(w, e.Subject);
        if (e.Location != null) WriteWide(w, e.Location);
        w.Write((uint)0); // ReservedBlockEE2Size
    }

    private static ushort OverrideFlags(RecurrenceException e) =>
        (ushort)((e.Subject != null ? OverrideSubject : 0) | (e.Location != null ? OverrideLocation : 0));

    // Keeps an exception's subject or location short enough that its 16-bit length field cannot wrap; the narrow and
    // the wide copy cap the same string the same way, so the two stay in step.
    private static void WriteNarrow(BinaryWriter w, string text)
    {
        text = Fitted(text);
        byte[] bytes = Encoding.ASCII.GetBytes(text); // anything outside ASCII becomes '?'; the Unicode copy is exact
        w.Write((ushort)(bytes.Length + 1));
        w.Write((ushort)bytes.Length);
        w.Write(bytes);
    }

    private static void WriteWide(BinaryWriter w, string text)
    {
        text = Fitted(text);
        w.Write((ushort)text.Length);
        w.Write(Encoding.Unicode.GetBytes(text));
    }

    // A subject or location longer than its length field counts is cut, not where a surrogate pair is split.
    private static string Fitted(string text)
    {
        if (text.Length <= MaxExceptionText) return text;
        int length = char.IsHighSurrogate(text[MaxExceptionText - 1]) ? MaxExceptionText - 1 : MaxExceptionText;
        return text.Substring(0, length);
    }

    private static uint Minutes1601(DateTime local) =>
        (uint)(DateTime.SpecifyKind(local, DateTimeKind.Unspecified) - Epoch1601).TotalMinutes;

    private static uint FirstDateTime(Recurrence r, DateTime start, uint period, uint startDate)
    {
        switch (r.Frequency)
        {
            case RecurrenceFrequency.Daily:
                return startDate % period;
            case RecurrenceFrequency.Weekly:
                return Minutes1601(WeekStart(start.Date, r.FirstDayOfWeek)) % (period * 10080);
            default: // Monthly / Yearly
                int monthsSince1601 = (start.Year - 1601) * 12 + (start.Month - 1);
                return Minutes1601(Epoch1601.AddMonths((int)(monthsSince1601 % period)));
        }
    }

    private static DateTime WeekStart(DateTime date, DayOfWeek firstDayOfWeek) =>
        date.AddDays(-(((int)date.DayOfWeek - (int)firstDayOfWeek + 7) % 7));

    // The dates (local, at midnight) the pattern produces, from the first occurrence on: at least that one, and
    // none after the last day a series can name.
    private static IEnumerable<DateTime> Occurrences(Recurrence r, DateTime start, uint dayMask, bool nth)
    {
        bool any = false;
        foreach (var day in AllOccurrences(r, start, dayMask, nth))
        {
            if (day > LastDate) break;
            any = true;
            yield return day;
        }

        if (!any) yield return start.Date;
    }

    // Every series ends at the last day a series can name at the latest, so the dates are never endless: a daily
    // series from today has about 900,000.
    private static IEnumerable<DateTime> AllOccurrences(Recurrence r, DateTime start, uint dayMask, bool nth)
    {
        int interval = Math.Clamp(r.Interval, 1, MaxInterval);
        DateTime first = start.Date;

        switch (r.Frequency)
        {
            case RecurrenceFrequency.Daily:
                for (DateTime day = first; day <= LastDate; day = day.AddDays(interval)) yield return day;
                yield break;

            case RecurrenceFrequency.Weekly:
                for (DateTime week = WeekStart(first, r.FirstDayOfWeek); week <= LastDate; week = week.AddDays(7 * interval))
                {
                    for (int d = 0; d < 7; d++)
                    {
                        DateTime day = week.AddDays(d);
                        if (day < first || (dayMask & (1u << (int)day.DayOfWeek)) == 0) continue;
                        yield return day;
                    }
                }
                yield break;

            default:
                int step = r.Frequency == RecurrenceFrequency.Monthly ? interval : interval * 12;
                for (var month = new DateTime(first.Year, first.Month, 1); month <= LastDate; month = month.AddMonths(step))
                {
                    DateTime day = nth
                        ? NthWeekday(month, dayMask, Math.Min(r.WeekOfMonth, 5))
                        : month.AddDays(Math.Min(start.Day, DateTime.DaysInMonth(month.Year, month.Month)) - 1);
                    if (day >= first) yield return day;
                }
                yield break;
        }
    }

    // The n-th day of the month that is one of the weekdays in the mask; 5 means the last one.
    private static DateTime NthWeekday(DateTime month, uint dayMask, int n)
    {
        var matches = new List<DateTime>();
        for (int d = 0; d < DateTime.DaysInMonth(month.Year, month.Month); d++)
        {
            DateTime day = month.AddDays(d);
            if ((dayMask & (1u << (int)day.DayOfWeek)) != 0) matches.Add(day);
        }
        if (matches.Count == 0) return month;
        return n >= 5 || n > matches.Count ? matches[matches.Count - 1] : matches[n - 1];
    }
}

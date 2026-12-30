using System;
using System.Globalization;
using System.Text;
using OutlookPst.Messaging;

namespace OutlookPst.Pim;

/// <summary>The times, time zones and durations of iCalendar, as a PST can hold them.</summary>
internal static class IcalTime
{
    // The first time a PST can hold (its times count from 1601) and the last day of Outlook's calendar.
    private static readonly DateTime FirstTime = new(1601, 1, 1, 0, 0, 0, DateTimeKind.Utc);
    private static readonly DateTime LastTime = new(4500, 12, 31, 23, 59, 59, DateTimeKind.Utc);
    private static readonly TimeSpan LongestDuration = LastTime - FirstTime;

    /// <inheritdoc cref="TryParse(string, string?, TimeZoneInfo?, out DateTime, out bool)"/>
    public static bool TryParse(ContentLine line, TimeZoneInfo? home, out DateTime utc, out bool dateOnly) =>
        TryParse(line.Value, line.Param("TZID"), home, out utc, out dateOnly);

    /// <summary>
    /// Reads a time. It ends in Z when it is UTC; otherwise it is local to the zone named in TZID, or, without one or
    /// with one the system does not know, to the zone of the calendar (<paramref name="home"/>; UTC when there is none).
    /// A value of eight digits is a date: its midnight in that zone.
    /// </summary>
    /// <returns>False for a value that is no time, or a time before the first one a PST can hold.</returns>
    public static bool TryParse(string value, string? zoneId, TimeZoneInfo? home, out DateTime utc, out bool dateOnly)
    {
        string v = value.Trim();
        dateOnly = v.Length == 8 && v.IndexOf('T') < 0;
        utc = default;

        if (IsUtc(v))
        {
            if (!DateTime.TryParseExact(v, "yyyyMMdd'T'HHmmss'Z'", CultureInfo.InvariantCulture,
                DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal, out utc))
                return false;
            return InRange(ref utc);
        }

        if (!DateTime.TryParseExact(v, dateOnly ? "yyyyMMdd" : "yyyyMMdd'T'HHmmss", CultureInfo.InvariantCulture, DateTimeStyles.None, out var local))
            return false;
        utc = local;
        // Outside the range the zone no longer matters, and inside it the conversion below cannot
        // leave what a DateTime holds.
        if (!InRange(ref utc)) return false;
        if (utc == LastTime) return true;

        var zone = ZoneOf(zoneId, home);
        if (zone == null) return true;
        utc = ToUtc(local, zone);
        return InRange(ref utc);
    }

    private static DateTime ToUtc(DateTime local, TimeZoneInfo zone)
    {
        if (!zone.IsInvalidTime(local)) return TimeZoneInfo.ConvertTimeToUtc(local, zone);
        // A time the clocks skip over is read with the offset in force before the gap (RFC 5545 3.3.5): 02:30 on the
        // night the clocks go from 02:00 to 03:00 is 03:30. Most gaps are an hour, some are two, and a zone that moved
        // across the date line skipped a day.
        DateTime before = local;
        for (int i = 0; i < 3 && zone.IsInvalidTime(before); i++) before = before.AddDays(-1);
        return local - zone.GetUtcOffset(before);
    }

    /// <summary>Whether a value is a time in UTC.</summary>
    public static bool IsUtc(string value) => value.Trim().EndsWith("Z", StringComparison.OrdinalIgnoreCase);

    /// <summary>
    /// The zone a time without Z is in: the one its TZID names, and the zone of the calendar when it names none or one
    /// the system does not know. Null is UTC.
    /// </summary>
    public static TimeZoneInfo? ZoneOf(string? zoneId, TimeZoneInfo? home)
    {
        if (IsUtcName(zoneId)) return null;
        return FindZone(zoneId) ?? home;
    }

    /// <summary>
    /// The midnight some days after a date: an all-day event that gives no end ends at the end of its day, also on a day
    /// of 23 or 25 hours.
    /// </summary>
    public static DateTime? DaysLater(ContentLine date, TimeZoneInfo? home, int days)
    {
        if (!DateTime.TryParseExact(date.Value.Trim(), "yyyyMMdd", CultureInfo.InvariantCulture, DateTimeStyles.None, out var day)
            || day > LastTime.AddDays(-days))
            return null;
        string later = day.AddDays(days).ToString("yyyyMMdd", CultureInfo.InvariantCulture);
        return TryParse(later, date.Param("TZID"), home, out var utc, out _) ? utc : null;
    }

    private static bool InRange(ref DateTime utc)
    {
        utc = DateTime.SpecifyKind(utc, DateTimeKind.Utc);
        if (utc < FirstTime) return false;
        if (utc > LastTime) utc = LastTime;
        return true;
    }

    /// <summary>A time moved by a duration; null when that is before the first time a PST can hold.</summary>
    public static DateTime? Move(DateTime time, TimeSpan by)
    {
        long ticks = time.Ticks + by.Ticks; // a duration is at most LongestDuration, so this stays a long
        if (ticks < FirstTime.Ticks) return null;
        return ticks > LastTime.Ticks ? LastTime : new DateTime(ticks, DateTimeKind.Utc);
    }

    /// <summary>Whether a TZID is a name of UTC.</summary>
    public static bool IsUtcName(string? id)
    {
        string name = (id ?? string.Empty).Trim().Trim('"');
        return name.Equals("UTC", StringComparison.OrdinalIgnoreCase) || name.Equals("Etc/UTC", StringComparison.OrdinalIgnoreCase)
            || name.Equals("GMT", StringComparison.OrdinalIgnoreCase);
    }

    private static TimeZoneInfo? FindZone(string? id)
    {
        if (string.IsNullOrWhiteSpace(id) || IsUtcName(id)) return null;
        string name = id.Trim().Trim('"');
        try
        {
            return TimeZoneInfo.FindSystemTimeZoneById(name);
        }
        catch (Exception ex) when (ex is TimeZoneNotFoundException || ex is InvalidTimeZoneException
            || ex is System.Security.SecurityException || ex is UnauthorizedAccessException || ex is System.IO.IOException || ex is ArgumentException)
        {
            // Where the zones are files, a name can also be one that cannot be read as a zone: "Europe"
            // is the directory the European zones are in.
            return null;
        }
    }

    /// <summary>
    /// The rules of a zone for an item at a time. A PST has one set of them, which is taken from the year of the item;
    /// where a zone changes its rules in that year, those of the year before may be the ones in force. When neither gives
    /// the time the item has, the zone is the offset it has then.
    /// </summary>
    public static PstTimeZone ZoneAt(TimeZoneInfo zone, DateTime utc, string? zoneId)
    {
        string name = ZoneName(zone, FindZone(zoneId) != null ? zoneId! : zone.Id);
        TimeSpan offset = zone.GetUtcOffset(utc);
        for (int year = utc.Year; year >= Math.Max(utc.Year - 1, FirstTime.Year); year--)
        {
            var rules = PstTimeZone.FromTimeZoneInfo(zone, year, name);
            if (rules.ToLocal(utc) - utc == TimeSpan.FromMinutes((int)offset.TotalMinutes)) return rules;
        }
        return new PstTimeZone(name, -(int)offset.TotalMinutes, 0, default, default);
    }

    // Outlook knows a zone by its Windows name.
    private static string ZoneName(TimeZoneInfo zone, string id)
    {
        if (TimeZoneInfo.TryConvertIanaIdToWindowsId(id.Trim().Trim('"'), out var windowsId)) return windowsId;
        if (zone.HasIanaId && TimeZoneInfo.TryConvertIanaIdToWindowsId(zone.Id, out windowsId)) return windowsId;
        return zone.Id;
    }

    /// <summary>An ISO 8601 duration as iCalendar writes it: "-PT15M", "P1D", "PT1H30M", "P1W"; null when it is none.</summary>
    public static TimeSpan? ParseDuration(string? value)
    {
        if (string.IsNullOrWhiteSpace(value)) return null;
        string v = value.Trim().ToUpperInvariant();
        bool negative = v.StartsWith('-');
        v = v.TrimStart('+', '-');
        if (!v.StartsWith('P')) return null;

        double seconds = 0;
        var number = new StringBuilder();
        foreach (char c in v[1..])
        {
            if (char.IsAsciiDigit(c)) { number.Append(c); continue; }
            if (c == 'T') continue;
            if (number.Length == 0 || !IcalValues.TryParseInt(number.ToString(), out int n)) return null;
            number.Clear();
            switch (c)
            {
                case 'W': seconds += 7 * 86400.0 * n; break;
                case 'D': seconds += 86400.0 * n; break;
                case 'H': seconds += 3600.0 * n; break;
                case 'M': seconds += 60.0 * n; break;
                case 'S': seconds += n; break;
                default: return null;
            }
        }
        // Longer than the calendar itself is no duration, and more than a TimeSpan may be asked to hold.
        if (seconds > LongestDuration.TotalSeconds) return null;
        var total = TimeSpan.FromSeconds(seconds);
        return negative ? -total : total;
    }
}

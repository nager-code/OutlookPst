using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using OutlookPst.Messaging;

namespace OutlookPst.Pim;

/// <summary>What events and tasks say in the same way.</summary>
internal static class IcalValues
{
    /// <summary>
    /// A number as the formats write it, whatever the culture: "-1" is minus one also where the minus sign is another
    /// character.
    /// </summary>
    public static bool TryParseInt(string? value, out int number) =>
        int.TryParse(value?.Trim(), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out number);

    /// <summary>The address of an organizer or attendee.</summary>
    public static string Address(string value)
    {
        string v = value.Trim();
        return v.StartsWith("mailto:", StringComparison.OrdinalIgnoreCase) ? v[7..] : v;
    }

    /// <summary>What a PARTSTAT says.</summary>
    public static PstMeetingResponse ToResponse(string? partStat) => partStat?.ToUpperInvariant() switch
    {
        "ACCEPTED" => PstMeetingResponse.Accepted,
        "DECLINED" => PstMeetingResponse.Declined,
        "TENTATIVE" => PstMeetingResponse.Tentative,
        "NEEDS-ACTION" => PstMeetingResponse.NotResponded,
        _ => PstMeetingResponse.None,
    };

    /// <summary>What a CLASS says.</summary>
    public static PstSensitivity ToSensitivity(string? value) => value?.Trim().ToUpperInvariant() switch
    {
        "PRIVATE" => PstSensitivity.Private,
        "CONFIDENTIAL" => PstSensitivity.Confidential,
        _ => PstSensitivity.Normal,
    };

    /// <summary>What a PRIORITY says: it runs from 1 (highest) to 9 (lowest), and 0 means none was given.</summary>
    public static PstImportance ToImportance(string? value)
    {
        if (!TryParseInt(value, out int priority) || priority == 0) return PstImportance.Normal;
        return priority < 5 ? PstImportance.High : priority > 5 ? PstImportance.Low : PstImportance.Normal;
    }

    public static void AddCategories(List<string> target, IcalComponent e)
    {
        var seen = new HashSet<string>(target); // a set, so a long list is not searched again for each entry
        foreach (var line in e.Lines.Where(l => l.Name == "CATEGORIES"))
            foreach (var category in line.ListValues(',', e.Legacy))
                if (category.Length > 0 && seen.Add(category)) target.Add(category);
    }

    /// <summary>The times the alarms of an item fire at, those a reminder of Outlook is like first.</summary>
    /// <param name="e">The item.</param>
    /// <param name="start">When it starts.</param>
    /// <param name="end">When it ends; of a task, when it is due.</param>
    public static IEnumerable<DateTime?> AlarmTimes(IcalComponent e, DateTime? start, DateTime? end) =>
        Triggers(e).Select(trigger => FireTime(trigger, start, end, e.Home)).Where(fires => fires.HasValue);

    // The triggers of the alarms of an item, those that show a message or play a sound first: that is
    // what a reminder of Outlook does, and an alarm that sends a mail is often an extra one.
    private static IEnumerable<ContentLine> Triggers(IcalComponent e) =>
        e.Children.Where(c => c.Name == "VALARM")
            .OrderBy(c => (c.Value("ACTION")?.Trim().ToUpperInvariant() ?? "DISPLAY") is "DISPLAY" or "AUDIO" ? 0 : 1)
            .Select(c => c.First("TRIGGER"))
            .Where(trigger => trigger != null)!;

    // When a trigger fires: at a point in time, or a duration from the start or, with RELATED=END, from the
    // end (of a task: its due date). The start stands in for a missing end and the other way round, so a
    // task with only a due date is reminded before that. Null when it cannot be read.
    private static DateTime? FireTime(ContentLine trigger, DateTime? start, DateTime? end, TimeZoneInfo? home)
    {
        var offset = IcalTime.ParseDuration(trigger.Value);
        if (offset == null)
            return IcalTime.TryParse(trigger, home, out var at, out _) ? at : null;
        bool fromEnd = string.Equals(trigger.Param("RELATED")?.Trim(), "END", StringComparison.OrdinalIgnoreCase);
        DateTime? anchor = fromEnd ? end ?? start : start ?? end;
        return anchor.HasValue ? IcalTime.Move(anchor.Value, offset.Value) : null;
    }
}

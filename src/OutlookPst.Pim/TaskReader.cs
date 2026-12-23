using System;
using System.Linq;
using OutlookPst.Messaging;

namespace OutlookPst.Pim;

/// <summary>Reads the to-dos of a calendar as tasks.</summary>
internal static class TaskReader
{
    public static TaskItem Read(IcalComponent e)
    {
        var t = new TaskItem { Subject = e.Value("SUMMARY") ?? string.Empty, Body = e.Value("DESCRIPTION") };
        var due = e.First("DUE");
        var start = e.First("DTSTART");
        var completed = e.First("COMPLETED");
        if (due != null && IcalTime.TryParse(due, e.Home, out var dueUtc, out _)) t.DueUtc = dueUtc;
        if (start != null && IcalTime.TryParse(start, e.Home, out var startUtc, out _)) t.StartUtc = startUtc;
        if (completed != null && IcalTime.TryParse(completed, e.Home, out var completedUtc, out _)) t.CompletedUtc = completedUtc;
        // The zone the dates are days in: the one they name, or that of the task list. A time in UTC names none,
        // and is on the day the user of the list has then.
        var dated = t.StartUtc.HasValue ? start : t.DueUtc.HasValue ? due : null;
        var zone = dated != null && !IcalTime.IsUtc(dated.Value) ? IcalTime.ZoneOf(dated.Param("TZID"), e.Home) : e.Home;
        var zoneTime = t.StartUtc ?? t.DueUtc ?? t.CompletedUtc;
        if (zone != null && zoneTime.HasValue) t.TimeZone = IcalTime.ZoneAt(zone, zoneTime.Value, dated?.Param("TZID"));
        if (IcalValues.TryParseInt(e.Value("PERCENT-COMPLETE"), out int pct)) t.PercentComplete = Math.Clamp(pct, 0, 100) / 100.0;

        switch (e.Value("STATUS")?.Trim().ToUpperInvariant())
        {
            case "COMPLETED": t.Complete = true; t.Status = TaskItemStatus.Complete; break;
            case "IN-PROCESS": t.Status = TaskItemStatus.InProgress; break;
            case "CANCELLED": t.Status = TaskItemStatus.Deferred; break;
        }
        if (t.Complete && t.PercentComplete == 0) t.PercentComplete = 1.0;

        t.Sensitivity = IcalValues.ToSensitivity(e.Value("CLASS"));
        t.Importance = IcalValues.ToImportance(e.Value("PRIORITY"));
        IcalValues.AddCategories(t.Categories, e);

        var rule = e.Value("RRULE");
        // Without a date the rule starts on none.
        if (rule != null && dated != null)
            t.Recurrence = RecurrenceRule.Parse(rule, new SeriesStart((t.StartUtc ?? t.DueUtc)!.Value, t.TimeZone ?? PstTimeZone.Utc, dated.Param("TZID"), e.Home));

        // A reminder is a point in time, or a time from the start, or with RELATED=END from the due date.
        t.ReminderUtc = IcalValues.AlarmTimes(e, t.StartUtc, t.DueUtc).FirstOrDefault();
        return t;
    }
}

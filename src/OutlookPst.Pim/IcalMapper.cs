using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using OutlookPst.Messaging;

namespace OutlookPst.Pim;

/// <summary>What an iCalendar file holds.</summary>
public sealed class IcalContent
{
    /// <summary>
    /// What the file is for, when it travels in a mail: REQUEST for an invitation, CANCEL for a
    /// cancellation, REPLY for an answer. Null for a plain calendar file.
    /// </summary>
    public string? Method { get; internal set; }
    /// <summary>The identifier that ties an invitation, its updates and its answers together.</summary>
    public string? Uid { get; internal set; }
    /// <summary>
    /// The event, with its changed occurrences recorded on its recurrence; null if there is none, or
    /// if it has no start that can be read: an event that starts at no time has no place in a calendar.
    /// </summary>
    public AppointmentItem? Appointment { get; internal set; }
    /// <summary>The task; null if there is none.</summary>
    public TaskItem? Task { get; internal set; }
    /// <summary>For a REPLY: the answer of the attendee who sent it.</summary>
    public MeetingResponse ReplyResponse { get; internal set; }
}

/// <summary>
/// Maps iCalendar (RFC 5545) events and to-dos to <see cref="AppointmentItem"/> / <see cref="TaskItem"/>:
/// times with their time zone, all-day events, the recurrence rule with its excluded dates and changed
/// occurrences, organizer and attendees with their answers, the reminder, and the status, class,
/// priority and categories.
/// </summary>
/// <remarks>
/// A time zone is taken from its TZID, which has to be a name the system knows (an IANA name such as
/// Europe/Copenhagen or a Windows name such as Romance Standard Time). The VTIMEZONE definition in the
/// file is not read. A date (an all-day event), a time without a zone and a time in a zone that is not
/// known are read in the zone of the calendar, which the caller gives (<c>timeZone</c>), and as UTC
/// without it.
/// <para>
/// A PST holds no time before the year 1601 and Outlook's calendar ends in the year 4500. A time
/// before 1601 is treated like one that cannot be read, and a later time than Outlook's last day
/// becomes that day. A time that cannot be read is left out; an event whose start is left out is
/// no event.
/// </para>
/// <para>
/// A recurrence rule that a PST cannot hold is left out rather than turned into another one: a rule by
/// the hour, minute or second, one without a frequency, and one that picks weekdays at more than one
/// position of the month (BYDAY=1MO,3MO or BYSETPOS=1,-1). The event then keeps its first occurrence.
/// An end of the rule that cannot be read is left out too, so the series does not end.
/// </para>
/// <para>
/// Outlook has one reminder, and for an event it comes before the start. It is taken from the first
/// alarm that can be one, those that show a message or play a sound before those that send a mail. A
/// trigger counts from the start, or with RELATED=END from the end (of a task: its due date), or is a
/// point in time.
/// </para>
/// <para>
/// A calendar nests its components three levels deep (an alarm in an event in the calendar). Only the
/// components that are mapped are read; any other is left out with everything in it, however deep it nests.
/// </para>
/// </remarks>
public static class IcalMapper
{
    // A component of the file: its properties and the components inside it.
    private sealed class Component
    {
        public string Name = string.Empty;
        public readonly List<ContentLine> Lines = new List<ContentLine>();
        public readonly List<Component> Children = new List<Component>();
        // In vCalendar 1.0, as in vCard 2.1, a backslash is no escape: "C:\new" is what it says.
        public bool Legacy;
        // The zone of the calendar the items go into, for dates and times that name none; null is UTC.
        public TimeZoneInfo? Home;

        public ContentLine? First(string name) => Lines.FirstOrDefault(l => l.Name == name);
        public string? Value(string name) => First(name)?.Text(Legacy);

        public void Configure(bool legacy, TimeZoneInfo? home)
        {
            Legacy = legacy;
            Home = home;
            foreach (var child in Children) child.Configure(legacy, home);
        }
    }

    /// <summary>Parses the first VEVENT in an .ics byte buffer.</summary>
    /// <param name="ics">The file.</param>
    /// <param name="timeZone">The zone of the calendar the event goes into; see <see cref="Parse(string, TimeZoneInfo)"/>.</param>
    public static AppointmentItem ToAppointmentItem(byte[] ics, TimeZoneInfo? timeZone = null) => Parse(ics, timeZone).Appointment ?? new AppointmentItem();

    /// <summary>
    /// Parses the first VEVENT in .ics text. The result is an empty appointment when the text holds no
    /// event with a start that can be read; <see cref="Parse(string, TimeZoneInfo)"/> tells the two apart.
    /// </summary>
    /// <param name="ics">The text.</param>
    /// <param name="timeZone">The zone of the calendar the event goes into; see <see cref="Parse(string, TimeZoneInfo)"/>.</param>
    public static AppointmentItem ToAppointmentItem(string ics, TimeZoneInfo? timeZone = null) => Parse(ics, timeZone).Appointment ?? new AppointmentItem();

    /// <summary>Parses the first VTODO in an .ics byte buffer.</summary>
    /// <param name="ics">The file.</param>
    /// <param name="timeZone">The zone of the task list the task goes into; see <see cref="Parse(string, TimeZoneInfo)"/>.</param>
    public static TaskItem ToTaskItem(byte[] ics, TimeZoneInfo? timeZone = null) => Parse(ics, timeZone).Task ?? new TaskItem();

    /// <summary>Parses the first VTODO in .ics text.</summary>
    /// <param name="ics">The text.</param>
    /// <param name="timeZone">The zone of the task list the task goes into; see <see cref="Parse(string, TimeZoneInfo)"/>.</param>
    public static TaskItem ToTaskItem(string ics, TimeZoneInfo? timeZone = null) => Parse(ics, timeZone).Task ?? new TaskItem();

    /// <summary>True if the text contains a VTODO (vs a VEVENT).</summary>
    /// <exception cref="ArgumentNullException"><paramref name="ics"/> is null.</exception>
    public static bool IsTask(string ics)
    {
        ArgumentNullException.ThrowIfNull(ics);
        return ics.Contains("BEGIN:VTODO", StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>Parses an .ics byte buffer.</summary>
    /// <param name="ics">The file.</param>
    /// <param name="timeZone">The zone of the calendar the items go into; see <see cref="Parse(string, TimeZoneInfo)"/>.</param>
    public static IcalContent Parse(byte[] ics, TimeZoneInfo? timeZone = null) => Parse(ContentLine.Parse(ics), timeZone);

    /// <summary>
    /// Parses .ics text: its method, its first event (with the changed occurrences that follow it in
    /// the file recorded on its recurrence) and its first task.
    /// </summary>
    /// <param name="ics">The text.</param>
    /// <param name="timeZone">
    /// The zone of the calendar the items go into, which the file cannot know: a date (an all-day event,
    /// a due date), a time without a zone, and a time in a zone the system does not know are read in it,
    /// and an item with such a time gets it as its zone. Without it they are read as UTC, so an all-day
    /// event starts at midnight UTC, which is in the morning or the evening of the day before elsewhere.
    /// Times in UTC and in a zone the system knows are read as they are either way.
    /// </param>
    public static IcalContent Parse(string ics, TimeZoneInfo? timeZone = null)
    {
        if (ics == null) throw new ArgumentNullException(nameof(ics));
        return Parse(ContentLine.Parse(ics), timeZone);
    }

    private static IcalContent Parse(IEnumerable<ContentLine> lines, TimeZoneInfo? timeZone)
    {
        var root = ReadComponents(lines);
        var calendar = root.Children.FirstOrDefault(c => c.Name == "VCALENDAR") ?? root;
        calendar.Configure(
            calendar.First("VERSION")?.RawValue.Trim().StartsWith("1.", StringComparison.Ordinal) == true,
            timeZone == null || timeZone.Equals(TimeZoneInfo.Utc) || IsUtcName(timeZone.Id) ? null : timeZone);
        var content = new IcalContent { Method = calendar.Value("METHOD")?.Trim().ToUpperInvariant() };

        // The event itself has no RECURRENCE-ID; its changed occurrences share its UID and have one.
        var events = calendar.Children.Where(c => c.Name == "VEVENT").ToList();
        var main = events.FirstOrDefault(e => e.First("RECURRENCE-ID") == null) ?? events.FirstOrDefault();
        if (main != null)
        {
            content.Uid = main.Value("UID");
            content.Appointment = ToAppointment(main);
            if (content.Appointment?.Recurrence != null)
                foreach (var changed in events.Where(e => e != main && e.First("RECURRENCE-ID") != null && e.Value("UID") == content.Uid))
                    AddException(content.Appointment, changed);

            if (content.Method == "REPLY")
                content.ReplyResponse = ToResponse(main.First("ATTENDEE")?.Param("PARTSTAT"));
        }

        var todo = calendar.Children.FirstOrDefault(c => c.Name == "VTODO");
        if (todo != null)
        {
            content.Uid ??= todo.Value("UID");
            content.Task = ToTask(todo);
        }
        return content;
    }

    // The lines of a component that are read, by name: of these the first is read, ...
    private static readonly HashSet<string> FirstLines = new HashSet<string>(StringComparer.Ordinal)
    {
        "VERSION", "METHOD", "UID", "RECURRENCE-ID", "DTSTART", "DTEND", "DURATION", "DUE", "COMPLETED", "SUMMARY", "LOCATION",
        "DESCRIPTION", "RRULE", "ORGANIZER", "TRIGGER", "ACTION", "CLASS", "PRIORITY", "STATUS", "PERCENT-COMPLETE", "TRANSP",
        "X-MICROSOFT-CDO-BUSYSTATUS",
    };

    // ... and of these every one.
    // The alarms of an event or task that are read; Outlook has one reminder, and a calendar a few alarms at most.
    private const int MaxAlarms = 16;

    private static readonly HashSet<string> EveryLine = new HashSet<string>(StringComparer.Ordinal) { "ATTENDEE", "EXDATE", "CATEGORIES" };

    // Reads the components that are mapped, with the lines of them that are read: the first calendar, its events,
    // its first task, and the first alarms of each (MaxAlarms). Everything else is passed over as it is read, so
    // that a file of millions of lines that are not read takes no more memory than its text.
    private static Component ReadComponents(IEnumerable<ContentLine> lines)
    {
        var root = new Component();
        var stack = new Stack<Component>();
        stack.Push(root);
        // The components open in one that is passed over, that one counted: a count, not a stack, so that
        // components nested a million deep take no memory either.
        int ignored = 0;
        foreach (var line in lines)
        {
            var current = stack.Peek();
            if (line.Name == "BEGIN")
            {
                if (ignored > 0) { ignored++; continue; }
                string name = line.Value.Trim().ToUpperInvariant();
                if (!IsMapped(current, name)) { ignored++; continue; }
                var child = new Component { Name = name };
                current.Children.Add(child);
                stack.Push(child);
            }
            else if (line.Name == "END")
            {
                if (ignored > 0) ignored--;
                else if (stack.Count > 1) stack.Pop();
            }
            else if (ignored == 0 && IsRead(current, line))
            {
                current.Lines.Add(line);
            }
        }
        return root;
    }

    private static bool IsMapped(Component parent, string name)
    {
        bool top = parent.Name.Length == 0 || parent.Name == "VCALENDAR";
        return name switch
        {
            "VCALENDAR" => parent.Name.Length == 0 && !parent.Children.Any(c => c.Name == "VCALENDAR"),
            // The events are all read: the changed occurrences of the first follow it, with its UID.
            "VEVENT" => top,
            "VTODO" => top && !parent.Children.Any(c => c.Name == "VTODO"),
            // Of the alarms the first that reminds before the start is taken (see ToAppointment), so a few are read.
            "VALARM" => (parent.Name == "VEVENT" || parent.Name == "VTODO") && parent.Children.Count(c => c.Name == "VALARM") < MaxAlarms,
            _ => false,
        };
    }

    private static bool IsRead(Component component, ContentLine line)
    {
        if (EveryLine.Contains(line.Name)) return true;
        // Of the alternative descriptions, the first in HTML.
        if (line.Name == "X-ALT-DESC")
            return string.Equals(line.Param("FMTTYPE"), "text/html", StringComparison.OrdinalIgnoreCase)
                && component.First("X-ALT-DESC") == null;
        return FirstLines.Contains(line.Name) && component.First(line.Name) == null;
    }

    // Null for an event without a start that can be read.
    private static AppointmentItem? ToAppointment(Component e)
    {
        var start = e.First("DTSTART");
        if (start == null || !TryParseTime(start, e.Home, out var startUtc, out bool allDay)) return null;

        var a = new AppointmentItem { Subject = e.Value("SUMMARY") ?? string.Empty, Location = e.Value("LOCATION"), Body = e.Value("DESCRIPTION") };
        a.StartUtc = startUtc;
        a.AllDay = allDay;
        // The zone the start is in: the one it names, or that of the calendar for a date or a floating time.
        // A time in UTC has none, so a series of it does not move with summer time.
        TimeZoneInfo? zone = IsUtc(start.Value) ? null : ZoneOf(start.Param("TZID"), e.Home);
        if (zone != null) a.TimeZone = PstTimeZone.FromTimeZoneInfo(zone, a.StartUtc.Year, ZoneName(zone, FindZone(start.Param("TZID")) != null ? start.Param("TZID")! : zone.Id));

        var end = e.First("DTEND");
        var duration = ParseDuration(e.Value("DURATION"));
        a.EndUtc = end != null && TryParseTime(end, e.Home, out var endUtc, out _) ? endUtc
            : allDay ? DaysLater(start, e.Home, duration.HasValue && duration.Value >= TimeSpan.FromDays(1) ? (int)duration.Value.TotalDays : 1) ?? a.StartUtc
            : duration.HasValue && duration.Value > TimeSpan.Zero ? Move(a.StartUtc, duration.Value) ?? a.StartUtc
            : a.StartUtc;

        var html = e.Lines.FirstOrDefault(l => l.Name == "X-ALT-DESC" && (l.Param("FMTTYPE") ?? string.Empty).Equals("text/html", StringComparison.OrdinalIgnoreCase));
        if (html != null) a.BodyHtml = html.Text(e.Legacy);

        var rule = e.Value("RRULE");
        a.Recurrence = rule != null ? ParseRRule(rule, start.Param("TZID"), e.Home) : null;
        if (a.Recurrence != null)
        {
            foreach (var excluded in e.Lines.Where(l => l.Name == "EXDATE"))
                foreach (var value in excluded.ListValues(',', e.Legacy))
                    if (TryParseTime(value, excluded.Param("TZID"), e.Home, out var deleted, out _)) a.Recurrence.DeletedOccurrencesUtc.Add(deleted);
        }

        var organizer = e.First("ORGANIZER");
        if (organizer != null)
        {
            a.OrganizerEmail = Address(organizer.Value);
            a.OrganizerName = organizer.Param("CN") ?? a.OrganizerEmail;
        }
        foreach (var attendee in e.Lines.Where(l => l.Name == "ATTENDEE"))
        {
            string address = Address(attendee.Value);
            if (address.Length == 0 || string.Equals(address, a.OrganizerEmail, StringComparison.OrdinalIgnoreCase)) continue;
            string role = (attendee.Param("ROLE") ?? string.Empty).ToUpperInvariant();
            string kind = (attendee.Param("CUTYPE") ?? string.Empty).ToUpperInvariant();
            a.Attendees.Add(new AttendeeItem
            {
                DisplayName = attendee.Param("CN") ?? address,
                EmailAddress = address,
                Type = kind == "RESOURCE" || kind == "ROOM" || role == "NON-PARTICIPANT" ? AttendeeType.Resource
                    : role == "OPT-PARTICIPANT" ? AttendeeType.Optional
                    : AttendeeType.Required,
                Response = ToResponse(attendee.Param("PARTSTAT")),
            });
        }

        // Outlook reminds once, before the start: the first alarm that does that.
        foreach (var trigger in Triggers(e))
        {
            var fires = FireTime(trigger, a.StartUtc, a.EndUtc, e.Home);
            if (fires.HasValue && fires.Value <= a.StartUtc)
            {
                a.ReminderMinutesBeforeStart = (int)(a.StartUtc - fires.Value).TotalMinutes;
                break;
            }
        }

        a.Sensitivity = ToSensitivity(e.Value("CLASS"));
        a.Importance = ToImportance(e.Value("PRIORITY"));
        AddCategories(a.Categories, e);
        a.IsCancelled = string.Equals(e.Value("STATUS")?.Trim(), "CANCELLED", StringComparison.OrdinalIgnoreCase);

        string? busy = e.Value("X-MICROSOFT-CDO-BUSYSTATUS")?.Trim().ToUpperInvariant();
        if (busy == "FREE" || (busy == null && string.Equals(e.Value("TRANSP")?.Trim(), "TRANSPARENT", StringComparison.OrdinalIgnoreCase))) a.BusyStatus = 0;
        else if (busy == "TENTATIVE") a.BusyStatus = 1;
        else if (busy == "OOF") a.BusyStatus = 3;
        return a;
    }

    // A changed occurrence names the occurrence it replaces in RECURRENCE-ID.
    private static void AddException(AppointmentItem series, Component changed)
    {
        if (!TryParseTime(changed.First("RECURRENCE-ID")!, changed.Home, out var original, out _)) return; // it names no occurrence
        var item = ToAppointment(changed);
        if (item == null) return;
        series.Recurrence!.Exceptions.Add(new RecurrenceException
        {
            OriginalStartUtc = original,
            StartUtc = item.StartUtc,
            EndUtc = item.EndUtc,
            Subject = item.Subject == series.Subject ? null : item.Subject,
            Location = item.Location == series.Location ? null : item.Location ?? string.Empty,
        });
    }

    private static TaskItem ToTask(Component e)
    {
        var t = new TaskItem { Subject = e.Value("SUMMARY") ?? string.Empty, Body = e.Value("DESCRIPTION") };
        var due = e.First("DUE");
        var start = e.First("DTSTART");
        var completed = e.First("COMPLETED");
        if (due != null && TryParseTime(due, e.Home, out var dueUtc, out _)) t.DueUtc = dueUtc;
        if (start != null && TryParseTime(start, e.Home, out var startUtc, out _)) t.StartUtc = startUtc;
        if (completed != null && TryParseTime(completed, e.Home, out var completedUtc, out _)) t.CompletedUtc = completedUtc;
        if (TryParseInt(e.Value("PERCENT-COMPLETE"), out int pct)) t.PercentComplete = Math.Clamp(pct, 0, 100) / 100.0;

        switch (e.Value("STATUS")?.Trim().ToUpperInvariant())
        {
            case "COMPLETED": t.Complete = true; t.Status = 2; break;
            case "IN-PROCESS": t.Status = 1; break;
            case "CANCELLED": t.Status = 4; break;
        }
        if (t.Complete && t.PercentComplete == 0) t.PercentComplete = 1.0;

        t.Sensitivity = ToSensitivity(e.Value("CLASS"));
        t.Importance = ToImportance(e.Value("PRIORITY"));
        AddCategories(t.Categories, e);

        var rule = e.Value("RRULE");
        if (rule != null) t.Recurrence = ParseRRule(rule, (start ?? due)?.Param("TZID"), e.Home);

        // A reminder is a point in time, or a time from the start, or with RELATED=END from the due date.
        foreach (var trigger in Triggers(e))
        {
            t.ReminderUtc = FireTime(trigger, t.StartUtc, t.DueUtc, e.Home);
            if (t.ReminderUtc.HasValue) break;
        }
        return t;
    }

    // The triggers of the alarms of an item, those that show a message or play a sound first: that is
    // what a reminder of Outlook does, and an alarm that sends a mail is often an extra one.
    private static IEnumerable<ContentLine> Triggers(Component e) =>
        e.Children.Where(c => c.Name == "VALARM")
            .OrderBy(c => (c.Value("ACTION")?.Trim().ToUpperInvariant() ?? "DISPLAY") is "DISPLAY" or "AUDIO" ? 0 : 1)
            .Select(c => c.First("TRIGGER"))
            .Where(trigger => trigger != null)!;

    // When a trigger fires: at a point in time, or a duration from the start or, with RELATED=END, from the
    // end (of a task: its due date). The start stands in for a missing end and the other way round, so a
    // task with only a due date is reminded before that. Null when it cannot be read.
    private static DateTime? FireTime(ContentLine trigger, DateTime? start, DateTime? end, TimeZoneInfo? home)
    {
        var offset = ParseDuration(trigger.Value);
        if (offset == null)
            return TryParseTime(trigger, home, out var at, out _) ? at : null;
        bool fromEnd = string.Equals(trigger.Param("RELATED")?.Trim(), "END", StringComparison.OrdinalIgnoreCase);
        DateTime? anchor = fromEnd ? end ?? start : start ?? end;
        return anchor.HasValue ? Move(anchor.Value, offset.Value) : null;
    }

    // Null for a rule a PST cannot hold, so that it does not become another one: a rule by the hour, minute
    // or second, one without a frequency, and one that picks weekdays at more than one position of the
    // month ("the first and third Monday"). The event then keeps its first occurrence.
    private static Recurrence? ParseRRule(string value, string? zoneId, TimeZoneInfo? home)
    {
        var r = new Recurrence();
        bool hasFrequency = false;
        int? position = null;
        foreach (var part in value.Split(';'))
        {
            int eq = part.IndexOf('=');
            if (eq <= 0) continue;
            string key = part.Substring(0, eq).Trim().ToUpperInvariant();
            string val = part.Substring(eq + 1).Trim();
            switch (key)
            {
                case "FREQ":
                    switch (val.ToUpperInvariant())
                    {
                        case "DAILY": r.Frequency = RecurrenceFrequency.Daily; break;
                        case "WEEKLY": r.Frequency = RecurrenceFrequency.Weekly; break;
                        case "MONTHLY": r.Frequency = RecurrenceFrequency.Monthly; break;
                        case "YEARLY": r.Frequency = RecurrenceFrequency.Yearly; break;
                        default: return null; // HOURLY, MINUTELY, SECONDLY or no frequency at all
                    }
                    hasFrequency = true;
                    break;
                case "INTERVAL":
                    if (TryParseInt(val, out int interval) && interval > 0) r.Interval = interval;
                    break;
                case "COUNT":
                    if (TryParseInt(val, out int count) && count > 0) { r.End = RecurrenceEnd.AfterCount; r.Count = count; }
                    break;
                case "UNTIL":
                    // A floating end is in the zone of the start. An end that cannot be read ends nothing:
                    // the series goes on rather than stop on the day it was imported.
                    if (TryParseTime(val, zoneId, home, out var until, out _)
                        || TryParseTime(val.Replace("-", string.Empty).Replace(":", string.Empty), zoneId, home, out until, out _))
                    {
                        r.End = RecurrenceEnd.ByDate;
                        r.UntilUtc = until;
                    }
                    break;
                case "BYDAY":
                    if (!ParseByDay(val, out var days, out int? dayPosition)) return null;
                    r.Days = days;
                    if (dayPosition.HasValue) position = dayPosition;
                    break;
                case "BYSETPOS":
                    // One position, which BYDAY then needs no number for. Several ("the first and the last")
                    // are more than a PST can say.
                    if (val.Contains(',')) return null;
                    if (TryParseInt(val, out int setPosition) && setPosition != 0) position = setPosition;
                    break;
                case "WKST":
                    r.FirstDayOfWeek = ParseDay(val) ?? r.FirstDayOfWeek;
                    break;
            }
        }
        if (!hasFrequency) return null;

        // "The second Tuesday" is written as BYDAY=2TU, or as BYDAY=TU with BYSETPOS=2; -1 is the last.
        if (position.HasValue && (r.Frequency == RecurrenceFrequency.Monthly || r.Frequency == RecurrenceFrequency.Yearly))
            r.WeekOfMonth = position.Value < 0 || position.Value > 4 ? 5 : position.Value;
        return r;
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
            var day = ParseDay(t.Substring(t.Length - 2));
            if (day == null) continue;
            days |= (RecurrenceDays)(1 << (int)day.Value);
            int? n = t.Length > 2 && TryParseInt(t.Substring(0, t.Length - 2), out int number) ? number : null;
            if (first) position = n;
            else if (n != position) return false;
            first = false;
        }
        return true;
    }

    // A number as the formats write it, whatever the culture: "-1" is minus one also where the minus
    // sign is another character.
    private static bool TryParseInt(string? value, out int number) =>
        int.TryParse(value?.Trim(), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out number);

    private static DayOfWeek? ParseDay(string value)
    {
        switch (value.Trim().ToUpperInvariant())
        {
            case "SU": return DayOfWeek.Sunday;
            case "MO": return DayOfWeek.Monday;
            case "TU": return DayOfWeek.Tuesday;
            case "WE": return DayOfWeek.Wednesday;
            case "TH": return DayOfWeek.Thursday;
            case "FR": return DayOfWeek.Friday;
            case "SA": return DayOfWeek.Saturday;
            default: return null;
        }
    }

    // The first time a PST can hold (its times count from 1601) and the last day of Outlook's calendar.
    private static readonly DateTime FirstTime = new DateTime(1601, 1, 1, 0, 0, 0, DateTimeKind.Utc);
    private static readonly DateTime LastTime = new DateTime(4500, 12, 31, 23, 59, 59, DateTimeKind.Utc);

    private static bool TryParseTime(ContentLine line, TimeZoneInfo? home, out DateTime utc, out bool dateOnly) =>
        TryParseTime(line.Value, line.Param("TZID"), home, out utc, out dateOnly);

    // A time ends in Z when it is UTC; otherwise it is local to the zone named in TZID, or, without one or
    // with one the system does not know, to the zone of the calendar (home; UTC when there is none). A
    // value of eight digits is a date: its midnight in that zone. False for a value that is no time, or a
    // time before the first one a PST can hold.
    private static bool TryParseTime(string value, string? zoneId, TimeZoneInfo? home, out DateTime utc, out bool dateOnly)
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
        if (zone.IsInvalidTime(local))
        {
            // A time the clocks skip over is read with the offset in force before the gap (RFC 5545
            // 3.3.5): 02:30 on the night the clocks go from 02:00 to 03:00 is 03:30. Most gaps are an
            // hour, some are two, and a zone that moved across the date line skipped a day.
            DateTime before = local;
            for (int i = 0; i < 3 && zone.IsInvalidTime(before); i++) before = before.AddDays(-1);
            utc = local - zone.GetUtcOffset(before);
        }
        else
        {
            utc = TimeZoneInfo.ConvertTimeToUtc(local, zone);
        }
        return InRange(ref utc);
    }

    private static bool IsUtc(string value) => value.Trim().EndsWith("Z", StringComparison.OrdinalIgnoreCase);

    // The zone a time without Z is in: the one its TZID names, and the zone of the calendar when it names
    // none or one the system does not know. Null is UTC.
    private static TimeZoneInfo? ZoneOf(string? zoneId, TimeZoneInfo? home)
    {
        if (IsUtcName(zoneId)) return null;
        return FindZone(zoneId) ?? home;
    }

    // The midnight some days after a date: an all-day event that gives no end ends at the end of its day,
    // also on a day of 23 or 25 hours.
    private static DateTime? DaysLater(ContentLine date, TimeZoneInfo? home, int days)
    {
        if (!DateTime.TryParseExact(date.Value.Trim(), "yyyyMMdd", CultureInfo.InvariantCulture, DateTimeStyles.None, out var day)
            || day > LastTime.AddDays(-days))
            return null;
        string later = day.AddDays(days).ToString("yyyyMMdd", CultureInfo.InvariantCulture);
        return TryParseTime(later, date.Param("TZID"), home, out var utc, out _) ? utc : null;
    }

    private static bool InRange(ref DateTime utc)
    {
        utc = DateTime.SpecifyKind(utc, DateTimeKind.Utc);
        if (utc < FirstTime) return false;
        if (utc > LastTime) utc = LastTime;
        return true;
    }

    // A time moved by a duration; null when that is before the first time a PST can hold.
    private static DateTime? Move(DateTime time, TimeSpan by)
    {
        long ticks = time.Ticks + by.Ticks; // a duration is at most LongestDuration, so this stays a long
        if (ticks < FirstTime.Ticks) return null;
        return ticks > LastTime.Ticks ? LastTime : new DateTime(ticks, DateTimeKind.Utc);
    }

    private static bool IsUtcName(string? id)
    {
        string name = (id ?? string.Empty).Trim().Trim('"');
        return name.Equals("UTC", StringComparison.OrdinalIgnoreCase) || name.Equals("Etc/UTC", StringComparison.OrdinalIgnoreCase)
            || name.Equals("GMT", StringComparison.OrdinalIgnoreCase);
    }

    private static TimeZoneInfo? FindZone(string? id)
    {
        if (string.IsNullOrWhiteSpace(id) || IsUtcName(id)) return null;
        string name = id!.Trim().Trim('"');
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

    // Outlook knows a zone by its Windows name.
    private static string ZoneName(TimeZoneInfo zone, string id)
    {
        if (TimeZoneInfo.TryConvertIanaIdToWindowsId(id.Trim().Trim('"'), out var windowsId)) return windowsId;
        if (zone.HasIanaId && TimeZoneInfo.TryConvertIanaIdToWindowsId(zone.Id, out windowsId)) return windowsId;
        return zone.Id;
    }

    // An ISO 8601 duration as iCalendar writes it: "-PT15M", "P1D", "PT1H30M", "P1W".
    private static TimeSpan? ParseDuration(string? value)
    {
        if (string.IsNullOrWhiteSpace(value)) return null;
        string v = value!.Trim().ToUpperInvariant();
        bool negative = v.StartsWith('-');
        v = v.TrimStart('+', '-');
        if (!v.StartsWith('P')) return null;

        double seconds = 0;
        var number = new StringBuilder();
        foreach (char c in v.Substring(1))
        {
            if (char.IsAsciiDigit(c)) { number.Append(c); continue; }
            if (c == 'T') continue;
            if (number.Length == 0 || !TryParseInt(number.ToString(), out int n)) return null;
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

    private static readonly TimeSpan LongestDuration = LastTime - FirstTime;

    private static string Address(string value)
    {
        string v = value.Trim();
        return v.StartsWith("mailto:", StringComparison.OrdinalIgnoreCase) ? v.Substring(7) : v;
    }

    private static MeetingResponse ToResponse(string? partStat)
    {
        switch ((partStat ?? string.Empty).ToUpperInvariant())
        {
            case "ACCEPTED": return MeetingResponse.Accepted;
            case "DECLINED": return MeetingResponse.Declined;
            case "TENTATIVE": return MeetingResponse.Tentative;
            case "NEEDS-ACTION": return MeetingResponse.NotResponded;
            default: return MeetingResponse.None;
        }
    }

    private static int ToSensitivity(string? value)
    {
        switch ((value ?? string.Empty).Trim().ToUpperInvariant())
        {
            case "PRIVATE": return PropertyTags.SensitivityPrivate;
            case "CONFIDENTIAL": return PropertyTags.SensitivityConfidential;
            default: return PropertyTags.SensitivityNormal;
        }
    }

    // PRIORITY runs from 1 (highest) to 9 (lowest); 0 means none was given.
    private static int ToImportance(string? value)
    {
        if (!TryParseInt(value, out int priority) || priority == 0) return PropertyTags.ImportanceNormal;
        return priority < 5 ? PropertyTags.ImportanceHigh : priority > 5 ? PropertyTags.ImportanceLow : PropertyTags.ImportanceNormal;
    }

    private static void AddCategories(List<string> target, Component e)
    {
        var seen = new HashSet<string>(target); // a set, so a long list is not searched again for each entry
        foreach (var line in e.Lines.Where(l => l.Name == "CATEGORIES"))
            foreach (var category in line.ListValues(',', e.Legacy))
                if (category.Length > 0 && seen.Add(category)) target.Add(category);
    }
}

using System;
using System.Collections.Generic;
using System.Linq;
using OutlookPst.Messaging;

namespace OutlookPst.Pim;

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
/// the hour, minute or second, one without a frequency, and one that picks its days in a way a PST has no
/// pattern for: weekdays at more than one position of the month (BYDAY=1MO,3MO or BYSETPOS=1,-1), at the
/// fifth or the second to last (BYDAY=5MO), several days of the month (BYMONTHDAY=1,15), days of the year,
/// months that are not equally far apart, or an interval of more than 999 days or years, 99 weeks or 99 months. The event then keeps its first occurrence. A rule a PST says
/// in another way is kept: every day from Monday to Friday is every week on those days. A series on a day
/// that not every month has (the 31st) has the last day of the shorter months, as Outlook does it, where RFC
/// 5545 passes over them.
/// An end of the rule that cannot be read is left out too, so the series does not end. Occurrences added
/// to the rule (RDATE) are left out.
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
        ArgumentNullException.ThrowIfNull(ics);
        return Parse(ContentLine.Parse(ics), timeZone);
    }

    private static IcalContent Parse(IEnumerable<ContentLine> lines, TimeZoneInfo? timeZone)
    {
        var root = IcalComponent.Read(lines);
        var calendar = root.Children.FirstOrDefault(c => c.Name == "VCALENDAR") ?? root;
        calendar.Configure(
            calendar.First("VERSION")?.RawValue.Trim().StartsWith("1.", StringComparison.Ordinal) == true,
            timeZone == null || timeZone.Equals(TimeZoneInfo.Utc) || IcalTime.IsUtcName(timeZone.Id) ? null : timeZone);
        var content = new IcalContent { Method = calendar.Value("METHOD")?.Trim().ToUpperInvariant() };

        // The event itself has no RECURRENCE-ID; its changed occurrences share its UID and have one.
        var events = calendar.Children.Where(c => c.Name == "VEVENT").ToList();
        var main = events.FirstOrDefault(e => e.First("RECURRENCE-ID") == null) ?? events.FirstOrDefault();
        if (main != null)
        {
            content.Uid = main.Value("UID");
            content.Appointment = AppointmentReader.Read(main);
            if (content.Appointment?.Recurrence != null)
                AppointmentReader.AddExceptions(content.Appointment, events.Where(e => e != main && e.First("RECURRENCE-ID") != null && e.Value("UID") == content.Uid));

            if (content.Method == "REPLY")
                content.ReplyResponse = IcalValues.ToResponse(main.First("ATTENDEE")?.Param("PARTSTAT"));
        }

        var todo = calendar.Children.FirstOrDefault(c => c.Name == "VTODO");
        if (todo != null)
        {
            content.Uid ??= todo.Value("UID");
            content.Task = TaskReader.Read(todo);
        }
        return content;
    }
}

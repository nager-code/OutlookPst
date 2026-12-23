using System;
using System.Collections.Generic;
using System.Linq;
using OutlookPst.Messaging;

namespace OutlookPst.Pim;

/// <summary>Reads the events of a calendar as appointments.</summary>
internal static class AppointmentReader
{
    /// <summary>Null for an event without a start that can be read.</summary>
    public static AppointmentItem? Read(IcalComponent e)
    {
        var start = e.First("DTSTART");
        if (start == null || !IcalTime.TryParse(start, e.Home, out var startUtc, out bool allDay)) return null;

        var a = new AppointmentItem
        {
            Subject = e.Value("SUMMARY") ?? string.Empty,
            Location = e.Value("LOCATION"),
            Body = e.Value("DESCRIPTION"),
            BodyHtml = e.Lines.FirstOrDefault(l => l.Name == "X-ALT-DESC")?.Text(e.Legacy), // one in HTML: no other is read
            StartUtc = startUtc,
            EndUtc = EndOf(e, start, startUtc, allDay),
            AllDay = allDay,
            Sensitivity = IcalValues.ToSensitivity(e.Value("CLASS")),
            Importance = IcalValues.ToImportance(e.Value("PRIORITY")),
            IsCancelled = e.Is("STATUS", "CANCELLED"),
        };
        // The zone the start is in: the one it names, or that of the calendar for a date or a floating time.
        // A time in UTC has none, so a series of it does not move with summer time.
        var zone = IcalTime.IsUtc(start.Value) ? null : IcalTime.ZoneOf(start.Param("TZID"), e.Home);
        if (zone != null) a.TimeZone = IcalTime.ZoneAt(zone, startUtc, start.Param("TZID"));

        IcalValues.AddCategories(a.Categories, e);
        ReadRecurrence(a, e, start);
        ReadPeople(a, e);
        ReadReminder(a, e);
        ReadBusyStatus(a, e);
        return a;
    }

    // An event ends at its DTEND, or after its DURATION; one of whole days that gives neither takes one day.
    private static DateTime EndOf(IcalComponent e, ContentLine start, DateTime startUtc, bool allDay)
    {
        var duration = IcalTime.ParseDuration(e.Value("DURATION")) ?? TimeSpan.Zero;
        DateTime endUtc;
        if (e.First("DTEND") is { } end && IcalTime.TryParse(end, e.Home, out var given, out _))
            endUtc = given;
        else if (allDay)
            endUtc = IcalTime.DaysLater(start, e.Home, Math.Max(1, (int)duration.TotalDays)) ?? startUtc;
        else
            endUtc = duration > TimeSpan.Zero ? IcalTime.Move(startUtc, duration) ?? startUtc : startUtc;

        // An event does not end before it starts, and one of whole days has at least one.
        if (allDay && endUtc <= startUtc) endUtc = IcalTime.DaysLater(start, e.Home, 1) ?? startUtc;
        return endUtc < startUtc ? startUtc : endUtc;
    }

    private static void ReadRecurrence(AppointmentItem a, IcalComponent e, ContentLine start)
    {
        if (e.Value("RRULE") is not { } rule) return;
        a.Recurrence = RecurrenceRule.Parse(rule, new SeriesStart(a.StartUtc, a.TimeZone ?? PstTimeZone.Utc, start.Param("TZID"), e.Home));
        if (a.Recurrence == null) return;
        foreach (var excluded in e.Lines.Where(l => l.Name == "EXDATE"))
            foreach (var value in excluded.ListValues(',', e.Legacy))
                if (IcalTime.TryParse(value, excluded.Param("TZID"), e.Home, out var deleted, out _)) a.Recurrence.DeletedOccurrencesUtc.Add(deleted);
    }

    private static void ReadPeople(AppointmentItem a, IcalComponent e)
    {
        var organizer = e.First("ORGANIZER");
        if (organizer != null)
        {
            a.OrganizerEmail = IcalValues.Address(organizer.Value);
            a.OrganizerName = organizer.Param("CN") ?? a.OrganizerEmail;
        }
        foreach (var attendee in e.Lines.Where(l => l.Name == "ATTENDEE"))
        {
            string address = IcalValues.Address(attendee.Value);
            if (address.Length == 0 || string.Equals(address, a.OrganizerEmail, StringComparison.OrdinalIgnoreCase)) continue;
            string role = (attendee.Param("ROLE") ?? string.Empty).ToUpperInvariant();
            string kind = (attendee.Param("CUTYPE") ?? string.Empty).ToUpperInvariant();
            a.Attendees.Add(new AttendeeItem
            {
                DisplayName = attendee.Param("CN") ?? address,
                EmailAddress = address,
                Type = kind == "RESOURCE" || kind == "ROOM" || role == "NON-PARTICIPANT" ? PstAttendeeType.Resource
                    : role == "OPT-PARTICIPANT" ? PstAttendeeType.Optional
                    : PstAttendeeType.Required,
                Response = IcalValues.ToResponse(attendee.Param("PARTSTAT")),
            });
        }
    }

    // Outlook reminds once, before the start: the first alarm that does that.
    private static void ReadReminder(AppointmentItem a, IcalComponent e)
    {
        if (IcalValues.AlarmTimes(e, a.StartUtc, a.EndUtc).FirstOrDefault(fires => fires <= a.StartUtc) is { } reminder)
            a.ReminderMinutesBeforeStart = (int)(a.StartUtc - reminder).TotalMinutes;
    }

    private static void ReadBusyStatus(AppointmentItem a, IcalComponent e)
    {
        switch (e.Value("X-MICROSOFT-CDO-BUSYSTATUS")?.Trim().ToUpperInvariant())
        {
            case null when e.Is("TRANSP", "TRANSPARENT"):
            case "FREE":
                a.BusyStatus = PstBusyStatus.Free;
                break;
            case "TENTATIVE": a.BusyStatus = PstBusyStatus.Tentative; break;
            case "OOF": a.BusyStatus = PstBusyStatus.OutOfOffice; break;
        }
    }

    /// <summary>
    /// Records the changed occurrences of a series. Each names the occurrence it replaces in RECURRENCE-ID. One that was
    /// changed more than once may be there with every change: the highest SEQUENCE counts, and of equal ones the last in
    /// the file.
    /// </summary>
    public static void AddExceptions(AppointmentItem series, IEnumerable<IcalComponent> occurrences)
    {
        var latest = new Dictionary<DateTime, (int Sequence, IcalComponent Changed)>();
        foreach (var changed in occurrences)
        {
            if (!IcalTime.TryParse(changed.First("RECURRENCE-ID")!, changed.Home, out var original, out _)) continue; // it names no occurrence
            int sequence = IcalValues.TryParseInt(changed.Value("SEQUENCE"), out int n) ? n : 0;
            if (!latest.TryGetValue(original, out var known) || sequence >= known.Sequence) latest[original] = (sequence, changed);
        }
        foreach (var (original, (_, changed)) in latest) AddException(series, original, changed);
    }

    private static void AddException(AppointmentItem series, DateTime original, IcalComponent changed)
    {
        if (changed.Is("STATUS", "CANCELLED"))
        {
            series.Recurrence!.DeletedOccurrencesUtc.Add(original);
            return;
        }
        var item = Read(changed);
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
}

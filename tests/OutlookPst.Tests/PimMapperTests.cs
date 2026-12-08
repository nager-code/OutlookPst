using System.Text;
using OutlookPst.Messaging;
using OutlookPst.Pim;
using OutlookPst.Tests.Support;

namespace OutlookPst.Tests;

/// <summary>vCard contacts and iCalendar events and to-dos turned into PST items.</summary>
public sealed class PimMapperTests : IDisposable
{
    private readonly TempDirectory _dir = new();

    public void Dispose() => _dir.Dispose();

    [Fact]
    public void A_vcard_fills_name_company_addresses_and_phones()
    {
        var contact = VcardMapper.ToContactItem("""
            BEGIN:VCARD
            VERSION:3.0
            FN:Dr. Erica Mustermann
            N:Mustermann;Erica;;Dr.;
            ORG:Example GmbH;Sales
            TITLE:Head of Sales
            EMAIL;TYPE=INTERNET,WORK:erica@example.com
            TEL;TYPE=CELL:+49 170 1234567
            ADR;TYPE=WORK:;;Hauptstraße 1;Berlin;;10115;Germany
            END:VCARD
            """);

        Assert.Equal("Dr. Erica Mustermann", contact.DisplayName);
        Assert.Equal("Erica", contact.GivenName);
        Assert.Equal("Mustermann", contact.Surname);
        Assert.Equal("Example GmbH", contact.Company);
        Assert.Equal("Sales", contact.Department);
        Assert.Equal("Head of Sales", contact.JobTitle);
        Assert.Equal("erica@example.com", contact.Email);
        Assert.Equal("+49 170 1234567", contact.MobilePhone);
        Assert.Equal("Berlin", contact.BusinessAddress?.City);
    }

    [Fact]
    public void A_parameter_given_several_times_is_one_list()
    {
        var contact = VcardMapper.ToContactItem(Card("TEL;TYPE=VOICE;TYPE=PREF;TYPE=CELL:+49 170 1234567", "TEL;HOME;VOICE:+49 30 1234567"));

        Assert.Equal("+49 170 1234567", contact.MobilePhone);
        Assert.Equal("+49 30 1234567", contact.HomePhone);
    }

    [Fact]
    public void Lists_of_any_length_are_read_once()
    {
        // Each of these took time growing with the square of its length: 200,000 entries took minutes.
        const int count = 200_000;
        var names = Enumerable.Range(0, count).Select(i => "k" + i).ToList();
        var watch = System.Diagnostics.Stopwatch.StartNew();

        var contact = VcardMapper.ToContactItem(Card("CATEGORIES:" + string.Join(",", names) + ",k0,k1"));
        Assert.Equal(names, contact.Categories);

        var appointment = IcalMapper.ToAppointmentItem(
            "BEGIN:VCALENDAR\r\nBEGIN:VEVENT\r\nUID:u\r\nDTSTART:20240101T100000Z\r\nCATEGORIES:" + string.Join(",", names) + ",k0\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n");
        Assert.Equal(names, appointment.Categories);

        long before = GC.GetAllocatedBytesForCurrentThread();
        string phone = "TEL;WORK" + string.Concat(Enumerable.Repeat(";a", count)) + ":+49 30 1234567";
        contact = VcardMapper.ToContactItem(Card(phone));
        Assert.Equal("+49 30 1234567", contact.BusinessPhone);
        Assert.True(GC.GetAllocatedBytesForCurrentThread() - before < phone.Length * 200L, "the parameters were copied again and again");

        Assert.True(watch.Elapsed < TimeSpan.FromSeconds(20), $"took {watch.Elapsed}");
    }

    private static string Card(params string[] lines) =>
        "BEGIN:VCARD\r\nVERSION:3.0\r\nN:Doe;John\r\n" + string.Join("\r\n", lines) + "\r\nEND:VCARD\r\n";

    [Fact]
    public void A_weekly_event_keeps_its_recurrence_and_time_zone()
    {
        var appointment = IcalMapper.ToAppointmentItem("""
            BEGIN:VCALENDAR
            VERSION:2.0
            BEGIN:VEVENT
            UID:weekly-1@example.com
            SUMMARY:Team meeting
            LOCATION:Room 4
            DTSTART;TZID=Europe/Berlin:20260302T090000
            DTEND;TZID=Europe/Berlin:20260302T100000
            RRULE:FREQ=WEEKLY;BYDAY=MO;COUNT=10
            END:VEVENT
            END:VCALENDAR
            """);

        Assert.Equal("Team meeting", appointment.Subject);
        Assert.Equal("Room 4", appointment.Location);
        Assert.Equal(new DateTime(2026, 3, 2, 8, 0, 0, DateTimeKind.Utc), appointment.StartUtc);
        Assert.NotNull(appointment.Recurrence);
        Assert.Equal(RecurrenceFrequency.Weekly, appointment.Recurrence.Frequency);
    }

    [Theory]
    [InlineData("DTSTART;TZID=Europe/Berlin:99990101T090000")]
    [InlineData("DTSTART;VALUE=DATE:99991231")]
    [InlineData("DTSTART:20240101T090000Z\r\nDTEND:00010101T000000Z")]
    [InlineData("DTSTART:20240101T090000Z\r\nDURATION:P9999999D")]
    [InlineData("DTSTART:20240101T090000Z\r\nDURATION:P99999999D")]
    [InlineData("DTSTART:20240101T090000Z\r\nDURATION:P2147483647W")]
    [InlineData("DTSTART:20240101T090000Z\r\nDURATION:PT2147483647H")]
    [InlineData("DTSTART:20240101T090000Z\r\nDURATION:-P999999D")]
    [InlineData("DTSTART;TZID=Antarctica/Troll:20240331T010000")]
    [InlineData("DTSTART;TZID=Pacific/Apia:20111230T120000")]
    [InlineData("DTSTART;TZID=Europe:20240101T090000")]
    [InlineData("DTSTART;TZID=Europe/Berlin:20240101T090000\r\nRRULE:FREQ=DAILY;COUNT=3\r\nEXDATE:99991231T235959Z")]
    [InlineData("DTSTART;TZID=America/New_York:20240101T090000\r\nRRULE:FREQ=DAILY;COUNT=3\r\nEXDATE:00010101T000000Z")]
    [InlineData("DTSTART:20240101T090000Z\r\nRRULE:FREQ=DAILY;UNTIL=00010101T000000Z")]
    [InlineData("DTSTART:20240101T090000Z\r\nBEGIN:VALARM\r\nTRIGGER:-P99999999D\r\nEND:VALARM")]
    [InlineData("DTSTART:20240101T090000Z\r\nBEGIN:VALARM\r\nTRIGGER:-P999999D\r\nEND:VALARM")]
    public void An_event_with_a_time_no_calendar_can_hold_is_still_imported(string lines)
    {
        var path = _dir.File("extreme.pst");
        using (var session = Pst.Create(path))
        {
            session.SetSpecialFolder("Calendar", SpecialFolder.Calendar);
            session.AddIcal("Calendar", Encoding.ASCII.GetBytes(Event(lines)));
            Assert.Empty(session.Complete().Failures);
        }

        Assert.Equal(["Lunch"], XstSnapshot.Read(path).SubjectsIn("Calendar"));
    }

    [Theory]
    [InlineData("DTSTART;TZID=America/New_York:00010101T000000\r\nRRULE:FREQ=DAILY;COUNT=2")]
    [InlineData("DTSTART:00010101T000000Z\r\nRRULE:FREQ=DAILY;COUNT=2")]
    [InlineData("DTSTART:15000101T000000Z")]
    [InlineData("DTSTART:tomorrow")]
    [InlineData("LOCATION:no start at all")]
    public void An_event_without_a_start_that_can_be_read_is_no_event(string lines)
    {
        string ics = Event(lines);
        Assert.Null(IcalMapper.Parse(ics).Appointment);

        // Storing it would mean making up the day it is on, so the caller is told instead.
        var path = _dir.File("no-start.pst");
        using (var session = Pst.Create(path))
        {
            session.SetSpecialFolder("Calendar", SpecialFolder.Calendar);
            Assert.Throws<FormatException>(() => session.AddIcal("Calendar", Encoding.ASCII.GetBytes(ics)));
            Assert.Throws<FormatException>(() => session.AddIcal("Calendar", "BEGIN:VCALENDAR\r\nEND:VCALENDAR\r\n"u8.ToArray()));
            session.AddIcal("Calendar", Encoding.ASCII.GetBytes(Event("DTSTART:20240101T090000Z")));
            Assert.Empty(session.Complete().Failures);
        }

        Assert.Equal(["Lunch"], XstSnapshot.Read(path).SubjectsIn("Calendar"));
    }

    [Theory]
    [InlineData("DUE:00010101T000000Z")]
    [InlineData("DUE:99991231T090000Z\r\nBEGIN:VALARM\r\nTRIGGER:P1D\r\nEND:VALARM")]
    [InlineData("DUE:20240101T090000Z\r\nBEGIN:VALARM\r\nTRIGGER:-P999999D\r\nEND:VALARM")]
    [InlineData("DUE:20240101T090000Z\r\nDTSTART:00010101T000000Z\r\nCOMPLETED:15001231T000000Z\r\nBEGIN:VALARM\r\nTRIGGER;VALUE=DATE-TIME:00010101T000000Z\r\nEND:VALARM")]
    public void A_task_with_a_time_no_calendar_can_hold_is_still_imported(string lines)
    {
        var path = _dir.File("extreme-task.pst");
        using (var session = Pst.Create(path))
        {
            session.SetSpecialFolder("Tasks", SpecialFolder.Tasks);
            session.AddIcal("Tasks", Encoding.ASCII.GetBytes("BEGIN:VCALENDAR\r\nBEGIN:VTODO\r\nSUMMARY:Report\r\n" + lines + "\r\nEND:VTODO\r\nEND:VCALENDAR\r\n"));
            Assert.Empty(session.Complete().Failures);
        }

        Assert.Equal(["Report"], XstSnapshot.Read(path).SubjectsIn("Tasks"));
    }

    [Fact]
    public void Times_outside_the_calendar_are_left_out_or_become_its_last_day()
    {
        var last = new DateTime(4500, 12, 31, 23, 59, 59, DateTimeKind.Utc);
        var start = new DateTime(2024, 1, 1, 9, 0, 0, DateTimeKind.Utc);

        // later than Outlook's last day: that day
        Assert.Equal(last, IcalMapper.ToAppointmentItem(Event("DTSTART;TZID=Europe/Berlin:99990101T090000")).StartUtc);
        Assert.Equal(last, IcalMapper.ToAppointmentItem(Event("DTSTART:20240101T090000Z\r\nDTEND:99991231T235959Z")).EndUtc);

        // an end before 1601, or a length no calendar has, is no end: the event ends when it starts
        Assert.Equal(start, IcalMapper.ToAppointmentItem(Event("DTSTART:20240101T090000Z\r\nDTEND:00010101T000000Z")).EndUtc);
        Assert.Equal(start, IcalMapper.ToAppointmentItem(Event("DTSTART:20240101T090000Z\r\nDURATION:P2147483647W")).EndUtc);
        Assert.Equal(start.AddDays(36500), IcalMapper.ToAppointmentItem(Event("DTSTART:20240101T090000Z\r\nDURATION:P36500D")).EndUtc);

        // an excluded day before 1601 excludes nothing
        var series = IcalMapper.ToAppointmentItem(Event("DTSTART:20240101T090000Z\r\nRRULE:FREQ=DAILY;COUNT=3\r\nEXDATE:00010101T000000Z,20240102T090000Z"));
        Assert.Equal([start.AddDays(1)], series.Recurrence!.DeletedOccurrencesUtc);

        // a reminder that would ring before 1601 is no reminder
        Assert.Null(IcalMapper.ToAppointmentItem(Event("DTSTART:20240101T090000Z\r\nBEGIN:VALARM\r\nTRIGGER:-P999999D\r\nEND:VALARM")).ReminderMinutesBeforeStart);
        Assert.Equal(15, IcalMapper.ToAppointmentItem(Event("DTSTART:20240101T090000Z\r\nBEGIN:VALARM\r\nTRIGGER:-PT15M\r\nEND:VALARM")).ReminderMinutesBeforeStart);

        var task = IcalMapper.ToTaskItem("BEGIN:VCALENDAR\r\nBEGIN:VTODO\r\nSUMMARY:Report\r\nDUE:00010101T000000Z\r\nDTSTART:20240101T090000Z\r\nCOMPLETED:garbage\r\nEND:VTODO\r\nEND:VCALENDAR\r\n");
        Assert.Null(task.DueUtc);
        Assert.Null(task.CompletedUtc);
        Assert.Equal(start, task.StartUtc);
    }

    [Fact]
    public void A_time_the_clocks_skip_is_read_with_the_offset_before_the_gap()
    {
        // 02:30 does not exist in Berlin on the night the clocks go from 02:00 to 03:00: it is 03:30.
        var berlin = IcalMapper.ToAppointmentItem(Event("DTSTART;TZID=Europe/Berlin:20240331T023000"));
        Assert.Equal(new DateTime(2024, 3, 31, 1, 30, 0, DateTimeKind.Utc), berlin.StartUtc);

        // A name that is no zone is read as UTC; where zones are files, "Europe" is their directory.
        var directory = IcalMapper.ToAppointmentItem(Event("DTSTART;TZID=Europe:20240101T090000"));
        Assert.Equal(new DateTime(2024, 1, 1, 9, 0, 0, DateTimeKind.Utc), directory.StartUtc);

        // Troll station moves its clocks by two hours, from 01:00 to 03:00. Not every system has its rules.
        Assert.SkipUnless(TimeZoneInfo.TryFindSystemTimeZoneById("Antarctica/Troll", out var troll) && troll.IsInvalidTime(new DateTime(2024, 3, 31, 2, 0, 0)) && troll.IsInvalidTime(new DateTime(2024, 3, 31, 1, 0, 0)), "this system does not know the two-hour gap");
        var station = IcalMapper.ToAppointmentItem(Event("DTSTART;TZID=Antarctica/Troll:20240331T020000"));
        Assert.Equal(new DateTime(2024, 3, 31, 2, 0, 0, DateTimeKind.Utc), station.StartUtc);
    }

    private static string Event(string lines) =>
        "BEGIN:VCALENDAR\r\nBEGIN:VEVENT\r\nUID:x@example.com\r\nSUMMARY:Lunch\r\n" + lines + "\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n";

    [Fact]
    public void Contacts_and_events_from_files_land_in_their_folders()
    {
        var path = _dir.File("pim.pst");
        using (var session = Pst.Create(path))
        {
            session.SetSpecialFolder("Contacts", SpecialFolder.Contacts);
            session.AddVcard("Contacts", Encoding.UTF8.GetBytes("BEGIN:VCARD\r\nVERSION:3.0\r\nFN:Bob\r\nN:;Bob;;;\r\nEND:VCARD\r\n"));
            session.SetSpecialFolder("Calendar", SpecialFolder.Calendar);
            session.AddIcal("Calendar", Encoding.UTF8.GetBytes(
                "BEGIN:VCALENDAR\r\nBEGIN:VEVENT\r\nSUMMARY:Lunch\r\nDTSTART:20260310T120000Z\r\nDTEND:20260310T130000Z\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n"));
            Assert.Empty(session.Complete().Failures);
        }

        var store = XstSnapshot.Read(path);
        Assert.Single(store.In("Contacts"));
        Assert.Equal(["Lunch"], store.SubjectsIn("Calendar"));
    }
}

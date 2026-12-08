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

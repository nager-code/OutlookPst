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
    public void A_vcard_2_1_with_quoted_printable_values_is_read()
    {
        // What Android and many phones write: UTF-8, every value with a special character encoded.
        var contact = VcardMapper.ToContactItem(Encoding.ASCII.GetBytes(
            "BEGIN:VCARD\r\nVERSION:2.1\r\n" +
            "N;CHARSET=UTF-8;ENCODING=QUOTED-PRINTABLE:M=C3=BCller;J=C3=BCrgen;;;\r\n" +
            "FN;CHARSET=UTF-8;ENCODING=QUOTED-PRINTABLE:J=C3=BCrgen M=C3=BCller\r\n" +
            "ORG;ENCODING=QUOTED-PRINTABLE:Gr=C3=B6=C3=9Fe GmbH\r\n" +
            "ADR;WORK;CHARSET=UTF-8;ENCODING=QUOTED-PRINTABLE:;;Hauptstra=C3=9Fe 1=0D=0AHinterhaus;M=C3=BCnchen;;80331;Deutschland\r\n" +
            "NOTE;CHARSET=UTF-8;QUOTED-PRINTABLE:A note that is long enough to be broken: a=3Db, 100=\r\n" +
            " =E2=82=AC and a lone = sign=\r\n" +
            ".\r\n" +
            "TEL;CELL:+49 170 1234567\r\n" +
            "END:VCARD\r\n"));

        Assert.Equal("Müller", contact.Surname);
        Assert.Equal("Jürgen", contact.GivenName);
        Assert.Equal("Jürgen Müller", contact.DisplayName);
        Assert.Equal("Größe GmbH", contact.Company);
        Assert.Equal("Hauptstraße 1\r\nHinterhaus", contact.BusinessAddress!.Street);
        Assert.Equal("München", contact.BusinessAddress.City);
        Assert.Equal("A note that is long enough to be broken: a=b, 100 € and a lone = sign.", contact.Notes);
        Assert.Equal("+49 170 1234567", contact.MobilePhone);
    }

    [Fact]
    public void A_vcard_written_in_a_windows_codepage_is_read_in_it()
    {
        // What Outlook writes: the codepage of the system, named on a line only when it is not the western one.
        var western = CodePagesEncodingProvider.Instance.GetEncoding(1252)!;
        var contact = VcardMapper.ToContactItem(western.GetBytes(
            "BEGIN:VCARD\r\nVERSION:2.1\r\n" +
            "N;LANGUAGE=de:Müller;Jürgen\r\nFN:Jürgen Müller\r\nORG:Größe GmbH\r\nNOTE:100 €\r\n" +
            "ADR;WORK;PREF;ENCODING=QUOTED-PRINTABLE:;;Hauptstra=DFe 1;K=F6ln;;50667;Deutschland\r\n" +
            "END:VCARD\r\n"));

        Assert.Equal("Müller", contact.Surname);
        Assert.Equal("Jürgen Müller", contact.DisplayName);
        Assert.Equal("Größe GmbH", contact.Company);
        Assert.Equal("100 €", contact.Notes);
        Assert.Equal("Hauptstraße 1", contact.BusinessAddress!.Street);
        Assert.Equal("Köln", contact.BusinessAddress.City);

        var central = CodePagesEncodingProvider.Instance.GetEncoding(1250)!;
        contact = VcardMapper.ToContactItem(central.GetBytes(
            "BEGIN:VCARD\r\nVERSION:2.1\r\n" +
            "N;LANGUAGE=cs;CHARSET=windows-1250:Dvořák;Jiří\r\n" +
            "FN;CHARSET=windows-1250;ENCODING=QUOTED-PRINTABLE:Ji=F8=ED Dvo=F8=E1k\r\n" +
            "ORG;CHARSET=no-such-charset:Škoda\r\n" +
            "END:VCARD\r\n"));

        Assert.Equal("Dvořák", contact.Surname);
        Assert.Equal("Jiří", contact.GivenName);
        Assert.Equal("Jiří Dvořák", contact.DisplayName);
        Assert.Equal("Škoda", contact.Company); // Š is the same byte in both codepages

        // a charset that is known but no longer read is like one that is not known
        contact = VcardMapper.ToContactItem("BEGIN:VCARD\r\nVERSION:2.1\r\nN;CHARSET=UTF-7;ENCODING=QUOTED-PRINTABLE:M=C3=BCller\r\nEND:VCARD\r\n");
        Assert.Equal("Müller", contact.Surname);

        // UTF-16 with its mark, as an editor on Windows saves "Unicode"
        contact = VcardMapper.ToContactItem(Encoding.Unicode.GetPreamble().Concat(Encoding.Unicode.GetBytes("BEGIN:VCARD\r\nVERSION:3.0\r\nN:Dvořák;Jiří\r\nEND:VCARD\r\n")).ToArray());
        Assert.Equal("Dvořák", contact.Surname);
    }

    [Fact]
    public void Numbers_of_a_calendar_are_read_whatever_the_culture()
    {
        // In Arabic, as in 57 other cultures, the minus sign starts with a mark of the direction of text: "-1" and
        // "+12" are no numbers there.
        var culture = System.Globalization.CultureInfo.CurrentCulture;
        System.Globalization.CultureInfo.CurrentCulture = new System.Globalization.CultureInfo("ar-EG");
        try
        {
            var content = IcalMapper.Parse("""
                BEGIN:VCALENDAR
                BEGIN:VEVENT
                DTSTART:20240131T100000Z
                DTEND:20240131T110000Z
                SUMMARY:Last Friday
                RRULE:FREQ=MONTHLY;BYDAY=FR;BYSETPOS=-1;COUNT=+12
                END:VEVENT
                END:VCALENDAR
                """);
            var recurrence = content.Appointment!.Recurrence!;
            Assert.Equal(5, recurrence.WeekOfMonth);
            Assert.Equal(12, recurrence.Count);
        }
        finally
        {
            System.Globalization.CultureInfo.CurrentCulture = culture;
        }
    }

    [Fact]
    public void A_birthday_before_1601_is_left_out()
    {
        var path = _dir.File("birthday.pst");
        using (var session = Pst.Create(path))
        {
            session.SetSpecialFolder("Contacts", SpecialFolder.Contacts);
            session.AddVcard("Contacts", "BEGIN:VCARD\r\nVERSION:3.0\r\nFN:Bob\r\nN:;Bob;;;\r\nBDAY:09800229\r\nANNIVERSARY:0001-01-01\r\nEND:VCARD\r\n"u8.ToArray());
            Assert.Empty(session.Complete().Failures);
        }
        Assert.Single(XstSnapshot.Read(path).In("Contacts"));

        var contact = VcardMapper.ToContactItem("BEGIN:VCARD\r\nVERSION:3.0\r\nN:;Bob;;;\r\nBDAY:0980-02-28\r\nANNIVERSARY:1601-01-01\r\nEND:VCARD\r\n");
        Assert.Null(contact.Birthday);
        Assert.Equal(new DateTime(1601, 1, 1, 0, 0, 0, DateTimeKind.Utc), contact.Anniversary);
    }

    [Fact]
    public void Only_a_quoted_printable_value_goes_on_after_an_equals_sign()
    {
        var contact = VcardMapper.ToContactItem("BEGIN:VCARD\r\nVERSION:3.0\r\nN:Doe;John\r\nNOTE:x=\r\nTITLE:=C3=BC\r\nEND:VCARD\r\n");

        Assert.Equal("x=", contact.Notes);
        Assert.Equal("=C3=BC", contact.JobTitle);
    }

    [Fact]
    public void A_calendar_file_in_the_old_format_or_a_windows_codepage_is_read()
    {
        // vCalendar 1.0, which Outlook writes as .vcs, encodes like vCard 2.1
        var old = IcalMapper.ToAppointmentItem(Encoding.ASCII.GetBytes(
            "BEGIN:VCALENDAR\r\nVERSION:1.0\r\nBEGIN:VEVENT\r\nDTSTART:20240101T090000Z\r\nDTEND:20240101T100000Z\r\n" +
            "SUMMARY;ENCODING=QUOTED-PRINTABLE:Gr=C3=BC=C3=9Fe\r\n" +
            "DESCRIPTION;ENCODING=QUOTED-PRINTABLE:Erste Zeile=0D=0A=\r\nZweite Zeile\r\n" +
            "END:VEVENT\r\nEND:VCALENDAR\r\n"));
        Assert.Equal("Grüße", old.Subject);
        Assert.Equal("Erste Zeile\r\nZweite Zeile", old.Body);
        Assert.Equal(new DateTime(2024, 1, 1, 10, 0, 0, DateTimeKind.Utc), old.EndUtc);

        var western = CodePagesEncodingProvider.Instance.GetEncoding(1252)!;
        var path = _dir.File("codepage.pst");
        using (var session = Pst.Create(path))
        {
            session.SetSpecialFolder("Calendar", SpecialFolder.Calendar);
            session.AddIcal("Calendar", western.GetBytes(Event("DTSTART:20240101T090000Z").Replace("Lunch", "Größe – 100 €")));
            Assert.Empty(session.Complete().Failures);
        }
        Assert.Equal(["Größe – 100 €"], XstSnapshot.Read(path).SubjectsIn("Calendar"));
    }

    [Fact]
    public void A_parameter_given_several_times_is_one_list()
    {
        var contact = VcardMapper.ToContactItem(Card("TEL;TYPE=VOICE;TYPE=PREF;TYPE=CELL:+49 170 1234567", "TEL;HOME;VOICE:+49 30 1234567"));

        Assert.Equal("+49 170 1234567", contact.MobilePhone);
        Assert.Equal("+49 30 1234567", contact.HomePhone);
    }

    [Fact]
    public void A_backslash_is_an_escape_from_vcard_3_0_on_and_text_before()
    {
        // vCard 2.1 escapes only a semicolon in a list, wherever in the card its VERSION stands
        var plain = VcardMapper.ToContactItem("""
            BEGIN:VCARD
            FN:Bob
            N:Doe\;Smith;Bob
            NOTE:C:\new\Bob
            VERSION:2.1
            END:VCARD
            """);
        Assert.Equal(@"C:\new\Bob", plain.Notes);
        Assert.Equal("Doe;Smith", plain.Surname);
        Assert.Equal("Bob", plain.GivenName);

        // in quoted-printable too, and an encoded semicolon is text, not the end of a part
        var encoded = VcardMapper.ToContactItem("""
            BEGIN:VCARD
            VERSION:2.1
            FN:Bob
            NOTE;ENCODING=QUOTED-PRINTABLE:C:=5Cnew=5CBob=0D=0Aline2
            ADR;HOME;ENCODING=QUOTED-PRINTABLE:;;Hauptstr. 1=3B Hinterhaus;Berlin;;10115;Germany
            END:VCARD
            """);
        Assert.Equal("C:\\new\\Bob\r\nline2", encoded.Notes);
        Assert.Equal("Hauptstr. 1; Hinterhaus", encoded.HomeAddress?.Street);
        Assert.Equal("Berlin", encoded.HomeAddress?.City);
        Assert.Equal("10115", encoded.HomeAddress?.PostalCode);

        var escaped = VcardMapper.ToContactItem("""
            BEGIN:VCARD
            VERSION:3.0
            FN:Bob
            NOTE:C:\\new\\Bob\nline2
            END:VCARD
            """);
        Assert.Equal("C:\\new\\Bob\nline2", escaped.Notes);

        // vCalendar 1.0 is written like vCard 2.1, iCalendar 2.0 like vCard 3.0
        static string Calendar(string version, string description) =>
            $"BEGIN:VCALENDAR\r\nVERSION:{version}\r\nBEGIN:VEVENT\r\nDTSTART:20240101T090000Z\r\nDESCRIPTION:{description}\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n";
        Assert.Equal(@"C:\new", IcalMapper.ToAppointmentItem(Calendar("1.0", @"C:\new")).Body);
        Assert.Equal("C:\\new\nx", IcalMapper.ToAppointmentItem(Calendar("2.0", @"C:\\new\nx")).Body);
    }

    [Fact]
    public void A_quoted_parameter_keeps_its_semicolons_and_its_escaped_quotes()
    {
        var a = IcalMapper.ToAppointmentItem("""
            BEGIN:VCALENDAR
            BEGIN:VEVENT
            DTSTART:20260302T100000Z
            ORGANIZER;CN="Doe; John":mailto:john@example.com
            ATTENDEE;CN="Roe, Jane; PhD";ROLE=OPT-PARTICIPANT;PARTSTAT=ACCEPTED:mailto:jane@example.com
            ATTENDEE;CN="George ^'Bud^' Herbert";CUTYPE=INDIVIDUAL:mailto:bud@example.com
            END:VEVENT
            END:VCALENDAR
            """);

        Assert.Equal("Doe; John", a.OrganizerName);
        Assert.Equal("john@example.com", a.OrganizerEmail);
        Assert.Collection(a.Attendees,
            jane =>
            {
                Assert.Equal("Roe, Jane; PhD", jane.DisplayName);
                Assert.Equal(AttendeeType.Optional, jane.Type);
                Assert.Equal(MeetingResponse.Accepted, jane.Response);
            },
            bud => Assert.Equal("George \"Bud\" Herbert", bud.DisplayName)); // RFC 6868
    }

    [Fact]
    public void A_folder_that_is_null_is_refused_before_the_file_is_read()
    {
        byte[] card = Encoding.UTF8.GetBytes(Card("FN:Bob")), ics = Encoding.UTF8.GetBytes(Event("DTSTART:20260302T100000Z"));
        Assert.Throws<ArgumentNullException>("folder", () => PimExtensions.AddVcard(null!, card));
        Assert.Throws<ArgumentNullException>("folder", () => PimExtensions.AddIcal(null!, ics));
        Assert.Throws<ArgumentNullException>("folder", () => PimExtensions.AddVcardFile(null!, "missing.vcf"));
        Assert.Throws<ArgumentNullException>("folder", () => PimExtensions.AddIcalFile(null!, "missing.ics"));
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

    private static Recurrence? Rule(string rule, string start = "DTSTART:20260302T100000Z") =>
        IcalMapper.ToAppointmentItem(Event($"{start}\r\nDTEND:20260302T110000Z\r\nRRULE:{rule}")).Recurrence;

    [Theory]
    [InlineData("FREQ=HOURLY;INTERVAL=2")]
    [InlineData("FREQ=SECONDLY")]
    [InlineData("INTERVAL=2;COUNT=5")] // no frequency
    [InlineData("FREQ=MONTHLY;BYDAY=1MO,3MO")]
    [InlineData("FREQ=MONTHLY;BYDAY=MO;BYSETPOS=1,-1")]
    public void A_rule_a_calendar_cannot_hold_leaves_one_occurrence_and_does_not_become_another_rule(string rule)
    {
        var appointment = IcalMapper.ToAppointmentItem(Event($"DTSTART:20260302T100000Z\r\nDTEND:20260302T110000Z\r\nRRULE:{rule}\r\nEXDATE:20260303T100000Z"));

        Assert.Null(appointment.Recurrence);
        Assert.Equal(new DateTime(2026, 3, 2, 10, 0, 0, DateTimeKind.Utc), appointment.StartUtc);
    }

    [Fact]
    public void The_end_of_a_rule_is_read_where_it_can_be_and_never_made_up()
    {
        Assert.Equal(RecurrenceEnd.Never, Rule("FREQ=DAILY;UNTIL=garbage")!.End); // not the day of the import
        var dashed = Rule("FREQ=DAILY;UNTIL=2026-12-31")!;
        Assert.Equal((RecurrenceEnd.ByDate, new DateTime(2026, 12, 31, 0, 0, 0, DateTimeKind.Utc)), (dashed.End, dashed.UntilUtc));
        // a floating end is in the zone of the start
        var floating = Rule("FREQ=DAILY;UNTIL=20261231T235959", "DTSTART;TZID=Europe/Berlin:20260302T100000")!;
        Assert.Equal(new DateTime(2026, 12, 31, 22, 59, 59, DateTimeKind.Utc), floating.UntilUtc);
        // a count of none is no count
        Assert.Equal(RecurrenceEnd.Never, Rule("FREQ=DAILY;COUNT=0")!.End);
        Assert.Equal(RecurrenceEnd.Never, Rule("FREQ=DAILY;COUNT=-5")!.End);
        // a position that cannot be read does not take the one of BYDAY away
        Assert.Equal(2, Rule("FREQ=MONTHLY;BYDAY=2TU;BYSETPOS=x")!.WeekOfMonth);
        // the same position for several weekdays: the last weekday of the month
        var lastWeekday = Rule("FREQ=MONTHLY;BYDAY=MO,TU,WE,TH,FR;BYSETPOS=-1")!;
        Assert.Equal(5, lastWeekday.WeekOfMonth);
        Assert.Equal(RecurrenceDays.Monday | RecurrenceDays.Tuesday | RecurrenceDays.Wednesday | RecurrenceDays.Thursday | RecurrenceDays.Friday, lastWeekday.Days);
    }

    // When the first occurrences of an event are, in its zone; empty when its rule was left out.
    private static string Occurrences(string start, string rule, int count = 4)
    {
        var a = IcalMapper.ToAppointmentItem(Event($"DTSTART;TZID=Europe/Berlin:{start}T090000\r\nDURATION:PT1H\r\nRRULE:{rule}"));
        if (a.Recurrence == null) return string.Empty;
        return string.Join(" ", RecurrenceBuilder.GetOccurrenceStartsUtc(a.Recurrence, a.StartUtc, a.TimeZone!, count)
            .Select(d => a.TimeZone!.ToLocal(d).ToString("yyMMdd", System.Globalization.CultureInfo.InvariantCulture)));
    }

    [Theory]
    [InlineData("20260306", "FREQ=DAILY;BYDAY=MO,TU,WE,TH,FR", "260306 260309 260310 260311")] // no weekend
    [InlineData("20260302", "FREQ=MONTHLY;BYDAY=MO", "260302 260309 260316 260323")] // every Monday
    [InlineData("20260228", "FREQ=MONTHLY;BYMONTHDAY=-1", "260228 260331 260430 260531")] // the last day
    [InlineData("20260228", "FREQ=MONTHLY;BYMONTHDAY=28,29,30,31;BYSETPOS=-1", "260228 260331 260430 260531")]
    [InlineData("20260315", "FREQ=MONTHLY;BYMONTHDAY=15", "260315 260415 260515 260615")]
    [InlineData("20260302", "FREQ=YEARLY;BYMONTH=3,9", "260302 260902 270302 270902")] // every sixth month
    [InlineData("20260302", "FREQ=YEARLY;BYMONTH=1,2,3,4,5,6,7,8,9,10,11,12", "260302 260402 260502 260602")]
    [InlineData("20260307", "FREQ=WEEKLY;INTERVAL=2;BYDAY=SA,SU", "260307 260308 260321 260322")] // weeks start on Monday
    [InlineData("20260307", "FREQ=WEEKLY;INTERVAL=2;BYDAY=SA,SU;WKST=SU", "260307 260315 260321 260329")]
    [InlineData("20260302", "FREQ=YEARLY;BYMONTH=3;BYDAY=1MO", "260302 270301 280306 290305")]
    [InlineData("20260302", "FREQ=YEARLY;BYMONTH=3;BYMONTHDAY=2", "260302 270302 280302 290302")]
    [InlineData("20260302", "FREQ=DAILY;BYHOUR=9;BYMINUTE=0;BYSECOND=0", "260302 260303 260304 260305")]
    public void A_rule_a_PST_says_in_another_way_keeps_its_days(string start, string rule, string expected) =>
        Assert.Equal(expected, Occurrences(start, rule));

    [Theory]
    [InlineData("20260302", "FREQ=DAILY;INTERVAL=2;BYDAY=MO,TU,WE,TH,FR")]
    [InlineData("20260302", "FREQ=DAILY;BYHOUR=9,17")]
    [InlineData("20260302", "FREQ=DAILY;INTERVAL=1000")]
    [InlineData("20260302", "FREQ=WEEKLY;INTERVAL=100")]
    [InlineData("20260302", "FREQ=MONTHLY;INTERVAL=100")]
    [InlineData("20260302", "FREQ=DAILY;INTERVAL=99999999999")]
    [InlineData("20260302", "FREQ=WEEKLY;BYMONTH=3;BYDAY=MO")]
    [InlineData("20260302", "FREQ=WEEKLY;BYDAY=MO,WE;BYSETPOS=1")]
    [InlineData("20260302", "FREQ=MONTHLY;INTERVAL=2;BYDAY=MO")]
    [InlineData("20260301", "FREQ=MONTHLY;BYMONTHDAY=1,15")]
    [InlineData("20260330", "FREQ=MONTHLY;BYMONTHDAY=-2")]
    [InlineData("20260320", "FREQ=MONTHLY;BYDAY=-2FR")]
    [InlineData("20260330", "FREQ=MONTHLY;BYDAY=5MO")]
    [InlineData("20260302", "FREQ=MONTHLY;BYDAY=1MO,1TU")]
    [InlineData("20260313", "FREQ=MONTHLY;BYDAY=FR;BYMONTHDAY=13")]
    [InlineData("20260302", "FREQ=YEARLY;BYMONTH=3,4")]
    [InlineData("20260302", "FREQ=YEARLY;BYDAY=9MO")]
    [InlineData("20260302", "FREQ=YEARLY;BYYEARDAY=61")]
    [InlineData("20260302", "FREQ=YEARLY;BYWEEKNO=10")]
    public void A_rule_that_picks_days_a_PST_has_no_pattern_for_is_left_out(string start, string rule) =>
        Assert.Equal(string.Empty, Occurrences(start, rule));

    [Theory]
    [InlineData("20260304T075959Z", "260302 260303")] // a second before the third occurrence
    [InlineData("20260304T080000Z", "260302 260303 260304")] // the time of it
    [InlineData("20260304T000000", "260302 260303")]
    [InlineData("20260304", "260302 260303 260304")] // a day is included
    public void A_series_ends_at_the_time_of_UNTIL_and_not_with_its_day(string until, string expected) =>
        Assert.Equal(expected, Occurrences("20260302", "FREQ=DAILY;UNTIL=" + until));

    private static AppointmentItem SeriesWithChanges(params string[] changes) => IcalMapper.ToAppointmentItem(
        "BEGIN:VCALENDAR\r\nBEGIN:VEVENT\r\nUID:x\r\nDTSTART:20260302T090000Z\r\nDTEND:20260302T100000Z\r\nRRULE:FREQ=DAILY;COUNT=5\r\nEND:VEVENT\r\n"
        + string.Concat(changes.Select(c => $"BEGIN:VEVENT\r\nUID:x\r\nRECURRENCE-ID:20260303T090000Z\r\n{c}\r\nEND:VEVENT\r\n")) + "END:VCALENDAR\r\n");

    [Fact]
    public void A_cancelled_occurrence_is_deleted_from_its_series()
    {
        var series = SeriesWithChanges("DTSTART:20260303T090000Z\r\nSTATUS:CANCELLED");
        Assert.Empty(series.Recurrence!.Exceptions);
        Assert.Equal([Utc(2026, 3, 3, 9)], series.Recurrence.DeletedOccurrencesUtc);
    }

    [Fact]
    public void Of_several_changes_to_an_occurrence_the_highest_sequence_counts()
    {
        var series = SeriesWithChanges("DTSTART:20260303T120000Z\r\nSEQUENCE:2", "DTSTART:20260303T110000Z\r\nSEQUENCE:1");
        Assert.Equal(Utc(2026, 3, 3, 12), Assert.Single(series.Recurrence!.Exceptions).StartUtc);
        // cancelled last: gone, not moved
        series = SeriesWithChanges("DTSTART:20260303T120000Z\r\nSEQUENCE:1", "STATUS:CANCELLED\r\nSEQUENCE:2");
        Assert.Empty(series.Recurrence!.Exceptions);
        Assert.Single(series.Recurrence.DeletedOccurrencesUtc);
    }

    [Fact]
    public void An_event_does_not_end_before_it_starts_and_an_all_day_one_has_a_day()
    {
        var timed = IcalMapper.ToAppointmentItem(Event("DTSTART:20260302T090000Z\r\nDTEND:20260301T090000Z"));
        Assert.Equal(timed.StartUtc, timed.EndUtc);
        var day = IcalMapper.ToAppointmentItem(Event("DTSTART;VALUE=DATE:20260302\r\nDTEND;VALUE=DATE:20260302"), Berlin);
        Assert.Equal(Utc(2026, 3, 2, 23), day.EndUtc);
    }

    [Theory]
    [InlineData("America/Winnipeg", 2025, 1)] // stays on daylight time since 2026, which newer systems know
    [InlineData("America/Vancouver", 2026, 1)]
    [InlineData("Africa/Casablanca", 2026, 1)] // two changes a year around Ramadan
    [InlineData("Europe/Dublin", 2026, 7)]
    [InlineData("Australia/Sydney", 2026, 1)]
    public void The_zone_of_an_event_gives_the_time_the_event_has(string id, int year, int month)
    {
        var a = IcalMapper.ToAppointmentItem(Event($"DTSTART;TZID={id}:{year}{month:00}12T090000\r\nRRULE:FREQ=WEEKLY"));
        Assert.Equal(new DateTime(year, month, 12, 9, 0, 0), a.TimeZone!.ToLocal(a.StartUtc));
    }

    // The value of a named time property of an item.
    private static DateTime Time(MessageItem item, uint lid) =>
        DateTime.FromFileTimeUtc(BitConverter.ToInt64(item.NamedProperties.Single(p => p.Lid == lid).Data));

    private static MessageItem Task(string lines) =>
        IcalMapper.ToTaskItem("BEGIN:VCALENDAR\r\nBEGIN:VTODO\r\nSUMMARY:t\r\n" + lines + "\r\nEND:VTODO\r\nEND:VCALENDAR\r\n", Berlin).ToMessageItem();

    [Fact]
    public void The_dates_of_a_task_are_days_in_the_zone_of_the_user()
    {
        // MS-OXOTASK: local midnight as it is, and its UTC equivalent in the common properties.
        var due = Task("DUE;VALUE=DATE:20260302\r\nCOMPLETED:20260302T233000Z\r\nRRULE:FREQ=WEEKLY");
        Assert.Equal(Utc(2026, 3, 2, 0), Time(due, ItemsLids.TaskDueDate));
        Assert.Equal(Utc(2026, 3, 1, 23), Time(due, ItemsLids.CommonEnd));
        Assert.Equal(Utc(2026, 3, 2, 23), Time(due, ItemsLids.TaskDateCompleted)); // half past midnight on the 3rd
        // repeats on Monday, as the 2nd is, not on Sunday
        Assert.Equal((int)RecurrenceDays.Monday, BitConverter.ToInt32(due.NamedProperties.Single(p => p.Lid == ItemsLids.TaskRecurrence).Data, 22));

        // a time of day is dropped, and a time in UTC is on the day it is in Berlin
        Assert.Equal(Utc(2026, 3, 2, 0), Time(Task("DUE;TZID=Europe/Berlin:20260302T170000"), ItemsLids.TaskDueDate));
        Assert.Equal(Utc(2026, 3, 3, 0), Time(Task("DUE:20260302T233000Z"), ItemsLids.TaskDueDate));

        // a task with a start date has a due date, not before it
        Assert.Equal(Utc(2026, 3, 5, 0), Time(Task("DTSTART;VALUE=DATE:20260305"), ItemsLids.TaskDueDate));
        Assert.Equal(Utc(2026, 3, 5, 0), Time(Task("DTSTART;VALUE=DATE:20260305\r\nDUE;VALUE=DATE:20260301"), ItemsLids.TaskDueDate));
    }

    [Theory]
    [InlineData("America/New_York")] // the first time is on the day before the first one here
    [InlineData("Europe/Berlin")] // and midnight of the first day is before the first time here
    public void A_task_on_the_first_day_a_PST_can_hold_is_written(string id)
    {
        var item = new TaskItem
        {
            StartUtc = DateTime.FromFileTimeUtc(0), DueUtc = DateTime.FromFileTimeUtc(0), CompletedUtc = DateTime.FromFileTimeUtc(0),
            TimeZone = PstTimeZone.FromTimeZoneInfo(TimeZoneInfo.FindSystemTimeZoneById(id), 2026, id),
            Recurrence = new Recurrence { Frequency = RecurrenceFrequency.Daily },
        }.ToMessageItem();
        Assert.Equal(DateTime.FromFileTimeUtc(0), Time(item, ItemsLids.TaskDueDate));
    }

    [Fact]
    public void A_birthday_is_stored_at_1159_UTC_and_at_midnight_without_a_zone()
    {
        var item = new ContactItem { Birthday = new DateTime(1980, 5, 10, 18, 0, 0), Anniversary = new DateTime(2005, 6, 1) }.ToMessageItem();
        DateTime Tag(ushort tag) => DateTime.FromFileTimeUtc(BitConverter.ToInt64(item.Properties.Single(p => p.PropId == tag).Data));
        Assert.Equal(new DateTime(1980, 5, 10, 11, 59, 0), Tag(PropertyTags.Birthday));
        Assert.Equal(new DateTime(2005, 6, 1, 11, 59, 0), Tag(PropertyTags.WeddingAnniversary));
        Assert.Equal(new DateTime(1980, 5, 10), Time(item, ItemsLids.BirthdayLocal));
        Assert.Equal(new DateTime(2005, 6, 1), Time(item, ItemsLids.WeddingAnniversaryLocal));
    }

    private static readonly TimeZoneInfo Berlin = TimeZoneInfo.FindSystemTimeZoneById("Europe/Berlin");

    private static DateTime Utc(int year, int month, int day, int hour) => new(year, month, day, hour, 0, 0, DateTimeKind.Utc);

    [Fact]
    public void An_all_day_event_lasts_its_day_in_the_zone_of_the_calendar()
    {
        string day = Event("DTSTART;VALUE=DATE:20260302\r\nDTEND;VALUE=DATE:20260303");
        // without a zone as before: midnight UTC
        var plain = IcalMapper.ToAppointmentItem(day);
        Assert.Equal((Utc(2026, 3, 2, 0), Utc(2026, 3, 3, 0)), (plain.StartUtc, plain.EndUtc));
        Assert.Null(plain.TimeZone);

        var berlin = IcalMapper.ToAppointmentItem(day, Berlin);
        Assert.True(berlin.AllDay);
        Assert.Equal((Utc(2026, 3, 1, 23), Utc(2026, 3, 2, 23)), (berlin.StartUtc, berlin.EndUtc));
        Assert.Equal(-60, berlin.TimeZone?.BiasMinutes);

        // the day the clocks go forward has 23 hours, also without an end
        var shortDay = IcalMapper.ToAppointmentItem(Event("DTSTART;VALUE=DATE:20260329"), Berlin);
        Assert.Equal((Utc(2026, 3, 28, 23), Utc(2026, 3, 29, 22)), (shortDay.StartUtc, shortDay.EndUtc));
        var twoDays = IcalMapper.ToAppointmentItem(Event("DTSTART;VALUE=DATE:20260328\r\nDURATION:P2D"), Berlin);
        Assert.Equal(Utc(2026, 3, 29, 22), twoDays.EndUtc);

        // a date with a zone of its own is its midnight there
        var newYork = IcalMapper.ToAppointmentItem(Event("DTSTART;TZID=America/New_York;VALUE=DATE:20260302"), Berlin);
        Assert.Equal(Utc(2026, 3, 2, 5), newYork.StartUtc);
    }

    [Fact]
    public void A_time_without_a_zone_the_system_knows_is_in_the_zone_of_the_calendar_and_one_in_UTC_stays_there()
    {
        var floating = IcalMapper.ToAppointmentItem(Event("DTSTART:20260302T090000\r\nDTEND:20260302T100000"), Berlin);
        Assert.Equal((Utc(2026, 3, 2, 8), Utc(2026, 3, 2, 9)), (floating.StartUtc, floating.EndUtc));
        Assert.NotNull(floating.TimeZone);

        var unknown = IcalMapper.ToAppointmentItem(Event("DTSTART;TZID=\"Custom Zone 1\":20260302T090000"), Berlin);
        Assert.Equal(Utc(2026, 3, 2, 8), unknown.StartUtc);

        // a series in UTC does not move with summer time, so it gets no zone
        var utc = IcalMapper.ToAppointmentItem(Event("DTSTART:20260302T090000Z\r\nRRULE:FREQ=WEEKLY"), Berlin);
        Assert.Equal(Utc(2026, 3, 2, 9), utc.StartUtc);
        Assert.Null(utc.TimeZone);
        var named = IcalMapper.ToAppointmentItem(Event("DTSTART;TZID=UTC:20260302T090000"), Berlin);
        Assert.Equal(Utc(2026, 3, 2, 9), named.StartUtc);

        // the end of a series given as a date, and a due date, are days in the zone too
        var series = IcalMapper.ToAppointmentItem(Event("DTSTART;VALUE=DATE:20260302\r\nRRULE:FREQ=DAILY;UNTIL=20260310"), Berlin);
        Assert.Equal(Utc(2026, 3, 9, 23), series.Recurrence?.UntilUtc);
        var task = IcalMapper.ToTaskItem("BEGIN:VCALENDAR\r\nBEGIN:VTODO\r\nSUMMARY:t\r\nDUE;VALUE=DATE:20260305\r\nEND:VTODO\r\nEND:VCALENDAR\r\n", Berlin);
        Assert.Equal(Utc(2026, 3, 4, 23), task.DueUtc);

        // UTC given as the zone of the calendar is no zone
        Assert.Null(IcalMapper.ToAppointmentItem(Event("DTSTART:20260302T090000"), TimeZoneInfo.Utc).TimeZone);
    }

    private static int? ReminderOfEvent(params string[] alarms) =>
        IcalMapper.ToAppointmentItem(Event("DTSTART:20260302T100000Z\r\nDTEND:20260302T120000Z\r\n"
            + string.Concat(alarms.Select(alarm => $"BEGIN:VALARM\r\n{alarm}\r\nEND:VALARM\r\n")).TrimEnd())).ReminderMinutesBeforeStart;

    [Fact]
    public void An_event_is_reminded_by_the_first_alarm_that_fires_before_it_starts()
    {
        Assert.Equal(15, ReminderOfEvent("ACTION:DISPLAY\r\nTRIGGER:-PT15M"));
        // from the end: 150 minutes before the end of a two-hour event is 30 before its start
        Assert.Equal(30, ReminderOfEvent("ACTION:DISPLAY\r\nTRIGGER;RELATED=END:-PT150M"));
        // at a time
        Assert.Equal(30, ReminderOfEvent("ACTION:DISPLAY\r\nTRIGGER;VALUE=DATE-TIME:20260302T093000Z"));
        // 15 minutes before the end is after the start, which a reminder cannot be: the next alarm then
        Assert.Null(ReminderOfEvent("ACTION:DISPLAY\r\nTRIGGER;RELATED=END:-PT15M"));
        Assert.Equal(10, ReminderOfEvent("ACTION:DISPLAY\r\nTRIGGER;RELATED=END:-PT15M", "ACTION:DISPLAY\r\nTRIGGER:-PT10M"));
        // a message before a mail
        Assert.Equal(15, ReminderOfEvent("ACTION:EMAIL\r\nTRIGGER:-P1D", "ACTION:DISPLAY\r\nTRIGGER:-PT15M"));
        Assert.Equal(1440, ReminderOfEvent("ACTION:EMAIL\r\nTRIGGER:-P1D"));
    }

    private static DateTime? ReminderOfTask(string times, string trigger) =>
        IcalMapper.ToTaskItem($"BEGIN:VCALENDAR\r\nBEGIN:VTODO\r\nSUMMARY:t\r\n{times}\r\nBEGIN:VALARM\r\nACTION:DISPLAY\r\n{trigger}\r\nEND:VALARM\r\nEND:VTODO\r\nEND:VCALENDAR\r\n").ReminderUtc;

    [Fact]
    public void A_task_is_reminded_from_its_start_or_with_RELATED_END_from_its_due_date()
    {
        const string both = "DTSTART:20260302T100000Z\r\nDUE:20260305T100000Z";
        var beforeStart = new DateTime(2026, 3, 2, 9, 45, 0, DateTimeKind.Utc);
        var beforeDue = new DateTime(2026, 3, 5, 9, 45, 0, DateTimeKind.Utc);
        Assert.Equal(beforeStart, ReminderOfTask(both, "TRIGGER:-PT15M")); // RFC 5545: from the start unless said otherwise
        Assert.Equal(beforeStart, ReminderOfTask(both, "TRIGGER;RELATED=START:-PT15M"));
        Assert.Equal(beforeDue, ReminderOfTask(both, "TRIGGER;RELATED=END:-PT15M"));
        // a task with only a due date is reminded before that
        Assert.Equal(beforeDue, ReminderOfTask("DUE:20260305T100000Z", "TRIGGER:-PT15M"));
        Assert.Equal(new DateTime(2026, 3, 4, 8, 0, 0, DateTimeKind.Utc), ReminderOfTask(both, "TRIGGER;VALUE=DATE-TIME:20260304T080000Z"));
    }

    [Fact]
    public void The_numbers_of_a_rule_are_read_alike_in_every_culture()
    {
        var saved = System.Globalization.CultureInfo.CurrentCulture;
        try
        {
            // Hebrew writes a left-to-right mark before the minus sign, Arabic another mark, so "-1" is no
            // number there.
            var culture = (System.Globalization.CultureInfo)System.Globalization.CultureInfo.InvariantCulture.Clone();
            culture.NumberFormat.NegativeSign = "\u200E-";
            System.Globalization.CultureInfo.CurrentCulture = culture;
            Assert.False(int.TryParse("-1", out _));

            Assert.Equal(5, Rule("FREQ=MONTHLY;BYDAY=FR;BYSETPOS=-1")!.WeekOfMonth); // the last Friday
            Assert.Equal(5, Rule("FREQ=MONTHLY;BYDAY=-1FR")!.WeekOfMonth);
            Assert.Equal(PropertyTags.ImportanceHigh, IcalMapper.ToAppointmentItem(Event("DTSTART:20260302T100000Z\r\nPRIORITY:+1")).Importance);
        }
        finally { System.Globalization.CultureInfo.CurrentCulture = saved; }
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

    [Fact]
    public void Components_nested_too_deep_are_left_out_and_the_event_after_them_is_read()
    {
        // 100,000 components inside each other, closed again, then the event. Walking them by recursion would
        // overflow the stack, and a stack overflow ends the process.
        const int depth = 100_000;
        var ics = new StringBuilder("BEGIN:VCALENDAR\r\nVERSION:2.0\r\n");
        for (int i = 0; i < depth; i++) ics.Append("BEGIN:X-NESTED\r\nX-LEVEL:").Append(i).Append("\r\n");
        for (int i = 0; i < depth; i++) ics.Append("END:X-NESTED\r\n");
        ics.Append("BEGIN:VEVENT\r\nUID:x@example.com\r\nSUMMARY:After the nesting\r\nDTSTART:20260310T120000Z\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n");

        var content = SmallStack.Run(() => IcalMapper.Parse(ics.ToString()));

        Assert.Equal("After the nesting", content.Appointment?.Subject);
        Assert.Equal(new DateTime(2026, 3, 10, 12, 0, 0, DateTimeKind.Utc), content.Appointment?.StartUtc);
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

    [Fact]
    public void IsTask_rejects_null_with_the_documented_exception_not_a_null_reference()
    {
        // The contract is ArgumentNullException (documented on the method), not the NullReferenceException that a
        // bare ics.Contains(...) raised: a caller can catch what the API promises.
        Assert.Throws<ArgumentNullException>(() => IcalMapper.IsTask(null!));
    }
}

/// <summary>Tests of iCalendar files that measure the memory of the whole process.</summary>
[Collection(nameof(RunsAlone))]
public sealed class PimMemoryTests
{
    [Fact]
    public void Lines_of_a_calendar_that_are_not_read_are_not_kept_while_it_is_read()
    {
        // 4 million lines of a property nothing reads, in an event, and as many components nothing reads. Each line
        // was kept to the end with a dictionary of its own: 30 MB of text took 2 GB.
        var sb = new StringBuilder("BEGIN:VCALENDAR\r\nBEGIN:VEVENT\r\nDTSTART:20240101T100000Z\r\nSUMMARY:First\r\n");
        for (int i = 0; i < 2_000_000; i++) sb.Append("X:\r\n");
        for (int i = 0; i < 500_000; i++) sb.Append("BEGIN:X\r\nSUMMARY:Second\r\nEND:X\r\n");
        sb.Append("SUMMARY:Third\r\nATTENDEE;CN=Bob:mailto:bob@example.com\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n");
        string text = sb.ToString();

        // What is kept, taken with full collections while the calendar is read.
        GC.Collect();
        long baseline = GC.GetTotalMemory(true);
        long kept = 0;
        int samples = 0;
        bool done = false;
        var sampler = new Thread(() =>
        {
            while (!Volatile.Read(ref done))
            {
                kept = Math.Max(kept, GC.GetTotalMemory(true) - baseline);
                samples++;
                Thread.Sleep(20);
            }
        });
        sampler.Start();
        IcalContent content;
        try
        {
            content = IcalMapper.Parse(text);
        }
        finally
        {
            Volatile.Write(ref done, true);
            sampler.Join();
        }

        Assert.Equal("First", content.Appointment!.Subject);
        Assert.Equal("bob@example.com", Assert.Single(content.Appointment.Attendees).EmailAddress);
        Assert.True(kept < 64 << 20, $"Reading the calendar kept {kept} bytes more than its text ({samples} samples).");
    }
}

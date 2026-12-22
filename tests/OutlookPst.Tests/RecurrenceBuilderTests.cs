using System.Buffers.Binary;
using System.Text;
using OutlookPst.Messaging;

namespace OutlookPst.Tests;

/// <summary>The recurrence pattern of a series (PidLidAppointmentRecur), as the fields Outlook reads from it.</summary>
public sealed class RecurrenceBuilderTests
{
    private static readonly DateTime Epoch = new(1601, 1, 1);
    private static readonly DateTime Start = new(2015, 1, 1, 9, 0, 0, DateTimeKind.Utc);

    private const RecurrenceDays WorkingDays = RecurrenceDays.Monday | RecurrenceDays.Tuesday | RecurrenceDays.Wednesday
        | RecurrenceDays.Thursday | RecurrenceDays.Friday;

    // The end type, the number of occurrences and the first and last day, after the fields of the pattern type,
    // which a daily series has none of and a weekly one four bytes (MS-OXOCAL 2.2.1.44.1).
    private static (uint EndType, uint Count, DateTime First, DateTime Last) Fields(byte[] blob, int typeSpecific = 0) =>
        (BitConverter.ToUInt32(blob, 22 + typeSpecific), BitConverter.ToUInt32(blob, 26 + typeSpecific),
         Epoch.AddMinutes(BitConverter.ToUInt32(blob, 42 + typeSpecific)), Epoch.AddMinutes(BitConverter.ToUInt32(blob, 46 + typeSpecific)));

    [Fact]
    public void A_daily_series_by_date_ends_on_that_date_however_many_occurrences_it_has()
    {
        var r = new Recurrence { Frequency = RecurrenceFrequency.Daily, End = RecurrenceEnd.ByDate, UntilUtc = new DateTime(2035, 1, 1, 0, 0, 0, DateTimeKind.Utc) };
        int days = (int)(new DateTime(2035, 1, 1) - Start.Date).TotalDays + 1;

        var f = Fields(RecurrenceBuilder.Build(r, Start, Start.AddHours(1)));

        // Before, the series stopped after 5000 occurrences, on 2028-09-08.
        Assert.Equal((0x2021u, (uint)days, Start.Date, new DateTime(2035, 1, 1)), f);
        Assert.Equal(days, RecurrenceBuilder.GetOccurrenceStartsUtc(r, Start, PstTimeZone.Utc, 100_000).Count);
    }

    [Fact]
    public void A_daily_series_of_8000_occurrences_ends_after_the_8000th()
    {
        var r = new Recurrence { Frequency = RecurrenceFrequency.Daily, End = RecurrenceEnd.AfterCount, Count = 8000 };

        var f = Fields(RecurrenceBuilder.Build(r, Start, Start.AddHours(1)));

        Assert.Equal((0x2022u, 8000u, Start.Date, Start.Date.AddDays(7999)), f);
        var starts = RecurrenceBuilder.GetOccurrenceStartsUtc(r, Start, PstTimeZone.Utc, int.MaxValue);
        Assert.Equal(8000, starts.Count);
        Assert.Equal(Start.AddDays(7999), starts[^1]);
    }

    [Fact]
    public void A_series_on_working_days_for_25_years_ends_on_its_last_working_day()
    {
        var r = new Recurrence { Frequency = RecurrenceFrequency.Weekly, Days = WorkingDays, End = RecurrenceEnd.ByDate, UntilUtc = new DateTime(2040, 1, 1, 0, 0, 0, DateTimeKind.Utc) };
        var workingDays = Enumerable.Range(0, (int)(new DateTime(2040, 1, 1) - Start.Date).TotalDays + 1)
            .Select(d => Start.Date.AddDays(d))
            .Where(d => d.DayOfWeek is not (DayOfWeek.Saturday or DayOfWeek.Sunday))
            .ToList();

        var f = Fields(RecurrenceBuilder.Build(r, Start, Start.AddHours(1)), typeSpecific: 4);

        Assert.True(workingDays.Count > 5000);
        Assert.Equal((0x2021u, (uint)workingDays.Count, Start.Date, workingDays[^1]), f);
        Assert.Equal(new DateTime(2039, 12, 30), workingDays[^1]);
    }

    [Fact]
    public void The_occurrences_asked_for_are_given_up_to_the_number_asked_for()
    {
        var never = new Recurrence { Frequency = RecurrenceFrequency.Daily };
        Assert.Equal(20_000, RecurrenceBuilder.GetOccurrenceStartsUtc(never, Start, PstTimeZone.Utc, 20_000).Count);
        Assert.Equal(10, RecurrenceBuilder.GetOccurrenceStartsUtc(never, Start, PstTimeZone.Utc, 10).Count);
        Assert.Empty(RecurrenceBuilder.GetOccurrenceStartsUtc(never, Start, PstTimeZone.Utc, 0));
    }

    [Fact]
    public void A_series_until_the_end_of_time_ends_on_the_last_day_a_series_can_name()
    {
        var r = new Recurrence { Frequency = RecurrenceFrequency.Daily, End = RecurrenceEnd.ByDate, UntilUtc = DateTime.MaxValue };

        var f = Fields(RecurrenceBuilder.Build(r, Start, Start.AddHours(1)));

        Assert.Equal(new DateTime(4500, 12, 31), f.Last);
        Assert.Equal((uint)((new DateTime(4500, 12, 31) - Start.Date).TotalDays + 1), f.Count);
        var starts = RecurrenceBuilder.GetOccurrenceStartsUtc(r, Start, PstTimeZone.Utc, int.MaxValue);
        Assert.Equal(new DateTime(4500, 12, 31, 9, 0, 0), starts[^1]);
    }

    [Fact]
    public void A_count_past_the_last_day_a_series_can_name_is_cut_there()
    {
        var r = new Recurrence { Frequency = RecurrenceFrequency.Yearly, End = RecurrenceEnd.AfterCount, Count = 5000 };

        var f = Fields(RecurrenceBuilder.Build(r, Start, Start.AddHours(1)), typeSpecific: 4);

        // 2015 to 4500 has 2486 first days of January.
        Assert.Equal((0x2022u, 2486u, Start.Date, new DateTime(4500, 1, 1)), f);
    }

    [Fact]
    public void An_exception_subject_longer_than_a_16_bit_length_is_capped_in_the_blob()
    {
        // The subject of a changed occurrence is written twice, each time behind a 16-bit length. A subject past
        // 65,535 characters made the length wrap, so a reader took the rest of the subject as the structure that
        // follows it — another, forged exception. The subject must be kept short enough that the length cannot wrap.
        var subject = new string('A', 65536 + 9);
        var r = new Recurrence { Frequency = RecurrenceFrequency.Daily, End = RecurrenceEnd.AfterCount, Count = 10 };
        r.Exceptions.Add(new RecurrenceException
        {
            OriginalStartUtc = Start.AddDays(1),
            StartUtc = Start.AddDays(1).AddHours(2),
            EndUtc = Start.AddDays(1).AddHours(3),
            Subject = subject,
        });

        var blob = RecurrenceBuilder.Build(r, Start, Start.AddHours(1));
        var x = ParseExceptions(blob);

        Assert.Equal(1, x.Count);                                 // one exception, not one plus a forged one
        Assert.Equal(65534, x.NarrowSubjectLength);               // the narrow subject is capped, its length cannot wrap
        Assert.Equal(new string('A', 65534), x.FirstWideSubject); // the wide subject is the same capped string
        Assert.Equal(0u, x.ReservedBlock2);                       // the structure is read to its end, nothing is left over
        Assert.Equal(0, x.TrailingBytes);
    }

    [Fact]
    public void More_exceptions_than_a_16_bit_count_can_name_are_capped_to_what_is_written()
    {
        // The number of exceptions is a 16-bit field, but one block per exception is written after it. With 65,536
        // exceptions the count wrapped to 0 while 65,536 blocks followed, so a reader saw none and read the blocks as
        // something else. The count and the blocks written must agree: at most 65,535.
        var r = new Recurrence { Frequency = RecurrenceFrequency.Daily };
        var day = Start.AddDays(1);
        for (int i = 0; i < 65536; i++, day = day.AddDays(1))
            r.Exceptions.Add(new RecurrenceException { OriginalStartUtc = day, StartUtc = day.AddHours(1), EndUtc = day.AddHours(2) });

        var x = ParseExceptions(RecurrenceBuilder.Build(r, Start, Start.AddHours(1)));

        Assert.Equal(65535, x.Count);                 // not 0, and not a count that disagrees with the blocks written
        Assert.Equal(65535u, x.ModifiedInstanceCount);
        Assert.Equal(0, x.TrailingBytes);             // every block the count names is there and nothing beyond it
    }

    [Fact]
    public void Of_several_exceptions_for_one_day_the_last_is_written()
    {
        // There may be no more modified than deleted occurrences, and a day is deleted once.
        var r = new Recurrence { Frequency = RecurrenceFrequency.Daily };
        var day = Start.AddDays(1);
        foreach (string subject in new[] { "First", "Last" })
            r.Exceptions.Add(new RecurrenceException { OriginalStartUtc = day, StartUtc = day.AddHours(1), EndUtc = day.AddHours(2), Subject = subject });

        var x = ParseExceptions(RecurrenceBuilder.Build(r, Start, Start.AddHours(1)));

        Assert.Equal((1, 1u, "Last", 0), (x.Count, x.ModifiedInstanceCount, x.FirstWideSubject, x.TrailingBytes));
    }

    // Reads the AppointmentRecurrencePattern (MS-OXOCAL 2.2.1.44) far enough to count the exceptions, read the first
    // one's subject and confirm the structure ends where it says it does.
    private static (int Count, uint ModifiedInstanceCount, int NarrowSubjectLength, string FirstWideSubject, uint ReservedBlock2, int TrailingBytes) ParseExceptions(byte[] blob)
    {
        int pos = 0;
        ushort U16() { var v = BinaryPrimitives.ReadUInt16LittleEndian(blob.AsSpan(pos)); pos += 2; return v; }
        uint U32() { var v = BinaryPrimitives.ReadUInt32LittleEndian(blob.AsSpan(pos)); pos += 4; return v; }
        void Skip(int n) => pos += n;       // read a length into a local first, then Skip: pos += (int)U32() would lose U32's own advance

        U16(); U16(); U16(); ushort patternType = U16(); U16(); U32(); U32(); U32();
        Skip(patternType switch { 0 => 0, 1 => 4, 2 => 4, _ => 8 });
        U32(); U32(); U32();
        Skip((int)U32() * 4);               // DeletedInstanceCount and its dates
        uint modified = U32(); Skip((int)modified * 4);
        U32(); U32();                       // StartDate, EndDate
        U32(); U32(); U32(); U32();         // ReaderVersion2, WriterVersion2, StartTimeOffset, EndTimeOffset
        int count = U16();

        int narrowSubjectLength = -1;
        var flags = new ushort[count];
        for (int i = 0; i < count; i++)
        {
            U32(); U32(); U32();            // StartDateTime, EndDateTime, OriginalStartDate
            ushort f = U16();
            flags[i] = f;
            if ((f & 0x0001) != 0) { U16(); int len2 = U16(); if (i == 0) narrowSubjectLength = len2; Skip(len2); }
            if ((f & 0x0010) != 0) { U16(); int len2 = U16(); Skip(len2); }
        }
        Skip((int)U32());                   // ReservedBlock1Size and its block

        string firstWide = "";
        for (int i = 0; i < count; i++)
        {
            Skip((int)U32());               // ReservedBlockEE1Size and its block
            if ((flags[i] & 0x0011) == 0) continue;
            U32(); U32(); U32();            // StartDateTime, EndDateTime, OriginalStartDate
            if ((flags[i] & 0x0001) != 0) { int len = U16(); string s = Encoding.Unicode.GetString(blob, pos, len * 2); Skip(len * 2); if (i == 0) firstWide = s; }
            if ((flags[i] & 0x0010) != 0) { int len = U16(); Skip(len * 2); }
            Skip((int)U32());               // ReservedBlockEE2Size and its block
        }
        uint reserved2 = U32();             // ReservedBlock2Size
        return (count, modified, narrowSubjectLength, firstWide, reserved2, blob.Length - pos);
    }
}

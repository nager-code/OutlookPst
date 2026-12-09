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
}

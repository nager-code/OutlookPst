using System;

namespace PstBuilder.Messaging
{
    /// <summary>Recurrence frequency.</summary>
    public enum RecurrenceFrequency
    {
        /// <summary>Every N days.</summary>
        Daily,
        /// <summary>Every N weeks on the given day(s).</summary>
        Weekly,
        /// <summary>Every N months on the start day-of-month.</summary>
        Monthly,
        /// <summary>Every N years on the start month/day.</summary>
        Yearly,
    }

    /// <summary>How a recurrence ends.</summary>
    public enum RecurrenceEnd
    {
        /// <summary>No end date.</summary>
        Never,
        /// <summary>Ends after a fixed number of occurrences.</summary>
        AfterCount,
        /// <summary>Ends on/after a date.</summary>
        ByDate,
    }

    /// <summary>Days of the week (bit flags; values match the MS-OXOCAL weekly bitmask).</summary>
    [Flags]
    public enum RecurrenceDays
    {
        /// <summary>None.</summary>
        None = 0,
        /// <summary>Sunday.</summary>
        Sunday = 0x01,
        /// <summary>Monday.</summary>
        Monday = 0x02,
        /// <summary>Tuesday.</summary>
        Tuesday = 0x04,
        /// <summary>Wednesday.</summary>
        Wednesday = 0x08,
        /// <summary>Thursday.</summary>
        Thursday = 0x10,
        /// <summary>Friday.</summary>
        Friday = 0x20,
        /// <summary>Saturday.</summary>
        Saturday = 0x40,
    }

    /// <summary>
    /// One occurrence of a repeating appointment that was moved or renamed.
    /// The changes Outlook reads from the series itself are the times, the subject and the location;
    /// anything else that differs in the occurrence (its body, its attendees) is not carried over.
    /// </summary>
    public sealed class RecurrenceException
    {
        /// <summary>When the occurrence would have started according to the pattern (UTC).</summary>
        public DateTime OriginalStartUtc { get; set; }
        /// <summary>When it starts instead (UTC).</summary>
        public DateTime StartUtc { get; set; }
        /// <summary>When it ends instead (UTC).</summary>
        public DateTime EndUtc { get; set; }
        /// <summary>The subject of this occurrence; null when it is that of the series.</summary>
        public string? Subject { get; set; }
        /// <summary>The location of this occurrence; null when it is that of the series.</summary>
        public string? Location { get; set; }
    }

    /// <summary>A recurrence rule attached to an appointment.
    /// In plain words: the "repeat every…" setting for a calendar event.</summary>
    public sealed class Recurrence
    {
        /// <summary>
        /// For a monthly or yearly rule: 0 repeats on the day of the month the appointment starts on;
        /// 1 to 4 repeats on the first to fourth of the weekdays in <see cref="Days"/> ("the second
        /// Tuesday"), and 5 on the last one.
        /// </summary>
        public int WeekOfMonth { get; set; }
        /// <summary>The first day of the week, which decides what "every second week" means. Default Sunday.</summary>
        public DayOfWeek FirstDayOfWeek { get; set; } = DayOfWeek.Sunday;
        /// <summary>The starts (UTC), according to the pattern, of the occurrences that were deleted.</summary>
        public System.Collections.Generic.List<DateTime> DeletedOccurrencesUtc { get; } = new System.Collections.Generic.List<DateTime>();
        /// <summary>The occurrences that were moved or renamed.</summary>
        public System.Collections.Generic.List<RecurrenceException> Exceptions { get; } = new System.Collections.Generic.List<RecurrenceException>();

        /// <summary>Frequency.</summary>
        public RecurrenceFrequency Frequency { get; set; } = RecurrenceFrequency.Weekly;
        /// <summary>Interval (every N days/weeks/months/years). Default 1.</summary>
        public int Interval { get; set; } = 1;
        /// <summary>How the series ends.</summary>
        public RecurrenceEnd End { get; set; } = RecurrenceEnd.Never;
        /// <summary>Occurrence count when <see cref="End"/> is <see cref="RecurrenceEnd.AfterCount"/>.</summary>
        public int Count { get; set; }
        /// <summary>End date (UTC) when <see cref="End"/> is <see cref="RecurrenceEnd.ByDate"/>.</summary>
        public DateTime UntilUtc { get; set; }
        /// <summary>
        /// The weekdays of a weekly rule, or of a monthly or yearly rule with <see cref="WeekOfMonth"/>
        /// set; when None, the appointment's start weekday is used.
        /// </summary>
        public RecurrenceDays Days { get; set; } = RecurrenceDays.None;
    }
}

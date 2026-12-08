using System;
using System.IO;
using System.Text;

namespace PstBuilder.Messaging
{
    /// <summary>
    /// The moment a time zone switches between standard and daylight time, the way Windows states it:
    /// "the last Sunday of March at 02:00".
    /// </summary>
    public readonly struct PstTimeZoneTransition
    {
        /// <summary>Month (1-12); 0 means the zone has no daylight time.</summary>
        public int Month { get; }
        /// <summary>The weekday the switch happens on.</summary>
        public DayOfWeek DayOfWeek { get; }
        /// <summary>Which of that weekday in the month: 1 to 4, or 5 for the last one.</summary>
        public int Week { get; }
        /// <summary>Local hour of the switch.</summary>
        public int Hour { get; }
        /// <summary>Local minute of the switch.</summary>
        public int Minute { get; }

        /// <summary>Creates a transition.</summary>
        public PstTimeZoneTransition(int month, DayOfWeek dayOfWeek, int week, int hour, int minute)
        {
            Month = month;
            DayOfWeek = dayOfWeek;
            Week = week;
            Hour = hour;
            Minute = minute;
        }

        // The local time of the switch in the given year.
        internal DateTime InYear(int year)
        {
            var first = new DateTime(year, Month, 1, Hour, Minute, 0, DateTimeKind.Unspecified);
            int offset = ((int)DayOfWeek - (int)first.DayOfWeek + 7) % 7;
            var date = first.AddDays(offset + 7 * (Math.Min(Week, 5) - 1));
            while (date.Month != Month) date = date.AddDays(-7); // "the fifth" means the last
            return date;
        }

        // A SYSTEMTIME holding a yearly rule: no year, the weekday, and the week in the day field.
        internal void Write(BinaryWriter w)
        {
            w.Write((ushort)0);
            w.Write((ushort)Month);
            w.Write((ushort)(Month == 0 ? 0 : (int)DayOfWeek));
            w.Write((ushort)(Month == 0 ? 0 : Week));
            w.Write((ushort)Hour);
            w.Write((ushort)Minute);
            w.Write((ushort)0);
            w.Write((ushort)0);
        }
    }

    /// <summary>
    /// In plain words: "this meeting is at nine o'clock Copenhagen time", so it stays at nine when the
    /// clocks change.
    /// A time zone as Outlook stores it with an appointment (MS-OXOCAL 2.2.1.39 and 2.2.1.41): an
    /// offset from UTC and, if the zone has daylight time, the two yearly switches. A repeating
    /// appointment is laid out in the local time of its zone, so without one Outlook can only guess.
    /// </summary>
    public sealed class PstTimeZone
    {
        /// <summary>UTC: no offset and no daylight time.</summary>
        public static readonly PstTimeZone Utc = new PstTimeZone("UTC", 0, 0, default, default);

        /// <summary>
        /// The name of the zone. Outlook recognises the Windows names, such as "Romance Standard Time";
        /// with any other name it still applies the rules but shows the name as it is.
        /// </summary>
        public string Name { get; }
        /// <summary>Minutes to add to local standard time to get UTC (-60 for UTC+1).</summary>
        public int BiasMinutes { get; }
        /// <summary>Minutes to add on top of the bias during daylight time (usually -60); 0 without daylight time.</summary>
        public int DaylightBiasMinutes { get; }
        /// <summary>The switch to daylight time.</summary>
        public PstTimeZoneTransition DaylightStart { get; }
        /// <summary>The switch back to standard time.</summary>
        public PstTimeZoneTransition StandardStart { get; }

        /// <summary>True when the zone has daylight time.</summary>
        public bool HasDaylightTime => DaylightStart.Month != 0 && StandardStart.Month != 0 && DaylightBiasMinutes != 0;

        /// <summary>Creates a time zone.</summary>
        public PstTimeZone(string name, int biasMinutes, int daylightBiasMinutes, PstTimeZoneTransition daylightStart, PstTimeZoneTransition standardStart)
        {
            Name = name ?? string.Empty;
            BiasMinutes = biasMinutes;
            DaylightBiasMinutes = daylightBiasMinutes;
            DaylightStart = daylightStart;
            StandardStart = standardStart;
        }

        /// <summary>
        /// Describes a system time zone by the rules it follows in <paramref name="year"/>. The rules are
        /// found by looking for the moments the zone's offset changes during that year, which works the
        /// same on every platform.
        /// </summary>
        /// <param name="zone">The time zone.</param>
        /// <param name="year">The year whose rules to use, normally the year of the appointment.</param>
        /// <param name="name">The name to store; pass the Windows name of the zone where it is known.</param>
        public static PstTimeZone FromTimeZoneInfo(TimeZoneInfo zone, int year, string name)
        {
            if (zone == null) throw new ArgumentNullException(nameof(zone));

            int bias = -(int)zone.BaseUtcOffset.TotalMinutes;
            DateTime? toDaylight = null, toStandard = null;
            TimeSpan daylightOffset = zone.BaseUtcOffset;

            var cursor = new DateTime(year, 1, 1, 0, 0, 0, DateTimeKind.Utc);
            var end = new DateTime(year + 1, 1, 1, 0, 0, 0, DateTimeKind.Utc);
            TimeSpan offset = zone.GetUtcOffset(cursor);
            while (cursor < end)
            {
                var next = cursor.AddDays(1);
                TimeSpan nextOffset = zone.GetUtcOffset(next);
                if (nextOffset != offset)
                {
                    // Narrow the change down to the minute.
                    DateTime low = cursor, high = next;
                    while ((high - low).TotalMinutes > 1)
                    {
                        var mid = low.AddMinutes(Math.Floor((high - low).TotalMinutes / 2));
                        if (zone.GetUtcOffset(mid) == offset) low = mid; else high = mid;
                    }

                    // The switch is stated in the local time that was in force until it happened.
                    DateTime local = high + offset;
                    if (nextOffset > offset) { toDaylight = local; daylightOffset = nextOffset; }
                    else { toStandard = local; daylightOffset = offset; }
                    offset = nextOffset;
                }
                cursor = next;
            }

            if (toDaylight == null || toStandard == null)
                return new PstTimeZone(name, -(int)offset.TotalMinutes, 0, default, default);

            int daylightBias = -(int)(daylightOffset - zone.BaseUtcOffset).TotalMinutes;
            return new PstTimeZone(name, bias, daylightBias, ToTransition(toDaylight.Value), ToTransition(toStandard.Value));
        }

        private static PstTimeZoneTransition ToTransition(DateTime local)
        {
            bool last = local.Day + 7 > DateTime.DaysInMonth(local.Year, local.Month);
            return new PstTimeZoneTransition(local.Month, local.DayOfWeek, last ? 5 : (local.Day - 1) / 7 + 1, local.Hour, local.Minute);
        }

        /// <summary>Converts a UTC time to the local time of the zone.</summary>
        public DateTime ToLocal(DateTime utc)
        {
            return DateTime.SpecifyKind(utc.AddMinutes(-(BiasMinutes + (IsDaylight(utc) ? DaylightBiasMinutes : 0))), DateTimeKind.Unspecified);
        }

        /// <summary>Converts a local time of the zone to UTC.</summary>
        public DateTime ToUtc(DateTime local)
        {
            // Decide on daylight time with the standard-time reading first, and check it holds.
            var asStandard = DateTime.SpecifyKind(local.AddMinutes(BiasMinutes), DateTimeKind.Utc);
            if (!HasDaylightTime) return asStandard;
            var asDaylight = asStandard.AddMinutes(DaylightBiasMinutes);
            return IsDaylight(asDaylight) ? asDaylight : asStandard;
        }

        private bool IsDaylight(DateTime utc)
        {
            if (!HasDaylightTime) return false;

            // The switch to daylight time is stated in standard time and the switch back in daylight time.
            DateTime start = DaylightStart.InYear(utc.Year).AddMinutes(BiasMinutes);
            DateTime end = StandardStart.InYear(utc.Year).AddMinutes(BiasMinutes + DaylightBiasMinutes);
            return start < end
                ? utc >= start && utc < end   // northern hemisphere: daylight time in the middle of the year
                : utc >= start || utc < end;  // southern hemisphere: daylight time across the new year
        }

        /// <summary>The value of PidLidTimeZoneStruct: the rules a repeating appointment follows.</summary>
        public byte[] ToTimeZoneStruct()
        {
            using var ms = new MemoryStream();
            using var w = new BinaryWriter(ms);
            WriteRule(w);
            w.Flush();
            return ms.ToArray();
        }

        // lBias, lStandardBias, lDaylightBias, wStandardYear, stStandardDate, wDaylightYear, stDaylightDate
        private void WriteRule(BinaryWriter w)
        {
            w.Write(BiasMinutes);
            w.Write(0);
            w.Write(HasDaylightTime ? DaylightBiasMinutes : 0);
            w.Write((ushort)0);
            (HasDaylightTime ? StandardStart : default).Write(w);
            w.Write((ushort)0);
            (HasDaylightTime ? DaylightStart : default).Write(w);
        }

        /// <summary>
        /// The value of the time zone definition properties (PidLidAppointmentTimeZoneDefinitionStartDisplay
        /// and its siblings): the name of the zone and one rule that is in force for all years.
        /// </summary>
        public byte[] ToTimeZoneDefinition()
        {
            byte[] name = Encoding.Unicode.GetBytes(Name);
            using var ms = new MemoryStream();
            using var w = new BinaryWriter(ms);
            w.Write((byte)0x02);                      // bMajorVersion
            w.Write((byte)0x01);                      // bMinorVersion
            w.Write((ushort)(2 + 2 + name.Length + 2)); // cbHeader: what follows, up to the rules
            w.Write((ushort)0x0002);                  // wReserved
            w.Write((ushort)(name.Length / 2));       // cchKeyName
            w.Write(name);
            w.Write((ushort)1);                       // cRules

            w.Write((byte)0x02);                      // TZRULE bMajorVersion
            w.Write((byte)0x01);                      // bMinorVersion
            w.Write((ushort)0x003E);                  // wReserved
            w.Write((ushort)0x0002);                  // wTZRuleFlags: the rule in force
            w.Write((ushort)1601);                    // wYear: from the beginning of time
            w.Write(new byte[14]);                    // X
            w.Write(BiasMinutes);
            w.Write(0);
            w.Write(HasDaylightTime ? DaylightBiasMinutes : 0);
            (HasDaylightTime ? StandardStart : default).Write(w);
            (HasDaylightTime ? DaylightStart : default).Write(w);
            w.Flush();
            return ms.ToArray();
        }
    }
}

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using PstBuilder.Messaging;

namespace PstBuilder.Pim
{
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
        /// <summary>The event, with its changed occurrences recorded on its recurrence; null if there is none.</summary>
        public AppointmentItem? Appointment { get; internal set; }
        /// <summary>The task; null if there is none.</summary>
        public TaskItem? Task { get; internal set; }
        /// <summary>For a REPLY: the answer of the attendee who sent it.</summary>
        public MeetingResponse ReplyResponse { get; internal set; }
    }

    /// <summary>
    /// In plain words: reads a calendar file (.ics) and fills in an appointment or a task.
    /// Maps iCalendar (RFC 5545) events and to-dos to <see cref="AppointmentItem"/> / <see cref="TaskItem"/>:
    /// times with their time zone, all-day events, the recurrence rule with its excluded dates and changed
    /// occurrences, organizer and attendees with their answers, the reminder, and the status, class,
    /// priority and categories.
    /// </summary>
    /// <remarks>
    /// A time zone is taken from its TZID, which has to be a name the system knows (an IANA name such as
    /// Europe/Copenhagen or a Windows name such as Romance Standard Time). The VTIMEZONE definition in the
    /// file is not read; a time in a zone that is not known is taken as UTC.
    /// </remarks>
    public static class IcalMapper
    {
        // A component of the file: its properties and the components inside it.
        private sealed class Component
        {
            public string Name = string.Empty;
            public readonly List<ContentLine> Lines = new List<ContentLine>();
            public readonly List<Component> Children = new List<Component>();

            public ContentLine? First(string name) => Lines.FirstOrDefault(l => l.Name == name);
            public string? Value(string name) => First(name)?.Value;
        }

        /// <summary>Parses the first VEVENT in an .ics byte buffer.</summary>
        public static AppointmentItem ToAppointmentItem(byte[] ics) => ToAppointmentItem(Decode(ics));

        /// <summary>Parses the first VEVENT in .ics text.</summary>
        public static AppointmentItem ToAppointmentItem(string ics) => Parse(ics).Appointment ?? new AppointmentItem();

        /// <summary>Parses the first VTODO in an .ics byte buffer.</summary>
        public static TaskItem ToTaskItem(byte[] ics) => ToTaskItem(Decode(ics));

        /// <summary>Parses the first VTODO in .ics text.</summary>
        public static TaskItem ToTaskItem(string ics) => Parse(ics).Task ?? new TaskItem();

        /// <summary>True if the stream contains a VTODO (vs a VEVENT).</summary>
        public static bool IsTask(string ics) => ics.IndexOf("BEGIN:VTODO", StringComparison.OrdinalIgnoreCase) >= 0;

        /// <summary>Parses an .ics byte buffer.</summary>
        public static IcalContent Parse(byte[] ics) => Parse(Decode(ics));

        /// <summary>
        /// Parses .ics text: its method, its first event (with the changed occurrences that follow it in
        /// the file recorded on its recurrence) and its first task.
        /// </summary>
        public static IcalContent Parse(string ics)
        {
            var root = ReadComponents(ics);
            var calendar = root.Children.FirstOrDefault(c => c.Name == "VCALENDAR") ?? root;
            var content = new IcalContent { Method = calendar.Value("METHOD")?.Trim().ToUpperInvariant() };

            // The event itself has no RECURRENCE-ID; its changed occurrences share its UID and have one.
            var events = calendar.Children.Where(c => c.Name == "VEVENT").ToList();
            var main = events.FirstOrDefault(e => e.First("RECURRENCE-ID") == null) ?? events.FirstOrDefault();
            if (main != null)
            {
                content.Uid = main.Value("UID");
                content.Appointment = ToAppointment(main);
                if (content.Appointment.Recurrence != null)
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

        private static Component ReadComponents(string ics)
        {
            var root = new Component();
            var stack = new Stack<Component>();
            stack.Push(root);
            foreach (var line in ContentLine.Parse(ics))
            {
                if (line.Name == "BEGIN")
                {
                    var child = new Component { Name = line.Value.Trim().ToUpperInvariant() };
                    stack.Peek().Children.Add(child);
                    stack.Push(child);
                }
                else if (line.Name == "END")
                {
                    if (stack.Count > 1) stack.Pop();
                }
                else
                {
                    stack.Peek().Lines.Add(line);
                }
            }
            return root;
        }

        private static AppointmentItem ToAppointment(Component e)
        {
            var a = new AppointmentItem { Subject = e.Value("SUMMARY") ?? string.Empty, Location = e.Value("LOCATION"), Body = e.Value("DESCRIPTION") };

            var start = e.First("DTSTART");
            TimeZoneInfo? zone = start != null ? FindZone(start.Param("TZID")) : null;
            bool allDay = false;
            if (start != null) a.StartUtc = ParseTime(start, out allDay);
            a.AllDay = allDay;
            if (zone != null) a.TimeZone = PstTimeZone.FromTimeZoneInfo(zone, a.StartUtc.Year, ZoneName(zone, start!.Param("TZID")!));

            var end = e.First("DTEND");
            var duration = ParseDuration(e.Value("DURATION"));
            a.EndUtc = end != null ? ParseTime(end, out _)
                : duration.HasValue ? a.StartUtc + duration.Value
                : allDay ? a.StartUtc.AddDays(1) : a.StartUtc;

            var html = e.Lines.FirstOrDefault(l => l.Name == "X-ALT-DESC" && (l.Param("FMTTYPE") ?? string.Empty).Equals("text/html", StringComparison.OrdinalIgnoreCase));
            if (html != null) a.BodyHtml = html.Value;

            var rule = e.Value("RRULE");
            if (rule != null)
            {
                a.Recurrence = ParseRRule(rule);
                foreach (var excluded in e.Lines.Where(l => l.Name == "EXDATE"))
                    foreach (var value in excluded.ListValues(','))
                        if (value.Length > 0) a.Recurrence.DeletedOccurrencesUtc.Add(ParseTime(value, excluded.Param("TZID"), out _));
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

            var trigger = e.Children.FirstOrDefault(c => c.Name == "VALARM")?.First("TRIGGER");
            var before = trigger != null ? ParseDuration(trigger.Value) : null;
            if (before.HasValue && before.Value <= TimeSpan.Zero) a.ReminderMinutesBeforeStart = (int)(-before.Value).TotalMinutes;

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
            var id = changed.First("RECURRENCE-ID")!;
            var item = ToAppointment(changed);
            series.Recurrence!.Exceptions.Add(new RecurrenceException
            {
                OriginalStartUtc = ParseTime(id, out _),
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
            if (due != null) t.DueUtc = ParseTime(due, out _);
            if (start != null) t.StartUtc = ParseTime(start, out _);
            if (completed != null) t.CompletedUtc = ParseTime(completed, out _);
            if (int.TryParse(e.Value("PERCENT-COMPLETE"), out int pct)) t.PercentComplete = pct / 100.0;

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
            if (rule != null) t.Recurrence = ParseRRule(rule);

            // A reminder is a point in time, or a time before the due date (or the start, when there is no due date).
            var trigger = e.Children.FirstOrDefault(c => c.Name == "VALARM")?.First("TRIGGER");
            if (trigger != null)
            {
                var offset = ParseDuration(trigger.Value);
                DateTime? anchor = t.DueUtc ?? t.StartUtc;
                if (offset.HasValue) { if (anchor.HasValue) t.ReminderUtc = anchor.Value + offset.Value; }
                else t.ReminderUtc = ParseTime(trigger, out _);
            }
            return t;
        }

        private static Recurrence ParseRRule(string value)
        {
            var r = new Recurrence();
            int position = 0;
            foreach (var part in value.Split(';'))
            {
                int eq = part.IndexOf('=');
                if (eq <= 0) continue;
                string key = part.Substring(0, eq).Trim().ToUpperInvariant();
                string val = part.Substring(eq + 1).Trim();
                switch (key)
                {
                    case "FREQ":
                        r.Frequency = val.ToUpperInvariant() switch
                        {
                            "DAILY" => RecurrenceFrequency.Daily,
                            "WEEKLY" => RecurrenceFrequency.Weekly,
                            "MONTHLY" => RecurrenceFrequency.Monthly,
                            "YEARLY" => RecurrenceFrequency.Yearly,
                            _ => r.Frequency,
                        };
                        break;
                    case "INTERVAL":
                        if (int.TryParse(val, out int interval) && interval > 0) r.Interval = interval;
                        break;
                    case "COUNT":
                        if (int.TryParse(val, out int count)) { r.End = RecurrenceEnd.AfterCount; r.Count = count; }
                        break;
                    case "UNTIL":
                        r.End = RecurrenceEnd.ByDate;
                        r.UntilUtc = ParseTime(val, null, out _);
                        break;
                    case "BYDAY":
                        r.Days = ParseByDay(val, ref position);
                        break;
                    case "BYSETPOS":
                        int.TryParse(val, out position);
                        break;
                    case "WKST":
                        r.FirstDayOfWeek = ParseDay(val) ?? r.FirstDayOfWeek;
                        break;
                }
            }

            // "The second Tuesday" is written as BYDAY=2TU, or as BYDAY=TU with BYSETPOS=2; -1 is the last.
            if (position != 0 && (r.Frequency == RecurrenceFrequency.Monthly || r.Frequency == RecurrenceFrequency.Yearly))
                r.WeekOfMonth = position < 0 || position > 4 ? 5 : position;
            return r;
        }

        private static RecurrenceDays ParseByDay(string value, ref int position)
        {
            RecurrenceDays days = RecurrenceDays.None;
            foreach (var token in value.Split(','))
            {
                string t = token.Trim().ToUpperInvariant();
                if (t.Length < 2) continue;
                var day = ParseDay(t.Substring(t.Length - 2));
                if (day == null) continue;
                days |= (RecurrenceDays)(1 << (int)day.Value);
                if (t.Length > 2 && int.TryParse(t.Substring(0, t.Length - 2), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out int n)) position = n;
            }
            return days;
        }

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

        private static DateTime ParseTime(ContentLine line, out bool dateOnly) => ParseTime(line.Value, line.Param("TZID"), out dateOnly);

        // A time ends in Z when it is UTC; otherwise it is local to the zone named in TZID, or to no zone
        // at all ("floating"), which is read as UTC. A value of eight digits is a date.
        private static DateTime ParseTime(string value, string? zoneId, out bool dateOnly)
        {
            string v = value.Trim();
            dateOnly = v.Length == 8 && v.IndexOf('T') < 0;

            if (v.EndsWith("Z", StringComparison.OrdinalIgnoreCase) || dateOnly)
            {
                return DateTime.TryParseExact(v, new[] { "yyyyMMdd'T'HHmmss'Z'", "yyyyMMdd" }, CultureInfo.InvariantCulture,
                    DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal, out var utc)
                    ? DateTime.SpecifyKind(utc, DateTimeKind.Utc)
                    : DateTime.UtcNow;
            }

            if (!DateTime.TryParseExact(v, "yyyyMMdd'T'HHmmss", CultureInfo.InvariantCulture, DateTimeStyles.None, out var local))
                return DateTime.UtcNow;

            var zone = FindZone(zoneId);
            if (zone == null) return DateTime.SpecifyKind(local, DateTimeKind.Utc);
            if (zone.IsInvalidTime(local)) local = local.AddHours(1); // an hour the clocks skip over
            return TimeZoneInfo.ConvertTimeToUtc(local, zone);
        }

        private static TimeZoneInfo? FindZone(string? id)
        {
            if (string.IsNullOrWhiteSpace(id)) return null;
            string name = id!.Trim().Trim('"');
            if (name.Equals("UTC", StringComparison.OrdinalIgnoreCase) || name.Equals("Etc/UTC", StringComparison.OrdinalIgnoreCase)) return null;
            try
            {
                return TimeZoneInfo.FindSystemTimeZoneById(name);
            }
            catch (Exception ex) when (ex is TimeZoneNotFoundException || ex is InvalidTimeZoneException)
            {
                return null;
            }
        }

        // Outlook knows a zone by its Windows name.
        private static string ZoneName(TimeZoneInfo zone, string id)
        {
#if NET8_0_OR_GREATER
            if (TimeZoneInfo.TryConvertIanaIdToWindowsId(id.Trim().Trim('"'), out var windowsId)) return windowsId;
            if (zone.HasIanaId && TimeZoneInfo.TryConvertIanaIdToWindowsId(zone.Id, out windowsId)) return windowsId;
#endif
            return zone.Id;
        }

        // An ISO 8601 duration as iCalendar writes it: "-PT15M", "P1D", "PT1H30M", "P1W".
        private static TimeSpan? ParseDuration(string? value)
        {
            if (string.IsNullOrWhiteSpace(value)) return null;
            string v = value!.Trim().ToUpperInvariant();
            bool negative = v.StartsWith("-");
            v = v.TrimStart('+', '-');
            if (!v.StartsWith("P")) return null;

            var total = TimeSpan.Zero;
            var number = new StringBuilder();
            foreach (char c in v.Substring(1))
            {
                if (char.IsDigit(c)) { number.Append(c); continue; }
                if (c == 'T') continue;
                if (number.Length == 0 || !int.TryParse(number.ToString(), out int n)) return null;
                number.Clear();
                switch (c)
                {
                    case 'W': total += TimeSpan.FromDays(7 * n); break;
                    case 'D': total += TimeSpan.FromDays(n); break;
                    case 'H': total += TimeSpan.FromHours(n); break;
                    case 'M': total += TimeSpan.FromMinutes(n); break;
                    case 'S': total += TimeSpan.FromSeconds(n); break;
                    default: return null;
                }
            }
            return negative ? -total : total;
        }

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
            if (!int.TryParse(value, out int priority) || priority == 0) return PropertyTags.ImportanceNormal;
            return priority < 5 ? PropertyTags.ImportanceHigh : priority > 5 ? PropertyTags.ImportanceLow : PropertyTags.ImportanceNormal;
        }

        private static void AddCategories(List<string> target, Component e)
        {
            foreach (var line in e.Lines.Where(l => l.Name == "CATEGORIES"))
                foreach (var category in line.ListValues(','))
                    if (category.Length > 0 && !target.Contains(category)) target.Add(category);
        }

        private static string Decode(byte[] bytes)
        {
            if (bytes == null) throw new ArgumentNullException(nameof(bytes));
            if (bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF)
                return Encoding.UTF8.GetString(bytes, 3, bytes.Length - 3);
            return Encoding.UTF8.GetString(bytes);
        }
    }
}

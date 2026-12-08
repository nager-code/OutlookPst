using System;
using System.Collections.Generic;
using System.Linq;
using PstBuilder.Ltp;

namespace PstBuilder.Messaging
{
    /// <summary>A postal address of a contact.</summary>
    public sealed class PostalAddress
    {
        /// <summary>Street, possibly several lines.</summary>
        public string? Street { get; set; }
        /// <summary>City.</summary>
        public string? City { get; set; }
        /// <summary>State or province.</summary>
        public string? State { get; set; }
        /// <summary>Postal code.</summary>
        public string? PostalCode { get; set; }
        /// <summary>Country or region.</summary>
        public string? Country { get; set; }

        /// <summary>True when no part of the address is given.</summary>
        public bool IsEmpty => string.IsNullOrEmpty(Street) && string.IsNullOrEmpty(City) && string.IsNullOrEmpty(State)
            && string.IsNullOrEmpty(PostalCode) && string.IsNullOrEmpty(Country);

        // The address as one text, the way Outlook shows it in the address box of a contact.
        internal string Format()
        {
            string cityLine = string.Join(" ", new[] { City, State, PostalCode }.Where(p => !string.IsNullOrEmpty(p)));
            return string.Join("\r\n", new[] { Street, cityLine, Country }.Where(p => !string.IsNullOrEmpty(p)));
        }
    }

    /// <summary>A contact (IPM.Contact). In plain words: one address-book card.</summary>
    public sealed class ContactItem
    {
        /// <summary>Full display name.</summary>
        public string DisplayName { get; set; } = string.Empty;
        /// <summary>Title before the name, such as "Dr.".</summary>
        public string? NamePrefix { get; set; }
        /// <summary>Given (first) name.</summary>
        public string? GivenName { get; set; }
        /// <summary>Middle name.</summary>
        public string? MiddleName { get; set; }
        /// <summary>Surname (last name).</summary>
        public string? Surname { get; set; }
        /// <summary>Suffix after the name, such as "Jr.".</summary>
        public string? NameSuffix { get; set; }
        /// <summary>Nickname.</summary>
        public string? Nickname { get; set; }
        /// <summary>Company.</summary>
        public string? Company { get; set; }
        /// <summary>Department.</summary>
        public string? Department { get; set; }
        /// <summary>Office location.</summary>
        public string? OfficeLocation { get; set; }
        /// <summary>Job title.</summary>
        public string? JobTitle { get; set; }
        /// <summary>Manager's name.</summary>
        public string? Manager { get; set; }
        /// <summary>Assistant's name.</summary>
        public string? Assistant { get; set; }
        /// <summary>Spouse's or partner's name.</summary>
        public string? Spouse { get; set; }
        /// <summary>Primary e-mail address.</summary>
        public string? Email { get; set; }
        /// <summary>Second e-mail address.</summary>
        public string? Email2 { get; set; }
        /// <summary>Third e-mail address.</summary>
        public string? Email3 { get; set; }
        /// <summary>Instant messaging address.</summary>
        public string? ImAddress { get; set; }
        /// <summary>Web page.</summary>
        public string? WebPage { get; set; }
        /// <summary>Business phone.</summary>
        public string? BusinessPhone { get; set; }
        /// <summary>Second business phone.</summary>
        public string? BusinessPhone2 { get; set; }
        /// <summary>Business fax.</summary>
        public string? BusinessFax { get; set; }
        /// <summary>Home phone.</summary>
        public string? HomePhone { get; set; }
        /// <summary>Mobile phone.</summary>
        public string? MobilePhone { get; set; }
        /// <summary>Other phone.</summary>
        public string? OtherPhone { get; set; }
        /// <summary>Business address.</summary>
        public PostalAddress? BusinessAddress { get; set; }
        /// <summary>Home address.</summary>
        public PostalAddress? HomeAddress { get; set; }
        /// <summary>Other address.</summary>
        public PostalAddress? OtherAddress { get; set; }
        /// <summary>Birthday (the date; the time of day is ignored).</summary>
        public DateTime? Birthday { get; set; }
        /// <summary>Wedding anniversary (the date; the time of day is ignored).</summary>
        public DateTime? Anniversary { get; set; }
        /// <summary>The contact's picture, as the bytes of a JPEG or PNG file.</summary>
        public byte[]? Photo { get; set; }
        /// <summary>Free-text notes (body).</summary>
        public string? Notes { get; set; }
        /// <summary>Categories.</summary>
        public List<string> Categories { get; } = new List<string>();

        /// <summary>Maps this contact to a message property bag.</summary>
        public MessageItem ToMessageItem()
        {
            string fileAs = !string.IsNullOrEmpty(DisplayName)
                ? DisplayName
                : string.Join(" ", new[] { GivenName, MiddleName, Surname }.Where(p => !string.IsNullOrEmpty(p)));

            var m = new MessageItem { MessageClass = "IPM.Contact", Subject = fileAs, Body = Notes ?? string.Empty };
            m.Categories.AddRange(Categories);
            AddText(m.Properties, PropertyTags.DisplayName, fileAs);
            AddText(m.Properties, PropertyTags.DisplayNamePrefix, NamePrefix);
            AddText(m.Properties, PropertyTags.GivenName, GivenName);
            AddText(m.Properties, PropertyTags.MiddleName, MiddleName);
            AddText(m.Properties, PropertyTags.Surname, Surname);
            AddText(m.Properties, PropertyTags.Generation, NameSuffix);
            AddText(m.Properties, PropertyTags.Nickname, Nickname);
            AddText(m.Properties, PropertyTags.CompanyName, Company);
            AddText(m.Properties, PropertyTags.DepartmentName, Department);
            AddText(m.Properties, PropertyTags.OfficeLocation, OfficeLocation);
            AddText(m.Properties, PropertyTags.JobTitle, JobTitle);
            AddText(m.Properties, PropertyTags.ManagerName, Manager);
            AddText(m.Properties, PropertyTags.Assistant, Assistant);
            AddText(m.Properties, PropertyTags.SpouseName, Spouse);
            AddText(m.Properties, PropertyTags.BusinessHomePage, WebPage);
            AddText(m.Properties, PropertyTags.BusinessTelephoneNumber, BusinessPhone);
            AddText(m.Properties, PropertyTags.Business2TelephoneNumber, BusinessPhone2);
            AddText(m.Properties, PropertyTags.BusinessFaxNumber, BusinessFax);
            AddText(m.Properties, PropertyTags.HomeTelephoneNumber, HomePhone);
            AddText(m.Properties, PropertyTags.MobileTelephoneNumber, MobilePhone);
            AddText(m.Properties, PropertyTags.OtherTelephoneNumber, OtherPhone);
            if (Birthday.HasValue) m.Properties.Add(Property.Time(PropertyTags.Birthday, DateOnly(Birthday.Value)));
            if (Anniversary.HasValue) m.Properties.Add(Property.Time(PropertyTags.WeddingAnniversary, DateOnly(Anniversary.Value)));

            m.NamedProperties.Add(NamedProperty.Text(PropertySets.Address, ItemsLids.FileUnder, fileAs));
            if (!string.IsNullOrEmpty(ImAddress))
                m.NamedProperties.Add(NamedProperty.Text(PropertySets.Address, ItemsLids.InstantMessagingAddress, ImAddress!));

            // Each e-mail address has its own block of properties; the two "provider" properties tell
            // Outlook which of the three slots are in use.
            var slots = new List<int>();
            AddEmail(m, fileAs, Email, 0, ItemsLids.Email1DisplayName, slots);
            AddEmail(m, fileAs, Email2, 1, ItemsLids.Email2DisplayName, slots);
            AddEmail(m, fileAs, Email3, 2, ItemsLids.Email3DisplayName, slots);
            if (slots.Count > 0)
            {
                m.NamedProperties.Add(NamedProperty.Numeric(PropertySets.Address, ItemsLids.AddressBookProviderEmailList, PropertyType.MultipleInteger32,
                    slots.SelectMany(s => BitConverter.GetBytes(s)).ToArray()));
                m.NamedProperties.Add(NamedProperty.Int32(PropertySets.Address, ItemsLids.AddressBookProviderArrayType, slots.Sum(s => 1 << s)));
            }

            if (BusinessAddress != null && !BusinessAddress.IsEmpty)
            {
                AddNamedText(m, ItemsLids.WorkAddressStreet, BusinessAddress.Street);
                AddNamedText(m, ItemsLids.WorkAddressCity, BusinessAddress.City);
                AddNamedText(m, ItemsLids.WorkAddressState, BusinessAddress.State);
                AddNamedText(m, ItemsLids.WorkAddressPostalCode, BusinessAddress.PostalCode);
                AddNamedText(m, ItemsLids.WorkAddressCountry, BusinessAddress.Country);
                AddNamedText(m, ItemsLids.WorkAddress, BusinessAddress.Format());
            }
            if (HomeAddress != null && !HomeAddress.IsEmpty)
            {
                AddText(m.Properties, PropertyTags.HomeAddressStreet, HomeAddress.Street);
                AddText(m.Properties, PropertyTags.HomeAddressCity, HomeAddress.City);
                AddText(m.Properties, PropertyTags.HomeAddressStateOrProvince, HomeAddress.State);
                AddText(m.Properties, PropertyTags.HomeAddressPostalCode, HomeAddress.PostalCode);
                AddText(m.Properties, PropertyTags.HomeAddressCountry, HomeAddress.Country);
                AddNamedText(m, ItemsLids.HomeAddress, HomeAddress.Format());
            }
            if (OtherAddress != null && !OtherAddress.IsEmpty)
            {
                AddText(m.Properties, PropertyTags.OtherAddressStreet, OtherAddress.Street);
                AddText(m.Properties, PropertyTags.OtherAddressCity, OtherAddress.City);
                AddText(m.Properties, PropertyTags.OtherAddressStateOrProvince, OtherAddress.State);
                AddText(m.Properties, PropertyTags.OtherAddressPostalCode, OtherAddress.PostalCode);
                AddText(m.Properties, PropertyTags.OtherAddressCountry, OtherAddress.Country);
                AddNamedText(m, ItemsLids.OtherAddress, OtherAddress.Format());
            }

            if (Photo != null && Photo.Length > 0)
            {
                m.Attachments.Add(new AttachmentItem { FileName = "ContactPicture.jpg", Content = Photo, IsContactPhoto = true });
                m.NamedProperties.Add(NamedProperty.Bool(PropertySets.Address, ItemsLids.HasPicture, true));
            }
            return m;
        }

        private static void AddEmail(MessageItem m, string displayName, string? address, int slot, uint firstLid, List<int> slots)
        {
            if (string.IsNullOrEmpty(address)) return;
            slots.Add(slot);
            // The block is: display name, (entry id), address type, address, original display name.
            m.NamedProperties.Add(NamedProperty.Text(PropertySets.Address, firstLid, displayName + " (" + address + ")"));
            m.NamedProperties.Add(NamedProperty.Text(PropertySets.Address, firstLid + 2, "SMTP"));
            m.NamedProperties.Add(NamedProperty.Text(PropertySets.Address, firstLid + 3, address!));
            m.NamedProperties.Add(NamedProperty.Text(PropertySets.Address, firstLid + 4, address!));
        }

        private static void AddNamedText(MessageItem m, uint lid, string? value)
        {
            if (!string.IsNullOrEmpty(value)) m.NamedProperties.Add(NamedProperty.Text(PropertySets.Address, lid, value!));
        }

        private static DateTime DateOnly(DateTime value) =>
            new DateTime(value.Year, value.Month, value.Day, 0, 0, 0, DateTimeKind.Utc);

        private static void AddText(List<Property> list, ushort tag, string? value)
        {
            if (!string.IsNullOrEmpty(value)) list.Add(Property.Unicode(tag, value!));
        }
    }

    /// <summary>The part someone has in a meeting.</summary>
    public enum AttendeeType
    {
        /// <summary>Attendance is required.</summary>
        Required = 1,
        /// <summary>Attendance is optional.</summary>
        Optional = 2,
        /// <summary>A room or a piece of equipment.</summary>
        Resource = 3,
    }

    /// <summary>The answer of the mailbox owner to a meeting.</summary>
    public enum MeetingResponse
    {
        /// <summary>No answer, or not a meeting.</summary>
        None = 0,
        /// <summary>The owner organized the meeting.</summary>
        Organizer = 1,
        /// <summary>Tentatively accepted.</summary>
        Tentative = 2,
        /// <summary>Accepted.</summary>
        Accepted = 3,
        /// <summary>Declined.</summary>
        Declined = 4,
        /// <summary>Not yet answered.</summary>
        NotResponded = 5,
    }

    /// <summary>Someone invited to a meeting.</summary>
    public sealed class AttendeeItem
    {
        /// <summary>Display name.</summary>
        public string DisplayName { get; set; } = string.Empty;
        /// <summary>E-mail address.</summary>
        public string EmailAddress { get; set; } = string.Empty;
        /// <summary>Required, optional or a resource.</summary>
        public AttendeeType Type { get; set; } = AttendeeType.Required;
        /// <summary>The answer this attendee gave, as the organizer's copy of the meeting tracks it.</summary>
        public MeetingResponse Response { get; set; } = MeetingResponse.None;
    }

    /// <summary>A calendar appointment or meeting (IPM.Appointment).</summary>
    public sealed class AppointmentItem
    {
        /// <summary>Subject.</summary>
        public string Subject { get; set; } = string.Empty;
        /// <summary>Location.</summary>
        public string? Location { get; set; }
        /// <summary>Body text.</summary>
        public string? Body { get; set; }
        /// <summary>Optional HTML body.</summary>
        public string? BodyHtml { get; set; }
        /// <summary>Start time (UTC).</summary>
        public DateTime StartUtc { get; set; }
        /// <summary>End time (UTC).</summary>
        public DateTime EndUtc { get; set; }
        /// <summary>
        /// All-day event. The start and end are then midnight in the appointment's time zone, as UTC.
        /// </summary>
        public bool AllDay { get; set; }
        /// <summary>Busy status (0=Free,1=Tentative,2=Busy,3=OOF,4=Working elsewhere).</summary>
        public int BusyStatus { get; set; } = 2;
        /// <summary>
        /// The time zone the appointment was made in. A repeating appointment is laid out in this zone,
        /// so its occurrences stay at the same local time when the clocks change; when null, a repeating
        /// appointment is laid out in UTC.
        /// </summary>
        public PstTimeZone? TimeZone { get; set; }
        /// <summary>Optional recurrence rule; when set the appointment becomes a recurring series.</summary>
        public Recurrence? Recurrence { get; set; }
        /// <summary>Minutes before the start at which to remind; null for no reminder.</summary>
        public int? ReminderMinutesBeforeStart { get; set; }
        /// <summary>Organizer's display name. Setting an organizer or attendees makes the appointment a meeting.</summary>
        public string? OrganizerName { get; set; }
        /// <summary>Organizer's e-mail address.</summary>
        public string? OrganizerEmail { get; set; }
        /// <summary>The people and resources invited.</summary>
        public List<AttendeeItem> Attendees { get; } = new List<AttendeeItem>();
        /// <summary>The mailbox owner's answer to the meeting.</summary>
        public MeetingResponse Response { get; set; } = MeetingResponse.None;
        /// <summary>The meeting was cancelled.</summary>
        public bool IsCancelled { get; set; }
        /// <summary>Importance (0 = low, 1 = normal, 2 = high).</summary>
        public int Importance { get; set; } = PropertyTags.ImportanceNormal;
        /// <summary>Sensitivity (0 = normal, 1 = personal, 2 = private, 3 = confidential).</summary>
        public int Sensitivity { get; set; } = PropertyTags.SensitivityNormal;
        /// <summary>Categories.</summary>
        public List<string> Categories { get; } = new List<string>();

        /// <summary>Maps this appointment to a message property bag.</summary>
        public MessageItem ToMessageItem()
        {
            var m = new MessageItem
            {
                MessageClass = "IPM.Appointment",
                Subject = Subject,
                Body = Body ?? string.Empty,
                BodyHtml = string.IsNullOrEmpty(BodyHtml) ? null : BodyHtml,
                DeliveryTimeUtc = StartUtc,
                Importance = Importance,
                Sensitivity = Sensitivity,
            };
            m.Categories.AddRange(Categories);
            m.Properties.Add(Property.Time(PropertyTags.StartDate, StartUtc));
            m.Properties.Add(Property.Time(PropertyTags.EndDate, EndUtc));
            m.NamedProperties.Add(NamedProperty.Time(PropertySets.Appointment, ItemsLids.AppointmentStartWhole, StartUtc));
            m.NamedProperties.Add(NamedProperty.Time(PropertySets.Appointment, ItemsLids.AppointmentEndWhole, EndUtc));
            m.NamedProperties.Add(NamedProperty.Time(PropertySets.Common, ItemsLids.CommonStart, StartUtc));
            m.NamedProperties.Add(NamedProperty.Time(PropertySets.Common, ItemsLids.CommonEnd, EndUtc));
            m.NamedProperties.Add(NamedProperty.Int32(PropertySets.Appointment, ItemsLids.AppointmentDuration, (int)Math.Max(0, (EndUtc - StartUtc).TotalMinutes)));
            m.NamedProperties.Add(NamedProperty.Int32(PropertySets.Appointment, ItemsLids.BusyStatus, BusyStatus));
            m.NamedProperties.Add(NamedProperty.Bool(PropertySets.Appointment, ItemsLids.AppointmentSubType, AllDay));
            if (!string.IsNullOrEmpty(Location))
                m.NamedProperties.Add(NamedProperty.Text(PropertySets.Appointment, ItemsLids.Location, Location!));
            if (Sensitivity == PropertyTags.SensitivityPrivate)
                m.NamedProperties.Add(NamedProperty.Bool(PropertySets.Common, ItemsLids.Private, true));

            AddMeeting(m);
            AddReminder(m);

            // The zone the times are shown in when the appointment is opened.
            PstTimeZone? zone = TimeZone ?? (Recurrence != null ? PstTimeZone.Utc : null);
            if (zone != null)
            {
                byte[] definition = zone.ToTimeZoneDefinition();
                m.NamedProperties.Add(NamedProperty.Numeric(PropertySets.Appointment, ItemsLids.TimeZoneDefinitionStartDisplay, PropertyType.Binary, definition));
                m.NamedProperties.Add(NamedProperty.Numeric(PropertySets.Appointment, ItemsLids.TimeZoneDefinitionEndDisplay, PropertyType.Binary, definition));
            }

            if (Recurrence != null)
            {
                byte[] recur = RecurrenceBuilder.Build(Recurrence, StartUtc, EndUtc, zone!);
                m.NamedProperties.Add(NamedProperty.Numeric(PropertySets.Appointment, ItemsLids.AppointmentRecur, PropertyType.Binary, recur));
                m.NamedProperties.Add(NamedProperty.Bool(PropertySets.Appointment, ItemsLids.Recurring, true));
                m.NamedProperties.Add(NamedProperty.Int32(PropertySets.Appointment, ItemsLids.RecurrenceType, (int)Recurrence.Frequency + 1));
                m.NamedProperties.Add(NamedProperty.Text(PropertySets.Appointment, ItemsLids.RecurrencePattern, Recurrence.Frequency.ToString()));
                // The rules the pattern's local times are turned into UTC with.
                m.NamedProperties.Add(NamedProperty.Numeric(PropertySets.Appointment, ItemsLids.TimeZoneStruct, PropertyType.Binary, zone!.ToTimeZoneStruct()));
                m.NamedProperties.Add(NamedProperty.Text(PropertySets.Appointment, ItemsLids.TimeZoneDescription, zone.Name));
                m.NamedProperties.Add(NamedProperty.Numeric(PropertySets.Appointment, ItemsLids.TimeZoneDefinitionRecur, PropertyType.Binary, zone.ToTimeZoneDefinition()));
            }
            return m;
        }

        // An appointment with an organizer or attendees is a meeting: the people are its recipients, and
        // the state flags say so (MS-OXOCAL 2.2.1.10).
        private void AddMeeting(MessageItem m)
        {
            bool hasOrganizer = !string.IsNullOrEmpty(OrganizerEmail) || !string.IsNullOrEmpty(OrganizerName);
            if (!hasOrganizer && Attendees.Count == 0)
            {
                m.NamedProperties.Add(NamedProperty.Int32(PropertySets.Appointment, ItemsLids.AppointmentStateFlags, 0));
                return;
            }

            const int Meeting = 0x1, Received = 0x2, Cancelled = 0x4;
            int state = Meeting;
            if (Response != MeetingResponse.Organizer) state |= Received;
            if (IsCancelled) state |= Cancelled;
            m.NamedProperties.Add(NamedProperty.Int32(PropertySets.Appointment, ItemsLids.AppointmentStateFlags, state));
            m.NamedProperties.Add(NamedProperty.Int32(PropertySets.Appointment, ItemsLids.ResponseStatus, (int)Response));

            if (hasOrganizer)
            {
                string name = string.IsNullOrEmpty(OrganizerName) ? OrganizerEmail! : OrganizerName!;
                m.SenderName = name;
                m.SenderEmail = OrganizerEmail ?? string.Empty;
                m.Recipients.Add(new RecipientItem { DisplayName = name, EmailAddress = OrganizerEmail ?? string.Empty, RecipientType = PropertyTags.RecipTypeTo, IsOrganizer = true });
            }
            foreach (var attendee in Attendees)
            {
                m.Recipients.Add(new RecipientItem
                {
                    DisplayName = string.IsNullOrEmpty(attendee.DisplayName) ? attendee.EmailAddress : attendee.DisplayName,
                    EmailAddress = attendee.EmailAddress,
                    RecipientType = (int)attendee.Type,
                    TrackStatus = attendee.Response == MeetingResponse.None ? (int?)null : (int)attendee.Response,
                });
            }

            string Names(AttendeeType type) => string.Join("; ", Attendees.Where(a => a.Type == type)
                .Select(a => string.IsNullOrEmpty(a.DisplayName) ? a.EmailAddress : a.DisplayName));
            m.DisplayTo = Names(AttendeeType.Required);
            m.DisplayCc = Names(AttendeeType.Optional);
            m.DisplayBcc = Names(AttendeeType.Resource);
            AddAppointmentText(m, ItemsLids.ToAttendeesString, m.DisplayTo);
            AddAppointmentText(m, ItemsLids.CcAttendeesString, m.DisplayCc);
            AddAppointmentText(m, ItemsLids.AllAttendeesString, string.Join("; ", new[] { m.DisplayTo, m.DisplayCc }.Where(s => s.Length > 0)));
        }

        private void AddReminder(MessageItem m)
        {
            if (!ReminderMinutesBeforeStart.HasValue)
            {
                m.NamedProperties.Add(NamedProperty.Bool(PropertySets.Common, ItemsLids.ReminderSet, false));
                return;
            }

            int minutes = Math.Max(0, ReminderMinutesBeforeStart.Value);
            m.NamedProperties.Add(NamedProperty.Bool(PropertySets.Common, ItemsLids.ReminderSet, true));
            m.NamedProperties.Add(NamedProperty.Int32(PropertySets.Common, ItemsLids.ReminderDelta, minutes));
            m.NamedProperties.Add(NamedProperty.Time(PropertySets.Common, ItemsLids.ReminderTime, StartUtc));
            m.NamedProperties.Add(NamedProperty.Time(PropertySets.Common, ItemsLids.ReminderSignalTime, StartUtc.AddMinutes(-minutes)));
        }

        private static void AddAppointmentText(MessageItem m, uint lid, string value)
        {
            if (value.Length > 0) m.NamedProperties.Add(NamedProperty.Text(PropertySets.Appointment, lid, value));
        }
    }

    /// <summary>A task (IPM.Task).</summary>
    public sealed class TaskItem
    {
        /// <summary>Subject.</summary>
        public string Subject { get; set; } = string.Empty;
        /// <summary>Body text.</summary>
        public string? Body { get; set; }
        /// <summary>Status (0=NotStarted,1=InProgress,2=Complete,3=Waiting,4=Deferred).</summary>
        public int Status { get; set; }
        /// <summary>Percent complete (0.0–1.0).</summary>
        public double PercentComplete { get; set; }
        /// <summary>Marked complete.</summary>
        public bool Complete { get; set; }
        /// <summary>Optional start date (UTC).</summary>
        public DateTime? StartUtc { get; set; }
        /// <summary>Optional due date (UTC).</summary>
        public DateTime? DueUtc { get; set; }
        /// <summary>When the task was completed (UTC).</summary>
        public DateTime? CompletedUtc { get; set; }
        /// <summary>When to remind (UTC); null for no reminder.</summary>
        public DateTime? ReminderUtc { get; set; }
        /// <summary>
        /// Optional recurrence rule; when set the task repeats. The rule starts on the start date, or on
        /// the due date when there is no start date. Deleted and moved occurrences do not apply to tasks.
        /// </summary>
        public Recurrence? Recurrence { get; set; }
        /// <summary>Importance (0 = low, 1 = normal, 2 = high).</summary>
        public int Importance { get; set; } = PropertyTags.ImportanceNormal;
        /// <summary>Sensitivity (0 = normal, 1 = personal, 2 = private, 3 = confidential).</summary>
        public int Sensitivity { get; set; } = PropertyTags.SensitivityNormal;
        /// <summary>Categories.</summary>
        public List<string> Categories { get; } = new List<string>();

        /// <summary>Maps this task to a message property bag.</summary>
        public MessageItem ToMessageItem()
        {
            var m = new MessageItem
            {
                MessageClass = "IPM.Task",
                Subject = Subject,
                Body = Body ?? string.Empty,
                Importance = Importance,
                Sensitivity = Sensitivity,
            };
            m.Categories.AddRange(Categories);
            m.NamedProperties.Add(NamedProperty.Int32(PropertySets.Task, ItemsLids.TaskStatus, Status));
            m.NamedProperties.Add(NamedProperty.Double(PropertySets.Task, ItemsLids.PercentComplete, PercentComplete));
            m.NamedProperties.Add(NamedProperty.Bool(PropertySets.Task, ItemsLids.TaskComplete, Complete));
            if (StartUtc.HasValue)
            {
                m.NamedProperties.Add(NamedProperty.Time(PropertySets.Task, ItemsLids.TaskStartDate, StartUtc.Value));
                m.NamedProperties.Add(NamedProperty.Time(PropertySets.Common, ItemsLids.CommonStart, StartUtc.Value));
            }
            if (DueUtc.HasValue)
            {
                m.NamedProperties.Add(NamedProperty.Time(PropertySets.Task, ItemsLids.TaskDueDate, DueUtc.Value));
                m.NamedProperties.Add(NamedProperty.Time(PropertySets.Common, ItemsLids.CommonEnd, DueUtc.Value));
            }
            if (CompletedUtc.HasValue)
                m.NamedProperties.Add(NamedProperty.Time(PropertySets.Task, ItemsLids.TaskDateCompleted, CompletedUtc.Value));
            if (Sensitivity == PropertyTags.SensitivityPrivate)
                m.NamedProperties.Add(NamedProperty.Bool(PropertySets.Common, ItemsLids.Private, true));

            DateTime? first = StartUtc ?? DueUtc;
            if (Recurrence != null && first.HasValue)
            {
                m.NamedProperties.Add(NamedProperty.Numeric(PropertySets.Task, ItemsLids.TaskRecurrence, PropertyType.Binary, RecurrenceBuilder.BuildTaskPattern(Recurrence, first.Value)));
                m.NamedProperties.Add(NamedProperty.Bool(PropertySets.Task, ItemsLids.TaskFRecurring, true));
            }

            m.NamedProperties.Add(NamedProperty.Bool(PropertySets.Common, ItemsLids.ReminderSet, ReminderUtc.HasValue));
            if (ReminderUtc.HasValue)
            {
                m.NamedProperties.Add(NamedProperty.Time(PropertySets.Common, ItemsLids.ReminderTime, ReminderUtc.Value));
                m.NamedProperties.Add(NamedProperty.Time(PropertySets.Common, ItemsLids.ReminderSignalTime, ReminderUtc.Value));
            }
            return m;
        }
    }

    /// <summary>A member of a distribution list.</summary>
    public sealed class DistributionListMember
    {
        /// <summary>Display name.</summary>
        public string DisplayName { get; set; } = string.Empty;
        /// <summary>E-mail address.</summary>
        public string EmailAddress { get; set; } = string.Empty;
    }

    /// <summary>
    /// A distribution list, or contact group (IPM.DistList). In plain words: a name that stands for
    /// several addresses. The members are stored by their addresses, not as links to contacts.
    /// </summary>
    public sealed class DistributionListItem
    {
        /// <summary>The name of the list.</summary>
        public string Name { get; set; } = string.Empty;
        /// <summary>The members.</summary>
        public List<DistributionListMember> Members { get; } = new List<DistributionListMember>();
        /// <summary>Free-text notes (body).</summary>
        public string? Notes { get; set; }
        /// <summary>Categories.</summary>
        public List<string> Categories { get; } = new List<string>();

        /// <summary>Maps this list to a message property bag.</summary>
        public MessageItem ToMessageItem()
        {
            var m = new MessageItem { MessageClass = "IPM.DistList", Subject = Name, Body = Notes ?? string.Empty };
            m.Categories.AddRange(Categories);
            m.Properties.Add(Property.Unicode(PropertyTags.DisplayName, Name));
            m.NamedProperties.Add(NamedProperty.Text(PropertySets.Address, ItemsLids.FileUnder, Name));
            m.NamedProperties.Add(NamedProperty.Text(PropertySets.Address, ItemsLids.DistributionListName, Name));

            // Each member is a one-off entry id: the address itself, with no contact behind it. The list
            // of members and the list of their one-off forms are then the same, and the checksum over
            // the members is how Outlook notices that a list was changed elsewhere.
            var entryIds = new List<byte[]>();
            foreach (var member in Members)
            {
                if (string.IsNullOrEmpty(member.EmailAddress)) continue;
                string name = string.IsNullOrEmpty(member.DisplayName) ? member.EmailAddress : member.DisplayName;
                entryIds.Add(EntryId.OneOff(name, "SMTP", member.EmailAddress));
            }
            if (entryIds.Count > 0)
            {
                byte[] encoded = Property.EncodeMultipleBinary(entryIds);
                m.NamedProperties.Add(NamedProperty.Numeric(PropertySets.Address, ItemsLids.DistributionListMembers, PropertyType.MultipleBinary, encoded));
                m.NamedProperties.Add(NamedProperty.Numeric(PropertySets.Address, ItemsLids.DistributionListOneOffMembers, PropertyType.MultipleBinary, encoded));
                uint checksum = 0;
                foreach (var id in entryIds) checksum = PstBuilder.Foundation.Crc.Compute(checksum, id);
                m.NamedProperties.Add(NamedProperty.Int32(PropertySets.Address, ItemsLids.DistributionListChecksum, unchecked((int)checksum)));
            }
            return m;
        }
    }

    /// <summary>A sticky note (IPM.StickyNote).</summary>
    public sealed class NoteItem
    {
        /// <summary>Title (subject).</summary>
        public string Subject { get; set; } = string.Empty;
        /// <summary>Note text (body).</summary>
        public string Body { get; set; } = string.Empty;
        /// <summary>Color (0=Blue,1=Green,2=Pink,3=Yellow,4=White).</summary>
        public int Color { get; set; } = 3;

        /// <summary>Maps this note to a message property bag.</summary>
        public MessageItem ToMessageItem()
        {
            var m = new MessageItem { MessageClass = "IPM.StickyNote", Subject = Subject, Body = Body };
            m.NamedProperties.Add(NamedProperty.Int32(PropertySets.Note, ItemsLids.NoteColor, Color));
            return m;
        }
    }

    /// <summary>LIDs shared by the item mappers (kept internal to avoid leaking magic numbers).</summary>
    internal static class ItemsLids
    {
        // PSETID_Address (contacts)
        public const uint FileUnder = 0x8005;
        public const uint HasPicture = 0x8015;
        public const uint HomeAddress = 0x801A;
        public const uint WorkAddress = 0x801B;
        public const uint OtherAddress = 0x801C;
        public const uint AddressBookProviderEmailList = 0x8028;
        public const uint AddressBookProviderArrayType = 0x8029;
        public const uint WorkAddressStreet = 0x8045;
        public const uint WorkAddressCity = 0x8046;
        public const uint WorkAddressState = 0x8047;
        public const uint WorkAddressPostalCode = 0x8048;
        public const uint WorkAddressCountry = 0x8049;
        public const uint DistributionListChecksum = 0x804C;
        public const uint DistributionListName = 0x8053;
        public const uint DistributionListOneOffMembers = 0x8054;
        public const uint DistributionListMembers = 0x8055;
        public const uint InstantMessagingAddress = 0x8062;
        // Each e-mail block is display name, entry id (+1), address type (+2), address (+3), original display name (+4).
        public const uint Email1DisplayName = 0x8080;
        public const uint Email2DisplayName = 0x8090;
        public const uint Email3DisplayName = 0x80A0;

        // PSETID_Appointment (calendar)
        public const uint BusyStatus = 0x8205;
        public const uint Location = 0x8208;
        public const uint AppointmentStartWhole = 0x820D;
        public const uint AppointmentEndWhole = 0x820E;
        public const uint AppointmentDuration = 0x8213;
        public const uint AppointmentSubType = 0x8215;
        public const uint AppointmentRecur = 0x8216;
        public const uint AppointmentStateFlags = 0x8217;
        public const uint ResponseStatus = 0x8218;
        public const uint Recurring = 0x8223;
        public const uint RecurrenceType = 0x8231;
        public const uint RecurrencePattern = 0x8232;
        public const uint TimeZoneStruct = 0x8233;
        public const uint TimeZoneDescription = 0x8234;
        public const uint AllAttendeesString = 0x8238;
        public const uint ToAttendeesString = 0x823B;
        public const uint CcAttendeesString = 0x823C;
        public const uint TimeZoneDefinitionStartDisplay = 0x825E;
        public const uint TimeZoneDefinitionEndDisplay = 0x825F;
        public const uint TimeZoneDefinitionRecur = 0x8260;

        // PSETID_Task
        public const uint TaskStatus = 0x8101;
        public const uint PercentComplete = 0x8102;
        public const uint TaskStartDate = 0x8104;
        public const uint TaskDueDate = 0x8105;
        public const uint TaskDateCompleted = 0x810F;
        public const uint TaskRecurrence = 0x8116;
        public const uint TaskComplete = 0x811C;
        public const uint TaskFRecurring = 0x8126;

        // PSETID_Note
        public const uint NoteColor = 0x8B00;

        // PSETID_Common
        public const uint ReminderDelta = 0x8501;
        public const uint ReminderTime = 0x8502;
        public const uint ReminderSet = 0x8503;
        public const uint Private = 0x8506;
        public const uint CommonStart = 0x8516;
        public const uint CommonEnd = 0x8517;
        public const uint FlagRequest = 0x8530;
        public const uint ReminderSignalTime = 0x8560;

        /// <summary>The string name of the categories property in PS_PUBLIC_STRINGS (PidNameKeywords).</summary>
        public const string Keywords = "Keywords";

        /// <summary>The text Outlook stores as the request of a plain follow-up flag.</summary>
        public const string FlagRequestFollowUp = "Follow up";
    }

    /// <summary>Convenience methods for adding typed items to a folder.</summary>
    public static class FolderItemExtensions
    {
        /// <summary>Adds a contact.</summary>
        public static MessageItem AddContact(this FolderItem folder, ContactItem contact) =>
            folder.AddMessage(contact.ToMessageItem());
        /// <summary>Adds an appointment.</summary>
        public static MessageItem AddAppointment(this FolderItem folder, AppointmentItem appt) =>
            folder.AddMessage(appt.ToMessageItem());
        /// <summary>Adds a task.</summary>
        public static MessageItem AddTask(this FolderItem folder, TaskItem task) =>
            folder.AddMessage(task.ToMessageItem());
        /// <summary>Adds a note.</summary>
        public static MessageItem AddNote(this FolderItem folder, NoteItem note) =>
            folder.AddMessage(note.ToMessageItem());
        /// <summary>Adds a distribution list.</summary>
        public static MessageItem AddDistributionList(this FolderItem folder, DistributionListItem list) =>
            folder.AddMessage(list.ToMessageItem());
    }
}

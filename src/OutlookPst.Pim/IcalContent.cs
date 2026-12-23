using OutlookPst.Messaging;

namespace OutlookPst.Pim;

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
    /// <summary>
    /// The event, with its changed occurrences recorded on its recurrence; null if there is none, or
    /// if it has no start that can be read: an event that starts at no time has no place in a calendar.
    /// </summary>
    public AppointmentItem? Appointment { get; internal set; }
    /// <summary>The task; null if there is none.</summary>
    public TaskItem? Task { get; internal set; }
    /// <summary>For a REPLY: the answer of the attendee who sent it.</summary>
    public PstMeetingResponse ReplyResponse { get; internal set; }
}

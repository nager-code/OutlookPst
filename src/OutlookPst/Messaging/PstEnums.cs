using System;

namespace OutlookPst.Messaging;

/// <summary>The state of a message (PidTagMessageFlags, MS-OXCMSG 2.2.1.6).</summary>
[Flags]
public enum PstMessageFlags
{
    /// <summary>No flag is set.</summary>
    None = 0,

    /// <summary>The message has been read.</summary>
    Read = 0x01,

    /// <summary>The message has not been changed since it was delivered.</summary>
    Unmodified = 0x02,

    /// <summary>The message is marked for sending.</summary>
    Submitted = 0x04,

    /// <summary>The message is still being written: a draft.</summary>
    Unsent = 0x08,

    /// <summary>The message has attachments.</summary>
    HasAttachments = 0x10,

    /// <summary>The message was sent by the owner of the mailbox.</summary>
    FromMe = 0x20,

    /// <summary>The message is folder associated information: a setting, a view or a rule, not an item.</summary>
    Associated = 0x40,

    /// <summary>The message is a copy of one whose delivery failed, to be sent again.</summary>
    Resend = 0x80,

    /// <summary>The sender asked for a receipt when the message is read.</summary>
    NotifyRead = 0x100,

    /// <summary>The sender asked for a receipt when the message is deleted unread.</summary>
    NotifyUnread = 0x200,

    /// <summary>The message has been read at least once.</summary>
    EverRead = 0x400,

    /// <summary>The message came from the internet.</summary>
    Internet = 0x2000,

    /// <summary>The message came from outside the organization.</summary>
    Untrusted = 0x8000,
}

/// <summary>The importance of a message (PidTagImportance).</summary>
public enum PstImportance
{
    /// <summary>Low importance.</summary>
    Low = 0,

    /// <summary>Normal importance.</summary>
    Normal = 1,

    /// <summary>High importance.</summary>
    High = 2,
}

/// <summary>The sensitivity of a message (PidTagSensitivity).</summary>
public enum PstSensitivity
{
    /// <summary>Not sensitive.</summary>
    Normal = 0,

    /// <summary>Personal.</summary>
    Personal = 1,

    /// <summary>Private.</summary>
    Private = 2,

    /// <summary>Confidential.</summary>
    Confidential = 3,
}

/// <summary>The form in which a message was written (PidTagNativeBody).</summary>
public enum PstBodyFormat
{
    /// <summary>The message does not say, and has no body to tell.</summary>
    Undefined = 0,

    /// <summary>Plain text.</summary>
    PlainText = 1,

    /// <summary>RTF.</summary>
    Rtf = 2,

    /// <summary>HTML.</summary>
    Html = 3,

    /// <summary>A signed message whose text is clear-signed.</summary>
    ClearSigned = 4,
}

/// <summary>The role of a recipient (PidTagRecipientType).</summary>
public enum PstRecipientType
{
    /// <summary>The sender: some writers list the author among the recipients.</summary>
    Originator = 0,

    /// <summary>A recipient in the To line; for a meeting, a required attendee.</summary>
    To = 1,

    /// <summary>A recipient in the Cc line; for a meeting, an optional attendee.</summary>
    Cc = 2,

    /// <summary>A recipient in the Bcc line; for a meeting, a resource.</summary>
    Bcc = 3,
}

/// <summary>The follow-up flag on a message.</summary>
public enum PstFollowUpFlag
{
    /// <summary>The message is not flagged.</summary>
    None = 0,

    /// <summary>The message is flagged for follow-up.</summary>
    Flagged = 1,

    /// <summary>The follow-up is marked complete.</summary>
    Complete = 2,
}

/// <summary>How an attachment holds its content (PidTagAttachMethod).</summary>
public enum PstAttachMethod
{
    /// <summary>The attachment has no content.</summary>
    None = 0,

    /// <summary>The content is in the attachment: a file.</summary>
    ByValue = 1,

    /// <summary>The attachment refers to a file by its path, which every recipient can reach.</summary>
    ByReference = 2,

    /// <summary>The attachment refers to a file by its path.</summary>
    ByReferenceOnly = 4,

    /// <summary>The attachment is a message.</summary>
    EmbeddedMessage = 5,

    /// <summary>The content is an OLE object, kept as a compound file.</summary>
    Ole = 6,

    /// <summary>The attachment refers to a file on the web.</summary>
    ByWebReference = 7,
}

/// <summary>How the time of an appointment shows in the calendar (PidLidBusyStatus, MS-OXOCAL 2.2.1.2).</summary>
public enum PstBusyStatus
{
    /// <summary>Free.</summary>
    Free = 0,

    /// <summary>Tentative.</summary>
    Tentative = 1,

    /// <summary>Busy.</summary>
    Busy = 2,

    /// <summary>Out of office.</summary>
    OutOfOffice = 3,

    /// <summary>Working elsewhere.</summary>
    WorkingElsewhere = 4,
}

/// <summary>The part someone has in a meeting.</summary>
public enum PstAttendeeType
{
    /// <summary>Attendance is required.</summary>
    Required = 1,

    /// <summary>Attendance is optional.</summary>
    Optional = 2,

    /// <summary>A room or a piece of equipment.</summary>
    Resource = 3,
}

/// <summary>The answer of the mailbox owner to a meeting.</summary>
public enum PstMeetingResponse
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

/// <summary>How far a task is (PidLidTaskStatus, MS-OXOTASK 2.2.2.2.2).</summary>
public enum PstTaskStatus
{
    /// <summary>Not started.</summary>
    NotStarted = 0,

    /// <summary>In progress.</summary>
    InProgress = 1,

    /// <summary>Complete.</summary>
    Complete = 2,

    /// <summary>Waiting on someone else.</summary>
    WaitingOnOther = 3,

    /// <summary>Deferred.</summary>
    Deferred = 4,
}

/// <summary>The color of a note (PidLidNoteColor, MS-OXONOTE 2.2.1.1).</summary>
public enum PstNoteColor
{
    /// <summary>Blue.</summary>
    Blue = 0,

    /// <summary>Green.</summary>
    Green = 1,

    /// <summary>Pink.</summary>
    Pink = 2,

    /// <summary>Yellow.</summary>
    Yellow = 3,

    /// <summary>White.</summary>
    White = 4,
}

using System;
using System.Collections.Generic;
using System.IO;
using OutlookPst.Foundation;

namespace OutlookPst.Messaging;

/// <summary>A recipient of a message.</summary>
public sealed class RecipientItem
{
    /// <summary>Display name.</summary>
    public string DisplayName { get; set; } = string.Empty;
    /// <summary>Email address.</summary>
    public string EmailAddress { get; set; } = string.Empty;
    /// <summary>Address type (e.g. "SMTP").</summary>
    public string AddressType { get; set; } = "SMTP";
    /// <summary>To, Cc or Bcc; for a meeting: required, optional or a resource.</summary>
    public PstRecipientType RecipientType { get; set; } = PstRecipientType.To;
    /// <summary>The recipient is the organizer of the meeting.</summary>
    public bool IsOrganizer { get; set; }
    /// <summary>For an attendee of a meeting: the answer given. Not written when null.</summary>
    public MeetingResponse? TrackStatus { get; set; }
}

/// <summary>
/// A file attachment on a message.
///
/// <para>Give it content one of two ways. For small/in-memory data set <see cref="Content"/> (stored
/// by value). For a large file, use <see cref="OpenContent"/> + <see cref="ContentLength"/> (or the
/// <see cref="FromFile(string,string,string)"/> / <see cref="FromStream"/> helpers): the bytes are then
/// read on demand and streamed to disk in blocks, so a multi-gigabyte attachment never has to be
/// loaded into a single array. When both are set, the stream source wins.</para>
/// </summary>
public sealed class AttachmentItem
{
    /// <summary>
    /// Display/file name (e.g. "report.pdf"). The file keeps only the last part of a path ("../../x.sh" becomes
    /// "x.sh"), and neither control characters nor the characters that set the direction text is shown in (U+202E
    /// and the like): a name from a mail must not lead a program that saves or shows the attachment astray. Of the
    /// name of an attached message (<see cref="EmbeddedMessage"/>), only those characters are left out.
    /// </summary>
    public string FileName { get; set; } = string.Empty;
    /// <summary>Raw attachment bytes (stored by value). Ignored when <see cref="OpenContent"/> is set.</summary>
    public byte[] Content { get; set; } = Array.Empty<byte>();
    /// <summary>
    /// Opens a fresh, readable stream over the attachment content. When set, the bytes are read on
    /// demand and streamed to disk (never fully buffered), and <see cref="ContentLength"/> must give the
    /// exact byte count. Invoked once; the returned stream is disposed by the writer.
    /// </summary>
    public Func<Stream>? OpenContent { get; set; }
    /// <summary>Exact byte length of the streamed content. Required (and only used) when <see cref="OpenContent"/> is set.</summary>
    public long ContentLength { get; set; }
    /// <summary>MIME content type (e.g. "application/pdf"). Optional.</summary>
    public string? MimeType { get; set; }
    /// <summary>Content-ID for inline (cid:) attachments. Optional.</summary>
    public string? ContentId { get; set; }
    /// <summary>True for an inline (rendered-in-body) attachment.</summary>
    public bool IsInline { get; set; }
    /// <summary>The attachment is the picture of the contact it is attached to.</summary>
    public bool IsContactPhoto { get; set; }
    /// <summary>
    /// A message attached to the message. When set, the attachment is stored as an Outlook item that
    /// opens as a message, with <see cref="FileName"/> as its name; <see cref="Content"/> is not used.
    /// </summary>
    public MessageItem? EmbeddedMessage { get; set; }

    /// <summary>
    /// Creates a streamed attachment backed by a file on disk: the file is opened and read block by
    /// block at write time, so its size never affects memory use. The file must still exist (and be
    /// unchanged in length) when the export runs.
    /// </summary>
    public static AttachmentItem FromFile(string path, string? fileName = null, string? mimeType = null)
    {
        if (path == null) throw new ArgumentNullException(nameof(path));
        long length = new FileInfo(path).Length;
        return new AttachmentItem
        {
            FileName = fileName ?? Path.GetFileName(path),
            MimeType = mimeType,
            ContentLength = length,
            OpenContent = () => new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read),
        };
    }

    /// <summary>
    /// Creates a streamed attachment from an arbitrary stream source. <paramref name="open"/> must
    /// return a fresh readable stream and <paramref name="length"/> its exact byte count.
    /// </summary>
    public static AttachmentItem FromStream(string fileName, Func<Stream> open, long length, string? mimeType = null)
    {
        if (open == null) throw new ArgumentNullException(nameof(open));
        if (length < 0) throw new ArgumentOutOfRangeException(nameof(length));
        return new AttachmentItem
        {
            FileName = fileName ?? string.Empty,
            MimeType = mimeType,
            ContentLength = length,
            OpenContent = open,
        };
    }
}

/// <summary>The follow-up flag on a message.</summary>
public enum FollowUpFlag
{
    /// <summary>The message is not flagged.</summary>
    None = 0,
    /// <summary>The message is flagged for follow-up.</summary>
    Flagged = 1,
    /// <summary>The follow-up is marked complete.</summary>
    Complete = 2,
}

/// <summary>A mail message to place in a folder.</summary>
public sealed class MessageItem
{
    /// <summary>Message class. Defaults to IPM.Note (a mail item).</summary>
    public string MessageClass { get; set; } = "IPM.Note";
    /// <summary>
    /// A mark of the caller's own, such as the ID of the message in the store it comes from. It is not written to the
    /// file: an export hands it back in <see cref="ExportItemError.Tag"/> when the message cannot be written, so that
    /// the caller knows which of its messages are not in the PST.
    /// </summary>
    public object? Tag { get; set; }
    /// <summary>Subject line.</summary>
    public string Subject { get; set; } = string.Empty;
    /// <summary>Plain-text body.</summary>
    public string Body { get; set; } = string.Empty;
    /// <summary>Optional HTML body. When set, written as PidTagHtml so viewers render rich content.</summary>
    public string? BodyHtml { get; set; }
    /// <summary>"To" display string.</summary>
    public string DisplayTo { get; set; } = string.Empty;
    /// <summary>"Cc" display string.</summary>
    public string DisplayCc { get; set; } = string.Empty;
    /// <summary>"Bcc" display string.</summary>
    public string DisplayBcc { get; set; } = string.Empty;
    /// <summary>Sender display name (shown in the "From" column).</summary>
    public string SenderName { get; set; } = string.Empty;
    /// <summary>Sender email address.</summary>
    public string SenderEmail { get; set; } = string.Empty;
    /// <summary>
    /// The state of the message: read by default. What <see cref="IsDraft"/>, <see cref="IsFromMe"/> and the
    /// attachments say of it is added when it is written.
    /// </summary>
    public PstMessageFlags Flags { get; set; } = PstMessageFlags.Read;
    /// <summary>The message is a draft: Outlook opens it for editing instead of for reading.</summary>
    public bool IsDraft { get; set; }
    /// <summary>The message was sent by the owner of the mailbox, as the messages in Sent Items are.</summary>
    public bool IsFromMe { get; set; }
    /// <summary>
    /// The conversation topic: the subject of the first message of the conversation, without reply
    /// prefixes. When null, it is derived from <see cref="Subject"/>.
    /// </summary>
    public string? ConversationTopic { get; set; }
    /// <summary>
    /// The conversation index (see <see cref="Conversation"/>). Messages whose index carries the same
    /// 16-byte id at offset 6 belong to one conversation. Not written when null.
    /// </summary>
    public byte[]? ConversationIndex { get; set; }
    /// <summary>The In-Reply-To header, including the angle brackets. Not written when empty.</summary>
    public string? InReplyTo { get; set; }
    /// <summary>The References header: message ids separated by spaces. Not written when empty.</summary>
    public string? References { get; set; }
    /// <summary>The internet headers the message arrived with, as text. Not written when empty.</summary>
    public string? TransportHeaders { get; set; }
    /// <summary>Importance.</summary>
    public PstImportance Importance { get; set; } = PstImportance.Normal;
    /// <summary>Sensitivity.</summary>
    public PstSensitivity Sensitivity { get; set; } = PstSensitivity.Normal;
    /// <summary>The Message-ID header, including the angle brackets. Not written when empty.</summary>
    public string? InternetMessageId { get; set; }
    /// <summary>Categories (shown as coloured labels in Outlook).</summary>
    public List<string> Categories { get; } = new List<string>();
    /// <summary>
    /// Follow-up flag. The flag shows in the message list; the start and due dates that drive the
    /// To-Do bar are not written.
    /// </summary>
    public FollowUpFlag FollowUpFlag { get; set; } = FollowUpFlag.None;
    /// <summary>When the follow-up was completed (UTC). Only used with <see cref="Messaging.FollowUpFlag.Complete"/>.</summary>
    public DateTime? FlagCompleteTimeUtc { get; set; }
    /// <summary>Delivery time (UTC).</summary>
    public DateTime DeliveryTimeUtc { get; set; } = DateTime.UtcNow;
    /// <summary>Submit time (UTC).</summary>
    public DateTime SubmitTimeUtc { get; set; } = DateTime.UtcNow;
    /// <summary>Creation time (UTC).</summary>
    public DateTime CreationTimeUtc { get; set; } = DateTime.UtcNow;
    /// <summary>Last modification time (UTC).</summary>
    public DateTime LastModificationTimeUtc { get; set; } = DateTime.UtcNow;
    /// <summary>Recipients.</summary>
    public List<RecipientItem> Recipients { get; } = new List<RecipientItem>();
    /// <summary>The addresses a reply goes to when they are not the sender's (the Reply-To header).</summary>
    public List<RecipientItem> ReplyTo { get; } = new List<RecipientItem>();
    /// <summary>Attachments.</summary>
    public List<AttachmentItem> Attachments { get; } = new List<AttachmentItem>();
    /// <summary>Additional standard (already-resolved) properties, e.g. for non-mail item types.</summary>
    public List<Ltp.Property> Properties { get; } = new List<Ltp.Property>();
    /// <summary>Named properties (resolved to NPIDs at write time), e.g. contact/calendar/task fields.</summary>
    public List<NamedProperty> NamedProperties { get; } = new List<NamedProperty>();

    internal Nid Nid;
}

/// <summary>A folder in the store tree.</summary>
public sealed class FolderItem
{
    /// <summary>Folder display name.</summary>
    public string Name { get; set; } = string.Empty;
    /// <summary>Container class (PidTagContainerClass), e.g. "IPF.Contact", "IPF.Appointment".</summary>
    public string? ContainerClass { get; set; }
    /// <summary>The role of the folder, if Outlook is to treat it as one of its standard folders.</summary>
    public SpecialFolder? SpecialFolder { get; set; }
    /// <summary>Child folders.</summary>
    public List<FolderItem> Subfolders { get; } = new List<FolderItem>();
    /// <summary>Messages contained directly in this folder.</summary>
    public List<MessageItem> Messages { get; } = new List<MessageItem>();

    /// <summary>Adds and returns a child folder.</summary>
    public FolderItem AddFolder(string name)
    {
        var f = new FolderItem { Name = name };
        Subfolders.Add(f);
        return f;
    }

    /// <summary>Adds and returns a message.</summary>
    public MessageItem AddMessage(MessageItem message)
    {
        Messages.Add(message);
        return message;
    }

    /// <summary>
    /// Adds a contact, an appointment, a task, a note, a distribution list or an item of the caller's own type, and
    /// returns the message it is stored as.
    /// </summary>
    /// <remarks>
    /// A folder that does not say yet what it holds (no <see cref="ContainerClass"/>, no <see cref="SpecialFolder"/>
    /// and no messages) becomes one for such items, as in an export (<see cref="PstExportSession.Add"/>): a folder
    /// whose first item is a contact is a contacts folder.
    /// </remarks>
    public MessageItem Add(IPstItem item)
    {
        ArgumentNullException.ThrowIfNull(item);
        var message = item.ToMessageItem();
        if (string.IsNullOrEmpty(ContainerClass) && SpecialFolder == null && Messages.Count == 0)
            ContainerClass = item.ContainerClass;
        return AddMessage(message);
    }
}

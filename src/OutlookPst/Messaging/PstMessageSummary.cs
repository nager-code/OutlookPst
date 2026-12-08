using System;
using OutlookPst.Foundation;
using OutlookPst.Ltp;

namespace OutlookPst.Messaging;

/// <summary>
/// A message as the contents table of its folder lists it: what a message list shows, read without reading the
/// message. <see cref="Open"/> reads the message itself.
/// </summary>
/// <remarks>
/// The table is a copy of some properties of each message that the writer keeps up to date. When a message is
/// damaged, its row often is not: a list can still show it.
/// </remarks>
public sealed class PstMessageSummary
{
    internal PstMessageSummary(PstFolder folder, TableRow row)
    {
        Folder = folder;
        Row = row;
        Nid = new Nid(row.RowId);
    }

    /// <summary>The folder that lists the message.</summary>
    public PstFolder Folder { get; }

    /// <summary>The ID of the message's node.</summary>
    public Nid Nid { get; }

    /// <summary>The row of the contents table, for the columns the members of this class do not give.</summary>
    public TableRow Row { get; }

    /// <summary>The class of the message (PidTagMessageClass), such as IPM.Note; null when not given.</summary>
    public string? MessageClass => Text(PropertyTags.MessageClass);

    /// <summary>The subject, without the marker some writers put before it (see <see cref="PstMessage.Subject"/>).</summary>
    public string? Subject => PstMessage.CleanSubject(Text(PropertyTags.Subject));

    /// <summary>The name of the author (PidTagSentRepresentingName, or PidTagSenderName); null when not given.</summary>
    public string? SenderName => Text(PropertyTags.SentRepresentingName) ?? Text(PropertyTags.SenderName);

    /// <summary>The names of the To recipients, separated by semicolons (PidTagDisplayTo).</summary>
    public string? DisplayTo => Text(PropertyTags.DisplayTo);

    /// <summary>The names of the Cc recipients (PidTagDisplayCc).</summary>
    public string? DisplayCc => Text(PropertyTags.DisplayCc);

    /// <summary>When the message was sent (PidTagClientSubmitTime), in UTC.</summary>
    public DateTime? SentTime => Value(PropertyTags.ClientSubmitTime, ValueReader.Time);

    /// <summary>When the message was delivered (PidTagMessageDeliveryTime), in UTC.</summary>
    public DateTime? ReceivedTime => Value(PropertyTags.MessageDeliveryTime, ValueReader.Time);

    /// <summary>When the message was last changed (PidTagLastModificationTime), in UTC.</summary>
    public DateTime? LastModificationTime => Value(PropertyTags.LastModificationTime, ValueReader.Time);

    /// <summary>The size of the message in bytes, as the writer computed it (PidTagMessageSize).</summary>
    public long? Size => Value(PropertyTags.MessageSize, ValueReader.Int64);

    /// <summary>The state of the message (PidTagMessageFlags).</summary>
    public PstMessageFlags Flags => (PstMessageFlags)(Value(PropertyTags.MessageFlags, ValueReader.Int32) ?? 0);

    /// <summary>Whether the message has been read. A row that does not say counts as read.</summary>
    public bool IsRead => Value(PropertyTags.MessageFlags, ValueReader.Int32) is not { } flags || (flags & (int)PstMessageFlags.Read) != 0;

    /// <summary>Whether the message has attachments, as its flags say.</summary>
    public bool HasAttachments => (Flags & PstMessageFlags.HasAttachments) != 0;

    /// <summary>The importance (PidTagImportance); normal when not given.</summary>
    public PstImportance Importance => (PstImportance)(Value(PropertyTags.Importance, ValueReader.Int32) ?? (int)PstImportance.Normal);

    /// <summary>The sensitivity (PidTagSensitivity); normal when not given.</summary>
    public PstSensitivity Sensitivity => (PstSensitivity)(Value(PropertyTags.Sensitivity, ValueReader.Int32) ?? 0);

    /// <summary>The topic of the conversation (PidTagConversationTopic): the subject without reply prefixes.</summary>
    public string? ConversationTopic => Text(PropertyTags.ConversationTopic);

    /// <summary>Reads the message.</summary>
    /// <exception cref="PstFormatException">The message is damaged or missing.</exception>
    public PstMessage Open()
    {
        if (!Folder.Store.File.Nodes.TryGetNode(Nid, out var node))
            throw new PstFormatException($"The file is damaged: folder {Folder.Nid} lists message {Nid}, which the file does not have.");
        return new PstMessage(Folder.Store, node);
    }

    /// <inheritdoc/>
    public override string ToString() => $"Message {Nid}";

    private string? Text(ushort id) => Row.TryGetValue(id, out var value) ? ValueReader.String(value, Folder.Store.AnsiEncoding) : null;

    private T? Value<T>(ushort id, Func<PropertyValue?, T?> read)
        where T : struct =>
        Row.TryGetValue(id, out var value) ? read(value) : null;
}

using System;
using System.Buffers.Binary;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.Text;
using OutlookPst.Foundation;
using OutlookPst.Ltp;
using OutlookPst.Ndb;
using OutlookPst.Rtf;

namespace OutlookPst.Messaging;

/// <summary>
/// A message (MS-PST 2.4.5): a mail, or another item such as an appointment, a contact or a task, with its
/// recipients, attachments and body. The members give what all of them have; <see cref="Properties"/> and
/// <see cref="TryGetNamedValue"/> give the rest.
/// </summary>
/// <remarks>
/// The properties are read when the message is opened; recipients, attachments and the body when asked for. Strings
/// of 8 bits are decoded with the code page the message gives (PidTagMessageCodepage), or else with
/// <see cref="PstReadOptions.AnsiEncoding"/>.
/// </remarks>
public sealed class PstMessage
{
    private static readonly Nid RecipientTable = new Nid(0x692);
    private static readonly Nid AttachmentTable = new Nid(0x671);

    private const ushort SubjectPrefixId = 0x003D;
    private const ushort NormalizedSubjectId = 0x0E1D;
    private const ushort RtfCompressedId = 0x1009;
    private const ushort MessageCodepageId = 0x3FFD;

    private static readonly PropertyName Keywords = PropertyName.FromName(PropertySets.PublicStrings, "Keywords");

    private IReadOnlyList<PstRecipient>? _recipients;
    private IReadOnlyList<PstAttachment>? _attachments;
    private byte[]? _rtf;

    /// <summary>
    /// How deep messages may be attached to messages. Mail nests a forward or two; deeper than this only a damaged or
    /// made-up file goes, one whose attachments lead back to a message they belong to, which a reader that follows
    /// them would follow for ever.
    /// </summary>
    internal const int MaxAttachedDepth = 64;

    internal PstMessage(PstStore store, Node node, int depth = 0)
    {
        Store = store;
        Node = node;
        Depth = depth;
        Properties = PropertyContext.Read(node);
        Encoding = (ValueReader.Int32(Find(MessageCodepageId)) is { } codePage ? CodePages.Find(codePage) : null) ?? store.AnsiEncoding;
    }

    /// <summary>The store the message is in.</summary>
    public PstStore Store { get; }

    /// <summary>The ID of the message's node; for an attached message, of its subnode in the attachment.</summary>
    public Nid Nid => Node.Nid;

    /// <summary>Whether the message is attached to another message rather than in a folder.</summary>
    public bool IsAttached => Node.IsSubnode;

    // How many messages this one is attached below: 0 for a message in a folder.
    internal int Depth { get; }

    /// <summary>The properties of the message, for those the members of this class do not give.</summary>
    public PropertyContext Properties { get; }

    /// <summary>The class of the message (PidTagMessageClass), such as IPM.Note or IPM.Appointment; null when not given.</summary>
    public string? MessageClass => Text(PropertyTags.MessageClass);

    /// <summary>
    /// The subject (PidTagSubject), with its prefix, such as "RE: ". Some writers put a marker before the subject that
    /// gives the length of its prefix: the marker is left out.
    /// </summary>
    public string? Subject => CleanSubject(Text(PropertyTags.Subject));

    /// <summary>The prefix of the subject (PidTagSubjectPrefix), such as "RE: "; null when not given.</summary>
    public string? SubjectPrefix => Text(SubjectPrefixId);

    /// <summary>The subject without its prefix (PidTagNormalizedSubject); null when not given.</summary>
    public string? NormalizedSubject => Text(NormalizedSubjectId);

    /// <summary>
    /// The author: the one the message is from (PidTagSentRepresenting…), which is the From header of a mail. Null when
    /// the message does not say.
    /// </summary>
    public PstAddress? From => PstAddress.Create(
        Text(PropertyTags.SentRepresentingName), Text(PropertyTags.SentRepresentingEmailAddress),
        Text(PropertyTags.SentRepresentingAddressType), Text(PropertyTags.SentRepresentingSmtpAddress));

    /// <summary>
    /// The one who sent the message (PidTagSender…): the author, or someone sending on the author's behalf, which is the
    /// Sender header of a mail. Null when the message does not say.
    /// </summary>
    public PstAddress? Sender => PstAddress.Create(
        Text(PropertyTags.SenderName), Text(PropertyTags.SenderEmailAddress),
        Text(PropertyTags.SenderAddressType), Text(PropertyTags.SenderSmtpAddress));

    /// <summary>The names of the To recipients, separated by semicolons (PidTagDisplayTo).</summary>
    public string? DisplayTo => Text(PropertyTags.DisplayTo);

    /// <summary>The names of the Cc recipients (PidTagDisplayCc).</summary>
    public string? DisplayCc => Text(PropertyTags.DisplayCc);

    /// <summary>The names of the Bcc recipients (PidTagDisplayBcc).</summary>
    public string? DisplayBcc => Text(PropertyTags.DisplayBcc);

    /// <summary>When the message was sent (PidTagClientSubmitTime), in UTC.</summary>
    public DateTime? SentTime => ValueReader.Time(Find(PropertyTags.ClientSubmitTime));

    /// <summary>When the message was delivered (PidTagMessageDeliveryTime), in UTC.</summary>
    public DateTime? ReceivedTime => ValueReader.Time(Find(PropertyTags.MessageDeliveryTime));

    /// <summary>When the message was made (PidTagCreationTime), in UTC.</summary>
    public DateTime? CreationTime => ValueReader.Time(Find(PropertyTags.CreationTime));

    /// <summary>When the message was last changed (PidTagLastModificationTime), in UTC.</summary>
    public DateTime? LastModificationTime => ValueReader.Time(Find(PropertyTags.LastModificationTime));

    /// <summary>The size of the message in bytes, as the writer computed it (PidTagMessageSize).</summary>
    public long? Size => ValueReader.Int64(Find(PropertyTags.MessageSize));

    /// <summary>The state of the message (PidTagMessageFlags).</summary>
    public PstMessageFlags Flags => (PstMessageFlags)(ValueReader.Int32(Find(PropertyTags.MessageFlags)) ?? 0);

    /// <summary>Whether the message has been read. A message that does not say counts as read.</summary>
    public bool IsRead => ValueReader.Int32(Find(PropertyTags.MessageFlags)) is not { } flags || (flags & (int)PstMessageFlags.Read) != 0;

    /// <summary>Whether the message is a draft that has not been sent (MSGFLAG_UNSENT).</summary>
    public bool IsDraft => (Flags & PstMessageFlags.Unsent) != 0;

    /// <summary>Whether the message has attachments, as its flags say.</summary>
    public bool HasAttachments => (Flags & PstMessageFlags.HasAttachments) != 0;

    /// <summary>The importance (PidTagImportance); normal when not given.</summary>
    public PstImportance Importance => (PstImportance)(ValueReader.Int32(Find(PropertyTags.Importance)) ?? (int)PstImportance.Normal);

    /// <summary>The sensitivity (PidTagSensitivity); normal when not given.</summary>
    public PstSensitivity Sensitivity => (PstSensitivity)(ValueReader.Int32(Find(PropertyTags.Sensitivity)) ?? 0);

    /// <summary>The follow-up flag (PidTagFlagStatus).</summary>
    public FollowUpFlag FollowUpFlag => ValueReader.Int32(Find(PropertyTags.FlagStatus)) switch
    {
        PropertyTags.FlagStatusFlagged => FollowUpFlag.Flagged,
        PropertyTags.FlagStatusComplete => FollowUpFlag.Complete,
        _ => FollowUpFlag.None,
    };

    /// <summary>The Message-ID header (PidTagInternetMessageId), with its angle brackets.</summary>
    public string? InternetMessageId => Text(PropertyTags.InternetMessageId);

    /// <summary>The In-Reply-To header (PidTagInReplyToId).</summary>
    public string? InReplyTo => Text(PropertyTags.InReplyToId);

    /// <summary>The References header (PidTagInternetReferences).</summary>
    public string? References => Text(PropertyTags.InternetReferences);

    /// <summary>The internet headers the message arrived with (PidTagTransportMessageHeaders).</summary>
    public string? TransportHeaders => Text(PropertyTags.TransportMessageHeaders);

    /// <summary>The topic of the conversation (PidTagConversationTopic): the subject without reply prefixes.</summary>
    public string? ConversationTopic => Text(PropertyTags.ConversationTopic);

    /// <summary>The position of the message in its conversation (PidTagConversationIndex); see <see cref="Conversation"/>.</summary>
    public byte[]? ConversationIndex => ValueReader.Binary(Find(PropertyTags.ConversationIndex));

    /// <summary>The categories (the named property Keywords); empty when there are none.</summary>
    public IReadOnlyList<string> Categories =>
        TryGetNamedValue(Keywords, out var value) && ValueReader.Strings(value, Encoding) is { } categories
            ? categories
            : Array.Empty<string>();

    /// <summary>
    /// The form in which the message was written (PidTagNativeBody). When the message does not say, the form of the
    /// body it has: HTML before RTF before plain text.
    /// </summary>
    public PstBodyFormat BodyFormat
    {
        get
        {
            if (ValueReader.Int32(Find(PropertyTags.NativeBody)) is { } native and > 0 and <= (int)PstBodyFormat.ClearSigned)
                return (PstBodyFormat)native;
            if (Properties.Contains(PropertyTags.Html)) return PstBodyFormat.Html;
            if (Properties.Contains(RtfCompressedId)) return PstBodyFormat.Rtf;
            if (Properties.Contains(PropertyTags.Body)) return PstBodyFormat.PlainText;
            return PstBodyFormat.Undefined;
        }
    }

    /// <summary>The encoding of the 8-bit strings of the message.</summary>
    internal Encoding Encoding { get; }

    internal Node Node { get; }

    /// <summary>
    /// The plain text of the body (PidTagBody); for a message that keeps its body only as RTF made from plain text,
    /// or that leaves PidTagBody empty, the text the RTF holds. Null when there is neither.
    /// </summary>
    /// <exception cref="PstValueTooLargeException">The body is larger than <see cref="PstReadOptions.MaxValueLength"/>.</exception>
    /// <exception cref="PstFormatException">The body is damaged.</exception>
    public string? GetBodyText()
    {
        var text = Text(PropertyTags.Body);
        if (!string.IsNullOrEmpty(text)) return text;
        return CompressedRtfBody() is { } rtf && RtfEncapsulation.TryExtractText(rtf, out var fromRtf) ? fromRtf : text;
    }

    /// <summary>
    /// The HTML body (PidTagHtml), decoded with the code page the message gives for it (PidTagInternetCodepage); for a
    /// message that keeps its body only as RTF made from HTML, or that leaves PidTagHtml empty, the HTML the RTF holds.
    /// Null when there is neither.
    /// </summary>
    /// <exception cref="PstValueTooLargeException">The body is larger than <see cref="PstReadOptions.MaxValueLength"/>.</exception>
    /// <exception cref="PstFormatException">The body is damaged.</exception>
    public string? GetBodyHtml()
    {
        var html = Find(PropertyTags.Html) switch
        {
            { Type: PropertyType.Binary } value => DecodeHtml(value.GetBinary()),
            { Type: PropertyType.String or PropertyType.String8 } value => value.GetString(Encoding),
            _ => null,
        };
        html = html?.TrimEnd('\0');
        if (!string.IsNullOrWhiteSpace(html)) return html;
        return CompressedRtfBody() is { } rtf && RtfEncapsulation.TryExtractHtml(rtf, out var fromRtf) ? fromRtf : html;
    }

    /// <summary>
    /// The RTF body (PidTagRtfCompressed), decompressed. It may encapsulate HTML or plain text, which
    /// <see cref="GetBodyHtml"/> and <see cref="GetBodyText"/> give. Null when the message has none.
    /// </summary>
    /// <exception cref="PstValueTooLargeException">The body is larger than <see cref="PstReadOptions.MaxValueLength"/>.</exception>
    /// <exception cref="PstFormatException">The body is damaged.</exception>
    public string? GetBodyRtf() => CompressedRtfBody() is { } rtf ? RtfEncapsulation.GetString(rtf) : null;

    /// <summary>The recipients, from the recipient table, in its order. Read once, when first asked for.</summary>
    /// <exception cref="PstFormatException">The recipient table is damaged.</exception>
    public IReadOnlyList<PstRecipient> GetRecipients() =>
        ValueReader.Once(ref _recipients, this, static message => message.ReadRecipients());

    /// <summary>
    /// The attachments, from the attachment table, in the order they were added to the message (the order of their
    /// node IDs, which a store hands out counting up; the rows of the table need not be in that order). Read once,
    /// when first asked for; the properties of each attachment are read when it is first asked for one.
    /// </summary>
    /// <exception cref="PstFormatException">The attachment table is damaged.</exception>
    public IReadOnlyList<PstAttachment> GetAttachments() =>
        ValueReader.Once(ref _attachments, this, static message => message.ReadAttachments());

    /// <summary>
    /// The addresses a reply goes to when they are not the author's (PidTagReplyRecipientEntries and
    /// PidTagReplyRecipientNames, the Reply-To header); empty when there are none.
    /// </summary>
    /// <exception cref="PstFormatException">The list of addresses is damaged.</exception>
    public IReadOnlyList<PstAddress> GetReplyTo()
    {
        var entries = ValueReader.Binary(Find(PropertyTags.ReplyRecipientEntries));
        if (entries == null) return Array.Empty<PstAddress>();
        var names = Text(PropertyTags.ReplyRecipientNames)?.Split(';') ?? Array.Empty<string>();
        var result = new List<PstAddress>();
        int index = 0;
        foreach (var entryId in ReadFlatEntryList(entries))
        {
            string? name = index < names.Length ? names[index].Trim() : null;
            var address = OneOffAddress(entryId, name) ?? PstAddress.Create(name, null, null, null);
            if (address != null) result.Add(address);
            index++;
        }
        return result;
    }

    /// <summary>Gets the value of a named property, if the message has one.</summary>
    public bool TryGetNamedValue(PropertyName name, [NotNullWhen(true)] out PropertyValue? value)
    {
        value = null;
        return Store.File.NamedProperties.TryGetId(name, out ushort id) && Properties.TryGetValue(id, out value);
    }

    /// <inheritdoc/>
    public override string ToString() => $"Message {Nid}";

    /// <summary>
    /// A subject without the marker before it: the character 0x01 and a character that gives the length of the
    /// prefix (MS-OXCMSG 2.2.1.46).
    /// </summary>
    internal static string? CleanSubject(string? subject) =>
        subject is { Length: >= 2 } && subject[0] == '\u0001' ? subject.Substring(2) : subject;

    private IReadOnlyList<PstRecipient> ReadRecipients()
    {
        var result = new List<PstRecipient>();
        if (!Node.TryGetSubnode(RecipientTable, out var node)) return result;
        foreach (var row in TableContext.Read(node).Rows)
            result.Add(PstRecipient.Read(row, Encoding));
        return result;
    }

    private IReadOnlyList<PstAttachment> ReadAttachments()
    {
        var result = new List<PstAttachment>();
        if (!Node.TryGetSubnode(AttachmentTable, out var node)) return result;
        foreach (var row in TableContext.Read(node).Rows)
            result.Add(new PstAttachment(this, new Nid(row.RowId)));
        result.Sort(static (a, b) => a.Nid.Index.CompareTo(b.Nid.Index));
        return result;
    }

    private byte[]? CompressedRtfBody()
    {
        if (_rtf != null) return _rtf;
        if (Find(RtfCompressedId) is not { Type: PropertyType.Binary } value) return null;
        var options = Store.File.Nodes.Options;
        return _rtf = CompressedRtf.Decompress(value.GetBinary(), options.VerifyChecksums, options.MaxValueLength);
    }

    /// <summary>
    /// Decodes the bytes of an HTML body: by the byte order mark they start with; else with the code page the message
    /// gives for its body; else as UTF-8 when they are valid UTF-8; else with the code page of its strings.
    /// </summary>
    private string DecodeHtml(byte[] html)
    {
        foreach (var encoding in new Encoding[] { Encoding.UTF8, Encoding.Unicode, Encoding.BigEndianUnicode })
        {
            var preamble = encoding.Preamble;
            if (html.AsSpan().StartsWith(preamble)) return encoding.GetString(html, preamble.Length, html.Length - preamble.Length);
        }
        if (ValueReader.Int32(Find(PropertyTags.InternetCodepage)) is { } codePage && CodePages.Find(codePage) is { } byCodePage)
            return byCodePage.GetString(html);
        if (System.Text.Unicode.Utf8.IsValid(html)) return Encoding.UTF8.GetString(html);
        return Encoding.GetString(html);
    }

    /// <summary>The entry IDs of a FLATENTRYLIST (MS-OXCDATA 2.3.3): a count, a size, then each ID with its length.</summary>
    private static List<byte[]> ReadFlatEntryList(byte[] list)
    {
        var result = new List<byte[]>();
        if (list.Length < 8) throw new PstFormatException("The file is damaged: a list of entry IDs is shorter than its header.");
        int count = BinaryPrimitives.ReadInt32LittleEndian(list);
        int position = 8;
        for (int i = 0; i < count; i++)
        {
            if (position + 4 > list.Length)
                throw new PstFormatException("The file is damaged: a list of entry IDs ends before its last entry.");
            int length = BinaryPrimitives.ReadInt32LittleEndian(list.AsSpan(position));
            position += 4;
            if (length < 0 || length > list.Length - position)
                throw new PstFormatException("The file is damaged: an entry ID reaches beyond its list.");
            result.Add(list.AsSpan(position, length).ToArray());
            position += length + (4 - length % 4) % 4;
        }
        return result;
    }

    /// <summary>The address of a one-off entry ID (MS-OXCDATA 2.2.5.1), or null for an entry ID of another kind.</summary>
    private PstAddress? OneOffAddress(byte[] entryId, string? name)
    {
        ReadOnlySpan<byte> oneOffProvider = [0x81, 0x2B, 0x1F, 0xA4, 0xBE, 0xA3, 0x10, 0x19, 0x9D, 0x6E, 0x00, 0xDD, 0x01, 0x0F, 0x54, 0x02];
        if (entryId.Length < 24 || !entryId.AsSpan(4, 16).SequenceEqual(oneOffProvider)) return null;
        bool unicode = (BinaryPrimitives.ReadUInt16LittleEndian(entryId.AsSpan(22)) & 0x8000) != 0;
        int position = 24;
        string? Next()
        {
            int end = position;
            if (unicode)
            {
                while (end + 1 < entryId.Length && (entryId[end] != 0 || entryId[end + 1] != 0)) end += 2;
                var text = Encoding.Unicode.GetString(entryId, position, Math.Min(end, entryId.Length) - position);
                position = end + 2;
                return text;
            }
            while (end < entryId.Length && entryId[end] != 0) end++;
            var narrow = Encoding.GetString(entryId, position, end - position);
            position = end + 1;
            return narrow;
        }
        var displayName = position < entryId.Length ? Next() : null;
        var addressType = position < entryId.Length ? Next() : null;
        var emailAddress = position < entryId.Length ? Next() : null;
        return PstAddress.Create(displayName ?? name, emailAddress, addressType, null);
    }

    private string? Text(ushort id) => ValueReader.String(Find(id), Encoding);

    private PropertyValue? Find(ushort id) => Properties.TryGetValue(id, out var value) ? value : null;
}

using System;
using System.Collections.Generic;
using System.Text;
using OutlookPst.Foundation;
using OutlookPst.Ltp;
using OutlookPst.Ndb;
using static OutlookPst.Messaging.FolderTables;

namespace OutlookPst.Messaging;

/// <summary>
/// Writes messages (MS-PST 2.4.5): the property context of a message, its recipient table, its attachments and the
/// messages attached to it. Which folder lists a message is not its affair.
/// </summary>
internal sealed class MessageWriter
{
    /// <summary>
    /// The largest value a single attachment, or a whole message, may have: MAPI states sizes as
    /// signed 32-bit numbers, so nothing larger can be described in the file.
    /// </summary>
    public const long MaxItemBytes = int.MaxValue - (1 << 20);

    private const int NativeBodyPlain = 1;
    private const int NativeBodyHtml = 3;

    private readonly NdbOutput _ndb;
    private readonly LtpWriter _ltp;
    private readonly NamedPropertyRegistry _named;
    private readonly Func<Guid> _newGuid;
    private uint _nextIndex;
    private uint _nextRecipientRowId = 1;

    /// <param name="ndb">Where the messages go.</param>
    /// <param name="named">Gives the named properties of the messages their IDs.</param>
    /// <param name="newGuid">Where the search keys of the messages come from.</param>
    /// <param name="firstIndex">The index of the ID the first message gets.</param>
    public MessageWriter(NdbOutput ndb, NamedPropertyRegistry named, Func<Guid> newGuid, uint firstIndex)
    {
        _ndb = ndb;
        _ltp = new LtpWriter(ndb);
        _named = named;
        _newGuid = newGuid;
        _nextIndex = firstIndex;
    }

    /// <summary>Refuses a message the format has no room for, before any of it is written.</summary>
    /// <exception cref="NotSupportedException">The message is too large, or holds messages attached too deeply.</exception>
    public static void Validate(MessageItem m)
    {
        ValidateSize(m);
        ValidateDepth(m);
    }

    // Sizes are 32-bit in the format, so an item that cannot be described is refused before any of
    // it is written.
    private static void ValidateSize(MessageItem m)
    {
        long total = 0;
        foreach (var attachment in m.Attachments)
        {
            long length = attachment.OpenContent != null ? attachment.ContentLength : attachment.Content.Length;
            if (length > MaxItemBytes)
                throw new NotSupportedException($"The attachment '{attachment.FileName}' is {length:N0} bytes; the largest an Outlook data file can hold is {MaxItemBytes:N0} bytes.");
            total += length;
        }
        if (total > MaxItemBytes)
            throw new NotSupportedException($"The attachments of '{m.Subject}' are {total:N0} bytes in all; the largest message an Outlook data file can hold is {MaxItemBytes:N0} bytes.");
    }

    // A message attached to a message is written from within the writing of that message, one level of the stack
    // for each. An item nested deeper than any mail is, by a mistake or by intent, is refused before any of it is
    // written, instead of ending the process with a stack overflow.
    private static void ValidateDepth(MessageItem m)
    {
        var pending = new Stack<(MessageItem Item, int Depth)>();
        pending.Push((m, 0));
        while (pending.Count > 0)
        {
            var (item, depth) = pending.Pop();
            foreach (var attachment in item.Attachments)
            {
                if (attachment.EmbeddedMessage == null) continue;
                if (depth >= PstConstants.MaxAttachedMessageDepth)
                    throw new NotSupportedException($"'{m.Subject}' holds messages attached to messages more than {PstConstants.MaxAttachedMessageDepth} deep.");
                pending.Push((attachment.EmbeddedMessage, depth + 1));
            }
        }
    }

    /// <summary>
    /// Writes a message as a node of a folder and returns the row that lists it there. When it fails, what was written
    /// of the message is for the caller to undo (<see cref="NdbOutput.RollbackTo"/>).
    /// </summary>
    public ContentsRow Write(MessageItem m, Nid folder)
    {
        uint recipientRowId = _nextRecipientRowId;
        try
        {
            m.Nid = new Nid(NidType.NormalMessage, _nextIndex++);
            int flags = EffectiveFlags(m);
            string topic = m.ConversationTopic ?? Conversation.StripSubjectPrefixes(m.Subject);
            var (data, subnodes, size) = WriteBlocks(m, flags, topic);
            _ndb.AddNode(m.Nid, data, subnodes, folder);
            return new ContentsRow
            {
                RowId = m.Nid.Value,
                MessageClass = m.MessageClass,
                Subject = m.Subject,
                Sender = m.SenderName,
                DisplayTo = m.DisplayTo,
                DisplayCc = m.DisplayCc,
                ConversationTopic = topic,
                ConversationIndex = m.ConversationIndex,
                Flags = flags,
                Importance = (int)m.Importance,
                Sensitivity = (int)m.Sensitivity,
                DeliveryFileTime = m.DeliveryTimeUtc.ToFileTimeUtc(),
                SubmitFileTime = m.SubmitTimeUtc.ToFileTimeUtc(),
                LastModFileTime = m.LastModificationTimeUtc.ToFileTimeUtc(),
                Size = size, // must equal the message's PidTagMessageSize (scanpst compares them)
            };
        }
        catch
        {
            _nextRecipientRowId = recipientRowId;
            throw;
        }
    }

    private static int EffectiveFlags(MessageItem m)
    {
        var flags = m.Flags;
        // Every attachment counts, also a picture the body shows: scanpst derives the flag from the
        // attachment table. What keeps such a picture out of the attachment list is its hidden flag.
        if (m.Attachments.Count > 0) flags |= PstMessageFlags.HasAttachments;
        if (m.IsDraft) flags |= PstMessageFlags.Unsent;
        if (m.IsFromMe) flags |= PstMessageFlags.FromMe;
        return (int)flags;
    }

    // Writes a message's blocks and returns where its property context and its subnodes are, with
    // its size. The caller makes it a node of a folder, or a subnode of an attachment when the
    // message is attached to another one.
    private (Bid Data, Bid Subnodes, int Size) WriteBlocks(MessageItem m, int flags, string topic)
    {
        // PidTagMessageSize (0x0E08) is a computed property: scanpst recomputes it and reports "row
        // doesn't match sub-object" when the stored value differs. What it computes is the number of
        // data bytes the message occupies: the payload of every data block of the message's property
        // context and of all its subnodes (recipient table, attachment table, attachments and spilled
        // values), not counting the blocks that only hold the trees together. Verified against the
        // values scanpst writes when it repairs a file, for messages with and without recipients,
        // attachments and spilled values. So the subnodes are staged first and their bytes counted,
        // and the property context is built last, once the total is known.
        var subEntries = new List<SlEntry>();
        var recipients = BuildRecipientTable(m);
        long dataBytes = LtpWriter.DataBytes(recipients);
        var (recipData, recipSub) = _ltp.Write(recipients);
        subEntries.Add(new SlEntry(Nid.RecipientTable, recipData, recipSub));
        if (m.Attachments.Count > 0) dataBytes += WriteAttachments(m, subEntries);

        var props = new List<Property>
        {
            Property.Unicode(PropertyTags.MessageClass, m.MessageClass),
            Property.Int32(PropertyTags.MessageFlags, flags),
            Property.Int32(PropertyTags.Importance, (int)m.Importance),
            Property.Int32(PropertyTags.Sensitivity, (int)m.Sensitivity),
            Property.Int32(PropertyTags.MessageStatus, 0),
            Property.Unicode(PropertyTags.ConversationTopic, topic),
            Property.Unicode(PropertyTags.Subject, m.Subject),
            Property.Unicode(PropertyTags.Body, m.Body),
            Property.Unicode(PropertyTags.SenderName, m.SenderName),
            Property.Unicode(PropertyTags.SenderEmailAddress, m.SenderEmail),
            Property.Unicode(PropertyTags.SentRepresentingName, m.SenderName),
            Property.Unicode(PropertyTags.SentRepresentingEmailAddress, m.SenderEmail),
            Property.Time(PropertyTags.MessageDeliveryTime, m.DeliveryTimeUtc),
            Property.Time(PropertyTags.ClientSubmitTime, m.SubmitTimeUtc),
            Property.Time(PropertyTags.CreationTime, m.CreationTimeUtc),
            Property.Time(PropertyTags.LastModificationTime, m.LastModificationTimeUtc),
            Property.Binary(PropertyTags.SearchKey, _newGuid().ToByteArray()),
        };
        if (!string.IsNullOrEmpty(m.BodyHtml))
        {
            props.Add(new Property(PropertyTags.Html, PropertyType.Binary, Encoding.UTF8.GetBytes(m.BodyHtml)));
            props.Add(Property.Int32(PropertyTags.NativeBody, NativeBodyHtml));
            // The HTML is stored as UTF-8 bytes; without the code page a reader has to guess, and
            // non-ASCII text comes out garbled when the HTML itself declares no charset.
            props.Add(Property.Int32(PropertyTags.InternetCodepage, PropertyTags.CodepageUtf8));
        }
        else
        {
            props.Add(Property.Int32(PropertyTags.NativeBody, NativeBodyPlain));
        }
        AddSender(m, props);
        AddReplyTo(m, props);
        // An empty "To" is left out: scanpst removes the property from an item without recipients,
        // which every contact, appointment, task and note is.
        if (!string.IsNullOrEmpty(m.DisplayTo))
            props.Add(Property.Unicode(PropertyTags.DisplayTo, m.DisplayTo));
        if (!string.IsNullOrEmpty(m.DisplayCc))
            props.Add(Property.Unicode(PropertyTags.DisplayCc, m.DisplayCc));
        if (!string.IsNullOrEmpty(m.DisplayBcc))
            props.Add(Property.Unicode(PropertyTags.DisplayBcc, m.DisplayBcc));
        if (!string.IsNullOrEmpty(m.InternetMessageId))
            props.Add(Property.Unicode(PropertyTags.InternetMessageId, m.InternetMessageId));
        if (m.ConversationIndex != null && m.ConversationIndex.Length > 0)
            props.Add(Property.Binary(PropertyTags.ConversationIndex, m.ConversationIndex));
        if (!string.IsNullOrEmpty(m.InReplyTo))
            props.Add(Property.Unicode(PropertyTags.InReplyToId, m.InReplyTo));
        if (!string.IsNullOrEmpty(m.References))
            props.Add(Property.Unicode(PropertyTags.InternetReferences, m.References));
        if (!string.IsNullOrEmpty(m.TransportHeaders))
            props.Add(Property.Unicode(PropertyTags.TransportMessageHeaders, m.TransportHeaders));
        if (m.Categories.Count > 0)
        {
            var keywords = NamedProperty.MultipleText(PropertySets.PublicStrings, ItemsLids.Keywords, m.Categories);
            props.Add(new Property(_named.Resolve(keywords), keywords.Type, keywords.Data));
        }
        AddFollowUpFlag(m, props);
        foreach (var p in m.Properties) props.Add(p);
        foreach (var np in m.NamedProperties) props.Add(new Property(_named.Resolve(np), np.Type, np.Data));

        // The size is a 32-bit value stored inside its own property record, so its value does not
        // change the layout: the property context is built once to measure it and once to store it.
        int messageSize = checked((int)(dataBytes + LtpWriter.DataBytes(BuildMessagePc(props, 0))));
        var (pcBid, subBid) = _ltp.Write(BuildMessagePc(props, messageSize), subEntries);
        return (pcBid, subBid, messageSize);
    }

    // What Outlook needs to treat the sender as someone it can reply to: the kind of address, and
    // an entry id and a search key built from it. Items without a sender address get none of it.
    private static void AddSender(MessageItem m, List<Property> props)
    {
        if (string.IsNullOrEmpty(m.SenderEmail)) return;

        const string Smtp = "SMTP";
        byte[] entryId = EntryId.OneOff(string.IsNullOrEmpty(m.SenderName) ? m.SenderEmail : m.SenderName, Smtp, m.SenderEmail);
        byte[] searchKey = EntryId.SearchKey(Smtp, m.SenderEmail);
        props.Add(Property.Unicode(PropertyTags.SenderAddressType, Smtp));
        props.Add(Property.Unicode(PropertyTags.SentRepresentingAddressType, Smtp));
        props.Add(Property.Binary(PropertyTags.SenderEntryId, entryId));
        props.Add(Property.Binary(PropertyTags.SentRepresentingEntryId, entryId));
        props.Add(Property.Binary(PropertyTags.SenderSearchKey, searchKey));
        props.Add(Property.Binary(PropertyTags.SentRepresentingSearchKey, searchKey));
        props.Add(Property.Unicode(PropertyTags.SenderSmtpAddress, m.SenderEmail));
        props.Add(Property.Unicode(PropertyTags.SentRepresentingSmtpAddress, m.SenderEmail));
    }

    private static void AddReplyTo(MessageItem m, List<Property> props)
    {
        if (m.ReplyTo.Count == 0) return;

        var entryIds = new List<byte[]>();
        var names = new List<string>();
        foreach (var r in m.ReplyTo)
        {
            string name = string.IsNullOrEmpty(r.DisplayName) ? r.EmailAddress : r.DisplayName;
            names.Add(name);
            entryIds.Add(EntryId.OneOff(name, r.AddressType, r.EmailAddress));
        }
        props.Add(Property.Unicode(PropertyTags.ReplyRecipientNames, string.Join("; ", names)));
        props.Add(Property.Binary(PropertyTags.ReplyRecipientEntries, EntryId.FlatList(entryIds)));
    }

    private static LtpContent BuildMessagePc(List<Property> props, int messageSize)
    {
        var pc = new PropertyContextBuilder();
        foreach (var p in props) pc.Add(p);
        pc.Add(Property.Int32(PropertyTags.MessageSize, messageSize));
        return pc.Build();
    }

    // The follow-up flag (MS-OXOFLAG). The status drives the flag column of the message list; the
    // request text is what Outlook shows in the info bar of the message.
    private void AddFollowUpFlag(MessageItem m, List<Property> props)
    {
        if (m.FollowUpFlag == PstFollowUpFlag.None) return;

        var request = NamedProperty.Text(PropertySets.Common, ItemsLids.FlagRequest, ItemsLids.FlagRequestFollowUp);
        props.Add(new Property(_named.Resolve(request), request.Type, request.Data));

        if (m.FollowUpFlag == PstFollowUpFlag.Flagged)
        {
            props.Add(Property.Int32(PropertyTags.FlagStatus, PropertyTags.FlagStatusFlagged));
            props.Add(Property.Int32(PropertyTags.FollowupIcon, PropertyTags.FollowupIconRed));
            props.Add(Property.Int32(PropertyTags.ToDoItemFlags, PropertyTags.ToDoTimeFlagged));
        }
        else
        {
            props.Add(Property.Int32(PropertyTags.FlagStatus, PropertyTags.FlagStatusComplete));
            if (m.FlagCompleteTimeUtc.HasValue)
                props.Add(Property.Time(PropertyTags.FlagCompleteTime, m.FlagCompleteTimeUtc.Value));
        }
    }

    // Writes the attachment table and the attachments, and returns the data bytes they occupy.
    private long WriteAttachments(MessageItem m, List<SlEntry> subEntries)
    {
        long dataBytes = 0;
        var attachTable = new TableContextBuilder()
            .AddColumn(PropertyTags.AttachSize, PropertyType.Integer32)
            .AddColumn(PropertyTags.AttachMethod, PropertyType.Integer32)
            .AddColumn(PropertyTags.RenderingPosition, PropertyType.Integer32)
            .AddColumn(PropertyTags.AttachFilename, PropertyType.String)
            .AddColumn(PropertyTags.AttachLongFilename, PropertyType.String)
            .AddColumn(PropertyTags.DisplayName, PropertyType.String);

        for (int i = 0; i < m.Attachments.Count; i++)
        {
            var att = m.Attachments[i];
            var attachNid = new Nid(NidType.Attachment, (uint)i);

            // A message attached to the message is written first, as a message of its own; the
            // attachment then points at it and carries it as a subnode.
            List<SlEntry>? embeddedEntry = null;
            (Nid nid, int size)? embedded = null;
            if (att.EmbeddedMessage != null)
            {
                var inner = att.EmbeddedMessage;
                var innerNid = new Nid(NidType.NormalMessage, _nextIndex++);
                string topic = inner.ConversationTopic ?? Conversation.StripSubjectPrefixes(inner.Subject);
                var (innerPc, innerSub, innerSize) = WriteBlocks(inner, EffectiveFlags(inner), topic);
                embedded = (innerNid, innerSize);
                embeddedEntry = [new SlEntry(innerNid, innerPc, innerSub)];
                dataBytes += innerSize;
            }

            // The name comes from a mail or a file someone else wrote: what is kept of it is a name, not a path, and
            // nothing in it is hidden or turns the text around (see AttachmentNames). An attached message's name is
            // its subject, in which a slash is no path.
            string name = embedded.HasValue ? AttachmentNames.StripHidden(att.FileName) : AttachmentNames.Clean(att.FileName);
            var props = BuildAttachmentProps(att, name, i, embedded);
            int attachSize = AttachmentSize(props, embedded?.size ?? 0);
            int method = embedded.HasValue ? PropertyTags.AttachEmbeddedMessage : PropertyTags.AttachByValue;
            // The row repeats what the attachment itself says, and scanpst compares the two: an
            // attached message has a name to show but no file name.
            var row = new Dictionary<uint, byte[]>
            {
                [Col(PropertyTags.AttachSize, PropertyType.Integer32)] = BitConverter.GetBytes(attachSize),
                [Col(PropertyTags.AttachMethod, PropertyType.Integer32)] = BitConverter.GetBytes(method),
                [Col(PropertyTags.RenderingPosition, PropertyType.Integer32)] = BitConverter.GetBytes(PropertyTags.RenderingPositionNone),
                [Col(PropertyTags.DisplayName, PropertyType.String)] = Utf16(name),
            };
            if (!embedded.HasValue)
            {
                row[Col(PropertyTags.AttachFilename, PropertyType.String)] = Utf16(name);
                row[Col(PropertyTags.AttachLongFilename, PropertyType.String)] = Utf16(name);
            }
            attachTable.AddRow(attachNid.Value, row);

            var pc = new PropertyContextBuilder();
            foreach (var p in props) pc.Add(p);
            pc.Add(Property.Int32(PropertyTags.AttachSize, attachSize));
            var attachPc = pc.Build();
            dataBytes += LtpWriter.DataBytes(attachPc);
            var (aData, aSub) = _ltp.Write(attachPc, embeddedEntry);
            subEntries.Add(new SlEntry(attachNid, aData, aSub));
        }

        var table = attachTable.Build();
        dataBytes += LtpWriter.DataBytes(table);
        var (atData, atSub) = _ltp.Write(table);
        subEntries.Add(new SlEntry(Nid.AttachmentTable, atData, atSub));
        return dataBytes;
    }

    // The attachment's non-size properties, in one place so the size sum and the PC never drift.
    private static List<Property> BuildAttachmentProps(AttachmentItem att, string name, int number, (Nid nid, int size)? embedded)
    {
        var props = new List<Property>
        {
            Property.Int32(PropertyTags.AttachMethod, embedded.HasValue ? PropertyTags.AttachEmbeddedMessage : PropertyTags.AttachByValue),
            Property.Int32(PropertyTags.AttachNumber, number),
            Property.Int32(PropertyTags.RenderingPosition, PropertyTags.RenderingPositionNone),
            Property.Int32(PropertyTags.ObjectType, PropertyTags.ObjectTypeAttachment),
            Property.Unicode(PropertyTags.DisplayName, name),
        };
        if (embedded.HasValue)
        {
            // An object property holds the id of the subnode the object is in, and its size.
            var reference = new byte[8];
            BitConverter.GetBytes(embedded.Value.nid.Value).CopyTo(reference, 0);
            BitConverter.GetBytes(embedded.Value.size).CopyTo(reference, 4);
            props.Add(new Property(PropertyTags.AttachDataObject, PropertyType.Object, reference));
        }
        else
        {
            props.Add(Property.Unicode(PropertyTags.AttachFilename, name));
            props.Add(Property.Unicode(PropertyTags.AttachLongFilename, name));
            // Byte[] content is stored by value; a stream source is read on demand (never buffered).
            props.Add(att.OpenContent != null
                ? Property.BinaryStream(PropertyTags.AttachDataBinary, att.OpenContent, att.ContentLength)
                : Property.Binary(PropertyTags.AttachDataBinary, att.Content));
        }
        if (!string.IsNullOrEmpty(att.MimeType))
            props.Add(Property.Unicode(PropertyTags.AttachMimeTag, att.MimeType));
        if (!string.IsNullOrEmpty(att.ContentId))
            props.Add(Property.Unicode(PropertyTags.AttachContentId, att.ContentId));
        if (att.IsInline)
        {
            props.Add(Property.Int32(PropertyTags.AttachFlags, PropertyTags.AttachFlagMhtmlRef));
            // The body shows it, so the attachment list does not have to.
            props.Add(Property.Bool(PropertyTags.AttachmentHidden, true));
        }
        if (att.IsContactPhoto)
            props.Add(Property.Bool(PropertyTags.AttachmentContactPhoto, true));
        return props;
    }

    // PidTagAttachSize = sum of the attachment's property value byte-lengths (incl. the 4-byte size
    // property itself); overhead 0, confirmed against a real Outlook attachment. An attached message
    // counts with its own size in place of the 8-byte reference to it, which is the value scanpst
    // writes when it repairs such an attachment.
    private static int AttachmentSize(List<Property> props, int embeddedSize)
    {
        long s = 4 + embeddedSize; // PidTagAttachSize (0x0E20) int32 counts toward its own total
        foreach (var p in props)
            if (p.Type != PropertyType.Object) s += p.ValueLength; // ValueLength covers streamed data
        return checked((int)s);
    }

    private LtpContent BuildRecipientTable(MessageItem m)
    {
        var tc = new TableContextBuilder()
            .AddColumn(PropertyTags.RecipientType, PropertyType.Integer32)
            .AddColumn(PropertyTags.ObjectType, PropertyType.Integer32)
            .AddColumn(PropertyTags.RecipientFlags, PropertyType.Integer32)
            .AddColumn(PropertyTags.DisplayName, PropertyType.String)
            .AddColumn(PropertyTags.EmailAddress, PropertyType.String)
            .AddColumn(PropertyTags.AddressType, PropertyType.String)
            .AddColumn(PropertyTags.Responsibility, PropertyType.Boolean)
            .AddColumn(PropertyTags.RecordKey, PropertyType.Binary)
            .AddColumn(PropertyTags.EntryId, PropertyType.Binary)
            .AddColumn(PropertyTags.SearchKey, PropertyType.Binary)
            .AddColumn(PropertyTags.DisplayType, PropertyType.Integer32)
            .AddColumn(PropertyTags.AddressBookDisplayNamePrintable, PropertyType.String)
            .AddColumn(PropertyTags.SendRichInfo, PropertyType.Boolean)
            .AddColumn(PropertyTags.RecipientTrackStatus, PropertyType.Integer32);
        foreach (var r in m.Recipients)
        {
            // The entry id and search key are what lets Outlook address a reply to the recipient.
            byte[] entryId = EntryId.OneOff(r.DisplayName, r.AddressType, r.EmailAddress);
            var cells = new Dictionary<uint, byte[]>
            {
                [Col(PropertyTags.RecordKey, PropertyType.Binary)] = entryId,
                [Col(PropertyTags.EntryId, PropertyType.Binary)] = entryId,
                [Col(PropertyTags.SearchKey, PropertyType.Binary)] = EntryId.SearchKey(r.AddressType, r.EmailAddress),
                [Col(PropertyTags.RecipientType, PropertyType.Integer32)] = BitConverter.GetBytes((int)r.RecipientType),
                [Col(PropertyTags.ObjectType, PropertyType.Integer32)] = BitConverter.GetBytes(PropertyTags.ObjectTypeMailUser),
                [Col(PropertyTags.RecipientFlags, PropertyType.Integer32)] = BitConverter.GetBytes(
                    PropertyTags.RecipFlagSendable | (r.IsOrganizer ? PropertyTags.RecipFlagOrganizer : 0)),
                [Col(PropertyTags.DisplayName, PropertyType.String)] = Utf16(r.DisplayName),
                [Col(PropertyTags.EmailAddress, PropertyType.String)] = Utf16(r.EmailAddress),
                [Col(PropertyTags.AddressType, PropertyType.String)] = Utf16(r.AddressType),
                [Col(PropertyTags.Responsibility, PropertyType.Boolean)] = [0],
                [Col(PropertyTags.DisplayType, PropertyType.Integer32)] = BitConverter.GetBytes(0),
                [Col(PropertyTags.AddressBookDisplayNamePrintable, PropertyType.String)] = Utf16(r.DisplayName),
                [Col(PropertyTags.SendRichInfo, PropertyType.Boolean)] = [0],
            };
            if (r.TrackStatus.HasValue)
                cells[Col(PropertyTags.RecipientTrackStatus, PropertyType.Integer32)] = BitConverter.GetBytes((int)r.TrackStatus.Value);
            tc.AddRow(_nextRecipientRowId++, cells);
        }
        return tc.Build();
    }
}

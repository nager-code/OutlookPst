using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using MimeKit;
using OutlookPst.Messaging;

namespace OutlookPst.Eml;

/// <summary>
/// Maps raw RFC822/MIME (.eml) messages to <see cref="MessageItem"/> instances using MimeKit.
/// This is the default source adapter; all MIME parsing happens here, the rest of the library
/// knows nothing about MIME.
/// </summary>
public static class EmlMapper
{
    /// <summary>
    /// A reasonable value for the attachment size above which <see cref="ToMessageItemFromFile"/>
    /// streams an attachment from the file instead of holding it in memory.
    /// </summary>
    public const long DefaultStreamThreshold = 64 * 1024;

    /// <summary>
    /// How deep messages attached to messages are opened up. A message attached below that is kept as it arrived,
    /// as a file attachment (<c>.eml</c>), with everything attached to it inside. Mail nests a forward or two; a
    /// mail made to nest a thousand times would otherwise take a stack frame of the mapper, and later of the writer,
    /// for every level.
    /// </summary>
    public const int MaxAttachedMessageDepth = 32;

    /// <summary>
    /// The most recipients kept as rows on a converted message. A mail with more is still converted; the overflow
    /// stays in the transport headers (which hold the full To/Cc/Bcc lists), so nothing is lost. The cap bounds the
    /// memory a single mail costs when it is written: without it a mail with a million addresses builds a million rows.
    /// </summary>
    public const int MaxRecipients = 10_000;

    /// <summary>
    /// The most attachments kept on a converted message — files, inline pictures, attached messages and the parts
    /// unpacked from a <c>winmail.dat</c>. A mail with more is still converted; the rest are left out. The cap bounds
    /// the memory a single mail costs when it is written.
    /// </summary>
    public const int MaxAttachments = 10_000;

    /// <summary>
    /// The most bytes one converted message may gain from unpacking <c>winmail.dat</c> (TNEF) parts, counted across
    /// the whole message and the messages attached below it. A <c>winmail.dat</c> nested inside <c>winmail.dat</c>
    /// otherwise re-expands the same bytes at every level; past this budget the deeper parts are left packed, so the
    /// memory a single mail costs stays bounded. Legitimate rich mail is far below it.
    /// </summary>
    public const long MaxTnefBytes = 128L * 1024 * 1024;

    // MimeKit refuses a header longer than 16 KB unless told otherwise; the To of a mail to a few hundred people
    // is longer than that. Since MimeKit 5.1 it also drops an address without a domain, such as "root" or
    // "MAILER-DAEMON" in mail from a local system; such a sender or recipient is kept, as in a mail client.
    private static readonly ParserOptions Options = CreateOptions();

    private static ParserOptions CreateOptions()
    {
        var options = ParserOptions.Default.Clone();
        options.MaxHeaderLength = 4 << 20;
        // Obsolete since MimeKit 5.1 and to go in 6.0; until then it keeps these addresses.
#pragma warning disable CS0618
        options.AllowAddressesWithoutDomain = true;
#pragma warning restore CS0618
        return options;
    }

    /// <summary>Parses an .eml byte buffer into a <see cref="MessageItem"/>.</summary>
    /// <param name="eml">Raw RFC822 message bytes.</param>
    /// <param name="receivedUtc">Override for delivery time; defaults to the message Date header.</param>
    /// <param name="sentUtc">Override for submit time; defaults to the message Date header.</param>
    /// <param name="flags">Override for message flags (defaults to read).</param>
    /// <remarks>
    /// A message without a Date header takes its times from its Received headers: it was delivered when
    /// the first one says (the last hop) and sent when the last one says (the first hop). Without those
    /// it gets the time it is read.
    /// </remarks>
    /// <exception cref="ArgumentNullException"><paramref name="eml"/> is null.</exception>
    /// <exception cref="FormatException">The bytes are no message MimeKit can read, as when they hold no headers or a header is past its size limit.</exception>
    public static MessageItem ToMessageItem(byte[] eml, DateTime? receivedUtc = null, DateTime? sentUtc = null, PstMessageFlags? flags = null) =>
        ToMessageItem(eml, receivedUtc, sentUtc, flags, fileTime: null);

    // fileTime: the time the file of the message was written, for a message that has no other.
    internal static MessageItem ToMessageItem(byte[] eml, DateTime? receivedUtc, DateTime? sentUtc, PstMessageFlags? flags, DateTime? fileTime)
    {
        if (eml == null) throw new ArgumentNullException(nameof(eml));
        using var stream = new MemoryStream(eml);
        var mime = MimeMessage.Load(Options, stream);
        return ToMessageItem(mime, receivedUtc, sentUtc, flags, depth: 0, fileTime);
    }

    /// <summary>
    /// Maps an already-parsed <see cref="MimeMessage"/> to a <see cref="MessageItem"/>. The attachments
    /// are copied, so the message can be disposed as soon as this returns.
    /// </summary>
    /// <exception cref="ArgumentNullException"><paramref name="mime"/> is null.</exception>
    public static MessageItem ToMessageItem(MimeMessage mime, DateTime? receivedUtc = null, DateTime? sentUtc = null, PstMessageFlags? flags = null)
    {
        if (mime == null) throw new ArgumentNullException(nameof(mime));
        return ToMessageItem(mime, receivedUtc, sentUtc, flags, depth: 0);
    }

    // depth: how many messages this one is attached below.
    private static MessageItem ToMessageItem(MimeMessage mime, DateTime? receivedUtc, DateTime? sentUtc, PstMessageFlags? flags, int depth, DateTime? fileTime = null, TnefBudget? budget = null)
    {
        budget ??= new TnefBudget(MaxTnefBytes);
        var msg = MapWithoutAttachments(mime, receivedUtc, sentUtc, flags, fileTime);
        AddAttachments(msg, mime, (part, inline, index) => ToAttachment(part, inline, Decode(part)), depth, budget);
        return msg;
    }

    // Adds what the message carries besides its body. A signed or encrypted message carries one
    // thing, the protected content itself; otherwise each attached file, each attached message and
    // each picture the body shows becomes an attachment, and a TNEF part ("winmail.dat") is opened
    // up into the attachments it wraps.
    private static void AddAttachments(MessageItem msg, MimeMessage mime, Func<MimePart, bool, int, AttachmentItem> mapFile, int depth, TnefBudget budget)
    {
        if (AddProtectedContent(msg, mime)) return;

        var entities = AttachmentEntities(mime);
        bool isMeeting = msg.MessageClass.StartsWith("IPM.Schedule.Meeting", StringComparison.OrdinalIgnoreCase);
        for (int i = 0; i < entities.Count; i++)
        {
            if (msg.Attachments.Count >= MaxAttachments) break;
            var (entity, inline) = entities[i];
            // The calendar of an invitation is what made the mail a meeting; it is not a file of it as well.
            if (isMeeting && entity is TextPart calendar && calendar.ContentType.IsMimeType("text", "calendar") && string.IsNullOrEmpty(calendar.FileName))
                continue;
            if (entity is MessagePart attached)
                msg.Attachments.Add(ToAttachment(attached, depth, budget));
            else if (entity is MimeKit.Tnef.TnefPart tnef)
                AddTnef(msg, tnef, depth, budget);
            else
                msg.Attachments.Add(mapFile((MimePart)entity, inline, i));
        }
    }

    // S/MIME (MS-OXOSMIME 2.1.3): Outlook keeps a signed or encrypted message as a message of a
    // class of its own with a single attachment holding the protected content, and works out the
    // signature or decrypts when the message is opened. A clear-signed message keeps its readable
    // text as the body as well, so it can be read where the signature cannot be checked.
    private static bool AddProtectedContent(MessageItem msg, MimeMessage mime)
    {
        // MimeKit 5: MultipartSigned lives in MimeKit.Cryptography; the content type tells the same.
        if (mime.Body is Multipart signed && signed.ContentType.IsMimeType("multipart", "signed"))
        {
            using var ms = new MemoryStream();
            signed.WriteTo(ms);
            msg.MessageClass = "IPM.Note.SMIME.MultipartSigned";
            msg.Attachments.Add(new AttachmentItem { FileName = "smime.p7m", Content = ms.ToArray(), MimeType = "multipart/signed" });
            return true;
        }

        if (mime.Body is MimePart body && (body.ContentType.IsMimeType("application", "pkcs7-mime") || body.ContentType.IsMimeType("application", "x-pkcs7-mime")))
        {
            msg.MessageClass = "IPM.Note.SMIME";
            msg.Attachments.Add(new AttachmentItem { FileName = body.FileName ?? "smime.p7m", Content = Decode(body), MimeType = body.ContentType.MimeType });
            return true;
        }
        return false;
    }

    // TNEF is Outlook's own wrapping of a rich message; what matters in it are the files, pictures and
    // messages it carries and, when the mail has no body of its own, the body.
    private static void AddTnef(MessageItem msg, MimeKit.Tnef.TnefPart tnef, int depth, TnefBudget budget)
    {
        // Count the winmail.dat's decoded size against the per-message budget before unpacking it. A winmail.dat
        // nested inside winmail.dat decodes the same bytes again at every level, so without a budget the memory a
        // single mail costs grows with the nesting; once the budget is spent the part is kept packed as the file it
        // arrived as, and unpacking (and the recursion into it) stops.
        byte[] rawTnef = Decode(tnef);
        if (!budget.TryTake(rawTnef.Length))
        {
            msg.Attachments.Add(ToAttachment(tnef, false, rawTnef));
            return;
        }

        MimeKit.Tnef.TnefConversionResult converted;
        try
        {
            // MimeKit 5: the TNEF message is loaded first and then converted (was TnefPart.ConvertToMessage).
            // A message attached inside comes out as a message, not as the TNEF stream it is stored as.
            using var tnefMessage = tnef.LoadTnefMessage(null, System.Threading.CancellationToken.None);
            converted = tnefMessage.ConvertToMime(new MimeKit.Tnef.TnefConversionOptions { ConvertEmbeddedMessages = false }, System.Threading.CancellationToken.None);
        }
        catch (Exception)
        {
            // Not readable as TNEF: keep the part as the file it arrived as.
            msg.Attachments.Add(ToAttachment(tnef, false, rawTnef));
            return;
        }

        using (converted)
        {
            var unwrapped = converted.Message;
            // The parts are taken as those of any other mail: files, the pictures the body shows (inline when the
            // body refers to them) and attached messages. A message attached inside is stored as TNEF of its own
            // (ConvertEmbeddedMessages is off, so MimeKit hands it back packed rather than opening every level in
            // one go); it is opened one level, as an attached message, below.
            var entities = unwrapped.Body == null ? new List<(MimeEntity Entity, bool Inline)>() : AttachmentEntities(unwrapped);
            // Nothing came out of it: keep the part as the file it arrived as, so nothing is lost.
            if (unwrapped.TextBody == null && unwrapped.HtmlBody == null && entities.Count == 0)
            {
                msg.Attachments.Add(ToAttachment(tnef, false, rawTnef));
                return;
            }

            // The pictures belong to the body they came with: they are shown inline only where that body is the one kept.
            bool bodyKept = msg.Body.Length == 0 && string.IsNullOrEmpty(msg.BodyHtml);
            if (bodyKept)
            {
                msg.Body = unwrapped.TextBody ?? string.Empty;
                msg.BodyHtml = unwrapped.HtmlBody;
            }
            foreach (var (entity, inline) in entities)
            {
                if (msg.Attachments.Count >= MaxAttachments) break;
                if (entity is MessagePart attached)
                    msg.Attachments.Add(ToAttachment(attached, depth, budget));
                else if (entity is MimeKit.Tnef.TnefPart nestedTnef)
                    msg.Attachments.Add(ToEmbeddedTnefMessage(nestedTnef, depth, budget));
                else if (entity is MimePart part)
                    msg.Attachments.Add(ToAttachment(part, inline && bodyKept, Decode(part)));
            }
        }
    }

    // A winmail.dat carried inside a winmail.dat is a message attached to this one; it becomes an attached message,
    // as it would have had it travelled as message/rfc822. Its decoded size is counted against the per-message TNEF
    // budget before it is opened, and it is opened only one level: the message attached below it is itself a winmail.dat
    // that this handles again, one level per step. Once the budget is spent, or below the attached-message depth limit,
    // it is kept packed as the file it arrived as, so nothing of it is lost and nesting cannot drive the memory a single
    // mail costs — nor the depth of the recursion — without end.
    private static AttachmentItem ToEmbeddedTnefMessage(MimeKit.Tnef.TnefPart tnef, int depth, TnefBudget budget)
    {
        byte[] rawTnef = Decode(tnef);
        if (depth >= MaxAttachedMessageDepth || !budget.TryTake(rawTnef.Length))
            return ToAttachment(tnef, false, rawTnef);

        MimeKit.Tnef.TnefConversionResult converted;
        try
        {
            using var tnefMessage = tnef.LoadTnefMessage(null, System.Threading.CancellationToken.None);
            converted = tnefMessage.ConvertToMime(new MimeKit.Tnef.TnefConversionOptions { ConvertEmbeddedMessages = false }, System.Threading.CancellationToken.None);
        }
        catch (Exception)
        {
            return ToAttachment(tnef, false, rawTnef);
        }

        using (converted)
        {
            var inner = ToMessageItem(converted.Message, null, null, null, depth + 1, budget: budget);
            string subject = inner.Subject.Trim();
            return new AttachmentItem
            {
                FileName = subject.Length > 0 ? subject : "Attached message",
                EmbeddedMessage = inner,
            };
        }
    }

    // An invitation, a cancellation or an answer to one travels as a mail with a text/calendar part.
    // Outlook shows such a mail as a meeting item when it has the class for it and the properties of
    // the appointment it is about (MS-OXOCAL 2.2.4 to 2.2.6); the mail keeps its own body, sender
    // and recipients.
    private static void MapMeeting(MessageItem msg, MimeMessage mime)
    {
        var calendar = mime.BodyParts.Concat(mime.Attachments).OfType<TextPart>()
            .FirstOrDefault(p => p.ContentType.IsMimeType("text", "calendar"));
        if (calendar == null) return;

        Pim.IcalContent content;
        try
        {
            content = Pim.IcalMapper.Parse(calendar.Text);
        }
        catch (Exception)
        {
            return; // not a calendar we can read: the mail stays an ordinary mail
        }
        if (content.Appointment == null) return;

        string? messageClass = content.Method switch
        {
            "REQUEST" => "IPM.Schedule.Meeting.Request",
            "CANCEL" => "IPM.Schedule.Meeting.Canceled",
            "REPLY" => content.ReplyResponse switch
            {
                MeetingResponse.Accepted => "IPM.Schedule.Meeting.Resp.Pos",
                MeetingResponse.Declined => "IPM.Schedule.Meeting.Resp.Neg",
                MeetingResponse.Tentative => "IPM.Schedule.Meeting.Resp.Tent",
                _ => null,
            },
            _ => null,
        };
        if (messageClass == null) return;

        var appointment = content.Appointment;
        if (content.Method == "REQUEST" && appointment.Response == MeetingResponse.None)
            appointment.Response = MeetingResponse.NotResponded;
        MessageItem item;
        try
        {
            item = appointment.ToMessageItem();
        }
        catch (Exception)
        {
            return; // a calendar that says what no appointment can hold, a start in the year 1500: an ordinary mail too
        }

        msg.MessageClass = messageClass;
        msg.Properties.AddRange(item.Properties);
        msg.NamedProperties.AddRange(item.NamedProperties);
        if (msg.Body.Length == 0 && string.IsNullOrEmpty(msg.BodyHtml)) msg.Body = appointment.Body ?? string.Empty;

        // What Outlook's meeting forms look at besides the appointment itself (MS-OXOCAL 2.2.4/2.2.5):
        // the kind of request, where it is, the version of the meeting and when it was last changed.
        const uint Where = 0x0002, IsRecurring = 0x0005, IsException = 0x000A, OwnerCriticalChange = 0x001A, AttendeeCriticalChange = 0x0001, MeetingType = 0x0026;
        const uint AppointmentSequence = 0x8201, IntendedBusyStatus = 0x8224;
        DateTime changed = msg.SubmitTimeUtc;
        msg.NamedProperties.Add(NamedProperty.Int32(PropertySets.Meeting, MeetingType, content.Method == "REQUEST" ? 1 : 0));
        msg.NamedProperties.Add(NamedProperty.Bool(PropertySets.Meeting, IsRecurring, appointment.Recurrence != null));
        msg.NamedProperties.Add(NamedProperty.Bool(PropertySets.Meeting, IsException, false));
        msg.NamedProperties.Add(NamedProperty.Time(PropertySets.Meeting, OwnerCriticalChange, changed));
        msg.NamedProperties.Add(NamedProperty.Time(PropertySets.Meeting, AttendeeCriticalChange, changed));
        if (!string.IsNullOrEmpty(appointment.Location))
            msg.NamedProperties.Add(NamedProperty.Text(PropertySets.Meeting, Where, appointment.Location!));
        msg.NamedProperties.Add(NamedProperty.Int32(PropertySets.Appointment, AppointmentSequence, 0));
        msg.NamedProperties.Add(NamedProperty.Int32(PropertySets.Appointment, IntendedBusyStatus, (int)appointment.BusyStatus));

        if (!string.IsNullOrEmpty(content.Uid))
        {
            byte[] id = GlobalObjectId.FromUid(content.Uid!);
            msg.NamedProperties.Add(NamedProperty.Numeric(PropertySets.Meeting, 0x0003, Ltp.PropertyType.Binary, id)); // PidLidGlobalObjectId
            msg.NamedProperties.Add(NamedProperty.Numeric(PropertySets.Meeting, 0x0023, Ltp.PropertyType.Binary, id)); // PidLidCleanGlobalObjectId
        }
    }

    /// <summary>
    /// Maps an .eml file to a <see cref="MessageItem"/> without loading its attachments: an attachment
    /// larger than <paramref name="streamAttachmentsOver"/> bytes is read from the file again when the
    /// message is written, so a message with a multi-gigabyte attachment costs next to no memory. Only
    /// the part of the file that holds the attachment is read then; the file is not parsed again.
    /// The file must stay in place, unchanged, until the message has been written (for an export
    /// session: until the session has completed or sealed the part holding it).
    /// </summary>
    /// <param name="path">The .eml file.</param>
    /// <param name="receivedUtc">Override for delivery time; null uses the message Date header.</param>
    /// <param name="sentUtc">Override for submit time; null uses the message Date header.</param>
    /// <param name="flags">Override for message flags; null marks the message as read.</param>
    /// <param name="streamAttachmentsOver">The decoded size in bytes above which an attachment is
    /// streamed from the file; smaller ones are stored by value. See <see cref="DefaultStreamThreshold"/>.</param>
    /// <remarks>
    /// A message without a Date header takes its times from its Received headers, as in
    /// <see cref="ToMessageItem(byte[], DateTime?, DateTime?, PstMessageFlags?)"/>, and without those from the time
    /// the file was last written.
    /// </remarks>
    /// <exception cref="ArgumentNullException"><paramref name="path"/> is null.</exception>
    /// <exception cref="FormatException">The file is no message MimeKit can read, as when it holds no headers or a header is past its size limit.</exception>
    public static MessageItem ToMessageItemFromFile(string path, DateTime? receivedUtc, DateTime? sentUtc, PstMessageFlags? flags, long streamAttachmentsOver)
    {
        if (path == null) throw new ArgumentNullException(nameof(path));
        if (streamAttachmentsOver < 0) throw new ArgumentOutOfRangeException(nameof(streamAttachmentsOver));

        // A persistent load leaves the content in the file, so nothing but the headers and the
        // text bodies is read into memory here.
        using var file = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
        using var mime = MimeMessage.Load(Options, file, MimeContentStorage.Source);
        long fileLength = file.Length;
        DateTime fileWritten = File.GetLastWriteTimeUtc(path);

        var msg = MapWithoutAttachments(mime, receivedUtc, sentUtc, flags, fileWritten);
        var budget = new TnefBudget(MaxTnefBytes);
        AddAttachments(msg, mime, (part, inline, index) =>
        {
            // Decoded, a part is never longer than as it stands in the file, so one that is short there is
            // decoded once, into memory, and not first a time more only to learn its length.
            long stored = StoredLength(part);
            if (stored >= 0 && stored <= streamAttachmentsOver)
                return ToAttachment(part, inline, Decode(part));
            long length = DecodedLength(part, stored);
            if (length <= streamAttachmentsOver)
                return ToAttachment(part, inline, Decode(part));

            var attachment = ToAttachment(part, inline, Array.Empty<byte>());
            attachment.ContentLength = length;
            if (part.Content!.Stream is MimeKit.IO.BoundedStream bounds && ReferenceEquals(bounds.BaseStream, file))
            {
                // The content was left in the file, so where it starts and ends is known: reading it later
                // takes those bytes and nothing else, however many attachments the mail has.
                long start = bounds.StartBoundary, end = bounds.EndBoundary;
                var encoding = part.Content.Encoding;
                attachment.OpenContent = () => OpenAttachmentFromFile(path, start, end, encoding, fileLength, fileWritten);
            }
            else
            {
                attachment.OpenContent = () => OpenAttachmentFromFile(path, index);
            }
            return attachment;
        }, depth: 0, budget);
        return msg;
    }

    private static MessageItem MapWithoutAttachments(MimeMessage mime, DateTime? receivedUtc, DateTime? sentUtc, PstMessageFlags? flags, DateTime? fileTime)
    {
        var (delivered, sent) = TimesOf(mime, fileTime);
        var sender = FirstMailbox(mime.From) ?? FirstMailbox(mime.Sender != null ? new InternetAddressList { mime.Sender } : null);

        var msg = new MessageItem
        {
            MessageClass = "IPM.Note",
            Subject = mime.Subject ?? string.Empty,
            Body = mime.TextBody ?? string.Empty,
            BodyHtml = mime.HtmlBody, // null when the message has no HTML part
            DeliveryTimeUtc = receivedUtc ?? delivered,
            SubmitTimeUtc = sentUtc ?? sent,
            CreationTimeUtc = receivedUtc ?? delivered,
            LastModificationTimeUtc = receivedUtc ?? delivered,
            Flags = flags ?? PstMessageFlags.Read,
            Importance = MapImportance(mime),
            Sensitivity = MapSensitivity(mime.Headers["Sensitivity"]),
            SenderName = sender == null ? string.Empty : DisplayNameOf(sender),
            SenderEmail = sender == null ? string.Empty : AddressOf(sender),
            DisplayTo = JoinNames(mime.To),
            DisplayCc = JoinNames(mime.Cc),
            DisplayBcc = JoinNames(mime.Bcc),
            InternetMessageId = string.IsNullOrEmpty(mime.MessageId) ? null : "<" + mime.MessageId + ">",
        };

        // The Keywords header (RFC 5322 3.6.5) is where mail systems put the categories.
        var keywords = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var header in mime.Headers.Where(h => h.Id == HeaderId.Keywords))
            foreach (var keyword in (header.Value ?? string.Empty).Split(','))
                if (keyword.Trim().Length > 0 && keywords.Add(keyword.Trim()))
                    msg.Categories.Add(keyword.Trim());

        // "X-Unsent: 1" is how a draft saved as an .eml file says that it has not been sent.
        msg.IsDraft = (mime.Headers["X-Unsent"] ?? string.Empty).Trim() == "1";
        if (!string.IsNullOrEmpty(mime.InReplyTo))
            msg.InReplyTo = "<" + mime.InReplyTo + ">";
        if (mime.References.Count > 0)
            msg.References = string.Join(" ", mime.References.Select(id => "<" + id + ">"));
        msg.TransportHeaders = HeaderText(mime);
        MapConversation(msg, mime, sent);
        MapMeeting(msg, mime);

        foreach (var mailbox in mime.ReplyTo.Mailboxes)
        {
            msg.ReplyTo.Add(new RecipientItem
            {
                DisplayName = DisplayNameOf(mailbox),
                EmailAddress = AddressOf(mailbox),
                AddressType = "SMTP",
            });
        }

        AddRecipients(msg, mime.To, PstRecipientType.To);
        AddRecipients(msg, mime.Cc, PstRecipientType.Cc);
        AddRecipients(msg, mime.Bcc, PstRecipientType.Bcc);
        return msg;
    }

    // Exchange and Outlook put the conversation in the Thread-Topic and Thread-Index headers. Mail
    // from elsewhere has neither, so its conversation is named after the first message it refers
    // to: every reply lists that message first in References, which puts the whole thread together.
    private static void MapConversation(MessageItem msg, MimeMessage mime, DateTime date)
    {
        string? topic = mime.Headers["Thread-Topic"];
        if (!string.IsNullOrWhiteSpace(topic))
            msg.ConversationTopic = topic!.Trim();

        string? index = mime.Headers["Thread-Index"];
        if (!string.IsNullOrWhiteSpace(index))
        {
            try
            {
                byte[] decoded = Convert.FromBase64String(index!.Trim());
                if (decoded.Length >= Conversation.IndexHeaderSize)
                {
                    msg.ConversationIndex = decoded;
                    return;
                }
            }
            catch (FormatException)
            {
                // Not a conversation index; fall back to the references below.
            }
        }

        string? first = mime.References.Count > 0 ? mime.References[0] : mime.MessageId;
        if (!string.IsNullOrEmpty(first))
            msg.ConversationIndex = Conversation.CreateIndex(date, Conversation.IdFromText(first!));
    }

    // The headers of the message as they are in the file, which is what Outlook shows as the
    // internet headers of a message.
    private static string HeaderText(MimeMessage mime)
    {
        using var ms = new MemoryStream();
        mime.Headers.WriteTo(ms);
        return Encoding.UTF8.GetString(ms.ToArray()).TrimEnd('\r', '\n');
    }

    // The parts stored as attachments, in a fixed order so a part can be found again by its index
    // when a streamed attachment is read back from the file.
    private static List<(MimeEntity Entity, bool Inline)> AttachmentEntities(MimeMessage mime)
    {
        var result = new List<(MimeEntity, bool)>();
        var seen = new HashSet<MimeEntity>();
        HashSet<string>? shown = null;
        // A part is a picture of the body when the HTML body refers to it by its Content-ID (cid:, RFC 2392), whatever its
        // disposition says: a part with a Content-ID that nothing refers to is a file, which only the list of attachments
        // would show.
        bool Shown(MimeEntity entity)
        {
            string? id = entity.ContentId;
            if (string.IsNullOrWhiteSpace(id)) return false;
            shown ??= ReferencedContentIds(mime.HtmlBody);
            return shown.Contains(id!.Trim().Trim('<', '>'));
        }

        foreach (var entity in mime.Attachments)
        {
            if (!(entity is MimePart) && !(entity is MessagePart)) continue;
            seen.Add(entity);
            result.Add((entity, entity is MimePart && Shown(entity)));
        }

        // What is left are the parts without an attachment disposition. Of those only the text that is the body
        // is no attachment: everything else is something the sender put into the mail, and is kept.
        string? text = null, html = null;
        bool bodiesRead = false;
        HashSet<MimeEntity>? alternatives = null;
        foreach (var entity in mime.BodyParts)
        {
            if (seen.Contains(entity)) continue;

            // An attached message without an attachment disposition, e.g. a forwarded message.
            if (entity is MessagePart)
            {
                result.Add((entity, false));
                continue;
            }

            if (!(entity is MimePart part)) continue;
            if (part is TextPart textPart)
            {
                // Text is the body when it is the text the body was taken from, or another form of it: the
                // parts of a multipart/alternative say the same thing in several ways. Any other text is
                // something the sender, or a mailing list on the way, added to the mail: a second text after
                // a file, the footer of a list. Outlook shows such text as a file next to the mail, and so
                // it is kept that way. Text with nothing in it is not kept.
                if (!bodiesRead)
                {
                    text = mime.TextBody;
                    html = mime.HtmlBody;
                    bodiesRead = true;
                }
                string content = textPart.Text;
                if (content == text || content == html) continue;
                if (string.IsNullOrEmpty(part.FileName))
                {
                    if (string.IsNullOrWhiteSpace(content)) continue;
                    alternatives ??= TextInAlternatives(mime);
                    if (alternatives.Contains(entity)) continue;
                }
                result.Add((entity, false));
                continue;
            }

            // A file: a scan sent without a disposition, a photo a phone marked as inline, the encrypted part of
            // a PGP mail. One the HTML body refers to by its Content-ID is a picture of the body; any other is
            // listed, since nothing else would show it.
            result.Add((entity, Shown(part)));
        }
        return result;
    }

    // The Content-IDs an HTML body refers to with cid: URLs, as they are written in a Content-ID header: without the
    // angle brackets and without the URL encoding a cid: URL is written in (RFC 2392).
    private static HashSet<string> ReferencedContentIds(string? html)
    {
        var ids = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        if (string.IsNullOrEmpty(html)) return ids;
        foreach (System.Text.RegularExpressions.Match match in CidReference.Matches(html!))
        {
            string id = System.Net.WebUtility.HtmlDecode(match.Groups[1].Value);
            id = Uri.UnescapeDataString(id).Trim().Trim('<', '>');
            if (id.Length > 0) ids.Add(id);
        }
        return ids;
    }

    private static readonly System.Text.RegularExpressions.Regex CidReference = new(
        @"\bcid:([^\s""'<>)]+)",
        System.Text.RegularExpressions.RegexOptions.IgnoreCase | System.Text.RegularExpressions.RegexOptions.CultureInvariant,
        TimeSpan.FromSeconds(5));

    // The text parts that are one of several forms of the same text.
    private static HashSet<MimeEntity> TextInAlternatives(MimeMessage mime)
    {
        var found = new HashSet<MimeEntity>();
        var pending = new Stack<(MimeEntity Entity, bool InAlternative)>();
        if (mime.Body != null) pending.Push((mime.Body, false));
        while (pending.Count > 0)
        {
            var (entity, inAlternative) = pending.Pop();
            if (entity is Multipart multipart)
            {
                bool alternative = inAlternative || multipart.ContentType.IsMimeType("multipart", "alternative");
                foreach (var child in multipart) pending.Push((child, alternative));
            }
            else if (inAlternative && entity is TextPart)
            {
                found.Add(entity);
            }
        }
        return found;
    }

    // A part that comes without a name is given one that says what it is, so it opens as what it is.
    private static string NameOf(MimePart part, bool inline)
    {
        string? name = part.FileName ?? part.ContentType?.Name;
        if (!string.IsNullOrEmpty(name)) return name!;
        if (part is TextPart text)
            return text.IsHtml ? "text.htm" : text.ContentType.IsMimeType("text", "calendar") ? "calendar.ics" : "text.txt";
        return inline ? "inline" : "attachment";
    }

    private static AttachmentItem ToAttachment(MimePart part, bool inline, byte[] content)
    {
        return new AttachmentItem
        {
            FileName = NameOf(part, inline),
            Content = content,
            MimeType = part.ContentType?.MimeType,
            ContentId = part.ContentId,
            IsInline = inline,
        };
    }

    // An attached message becomes a message inside the attachment, which Outlook opens as one.
    // Below MaxAttachedMessageDepth it stays the file it is, so nothing of it is lost and nothing recurses.
    private static AttachmentItem ToAttachment(MessagePart attached, int depth, TnefBudget budget)
    {
        if (attached.Message != null && depth >= MaxAttachedMessageDepth)
        {
            using var ms = new MemoryStream();
            attached.Message.WriteTo(ms);
            string subject = (attached.Message.Subject ?? string.Empty).Trim();
            return new AttachmentItem
            {
                FileName = (subject.Length > 0 ? subject : "Attached message") + ".eml",
                Content = ms.ToArray(),
                MimeType = "message/rfc822",
            };
        }

        var inner = attached.Message != null ? ToMessageItem(attached.Message, null, null, null, depth + 1, budget: budget) : new MessageItem();
        return new AttachmentItem
        {
            FileName = inner.Subject.Trim().Length > 0 ? inner.Subject.Trim() : "Attached message",
            EmbeddedMessage = inner,
        };
    }

    private static byte[] Decode(MimePart part)
    {
        if (part.Content == null) return Array.Empty<byte>();
        using var ms = new MemoryStream();
        part.Content.DecodeTo(ms);
        return ms.ToArray();
    }

    // The length of a part as it stands in the message, or -1 when that is not known without reading it.
    private static long StoredLength(MimePart part) =>
        part.Content == null ? 0 : part.Content.Stream is { CanSeek: true } stream ? stream.Length : -1;

    // Content in 7bit, 8bit or binary is decoded as it stands; anything else has to be decoded to be measured.
    private static long DecodedLength(MimePart part, long stored)
    {
        if (part.Content == null) return 0;
        if (stored >= 0 && part.Content.Encoding is ContentEncoding.SevenBit or ContentEncoding.EightBit or ContentEncoding.Binary)
            return stored;
        using var counter = new CountingStream();
        part.Content.DecodeTo(counter);
        return counter.Length;
    }

    // The times of a message: its Date header. Without one the Received headers tell, which each hop puts on
    // top: the first says when it was delivered, the last when it left its sender. Then the time of its file,
    // and only then the time it is read.
    private static (DateTime Delivered, DateTime Sent) TimesOf(MimeMessage mime, DateTime? fileTime)
    {
        if (mime.Date != default) return (mime.Date.UtcDateTime, mime.Date.UtcDateTime);
        DateTime? first = null, last = null;
        foreach (var header in mime.Headers)
        {
            if (header.Id != HeaderId.Received) continue;
            int semicolon = header.Value.LastIndexOf(';');
            if (semicolon < 0 || !MimeKit.Utils.DateUtils.TryParse(header.Value.Substring(semicolon + 1).Trim(), out DateTimeOffset date)) continue;
            first ??= date.UtcDateTime;
            last = date.UtcDateTime;
        }
        if (first.HasValue) return (first.Value, last!.Value);
        DateTime fallback = fileTime ?? DateTime.UtcNow;
        return (fallback, fallback);
    }

    // Returns the decoded content of the attachment that lies between two positions of the file; the returned
    // stream owns the file and closes it when disposed.
    private static Stream OpenAttachmentFromFile(string path, long start, long end, ContentEncoding encoding, long fileLength, DateTime fileWritten)
    {
        var file = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
        MimeContent? content = null;
        try
        {
            // The positions are those of the file as it was read. They mean nothing in another one.
            if (file.Length != fileLength || File.GetLastWriteTimeUtc(path) != fileWritten)
                throw new InvalidDataException($"The file '{path}' changed after it was added: its attachments can no longer be read from it.");

            content = new MimeContent(new MimeKit.IO.BoundedStream(file, start, end, true), encoding);
            return new OwningStream(content.Open(), content, file);
        }
        catch
        {
            content?.Dispose();
            file.Dispose();
            throw;
        }
    }

    // For content that is not a stretch of the file: parses the file again and returns the decoded content of one
    // attachment; the returned stream owns the parsed message and the file, and releases both when disposed.
    private static Stream OpenAttachmentFromFile(string path, int index)
    {
        var file = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
        MimeMessage? mime = null;
        try
        {
            mime = MimeMessage.Load(Options, file, MimeContentStorage.Source);
            var entities = AttachmentEntities(mime);
            if (index >= entities.Count || !(entities[index].Entity is MimePart part) || part.Content == null)
                throw new InvalidDataException($"The file '{path}' changed after it was added: attachment {index} is no longer there.");

            return new OwningStream(part.Content.Open(), mime, file);
        }
        catch
        {
            mime?.Dispose();
            file.Dispose();
            throw;
        }
    }

    private static PstImportance MapImportance(MimeMessage mime)
    {
        if (mime.Importance == MessageImportance.High) return PstImportance.High;
        if (mime.Importance == MessageImportance.Low) return PstImportance.Low;

        // No Importance header: fall back to the older ways of saying the same thing.
        if (mime.XPriority == XMessagePriority.Highest || mime.XPriority == XMessagePriority.High || mime.Priority == MessagePriority.Urgent)
            return PstImportance.High;
        if (mime.XPriority == XMessagePriority.Lowest || mime.XPriority == XMessagePriority.Low || mime.Priority == MessagePriority.NonUrgent)
            return PstImportance.Low;
        return PstImportance.Normal;
    }

    private static PstSensitivity MapSensitivity(string? header)
    {
        switch ((header ?? string.Empty).Trim().ToLowerInvariant())
        {
            case "personal": return PstSensitivity.Personal;
            case "private": return PstSensitivity.Private;
            case "company-confidential": return PstSensitivity.Confidential;
            default: return PstSensitivity.Normal;
        }
    }

    private static void AddRecipients(MessageItem msg, InternetAddressList list, PstRecipientType recipientType)
    {
        if (list == null) return;
        foreach (var mailbox in list.Mailboxes)
        {
            if (msg.Recipients.Count >= MaxRecipients) break; // the rest stay in the transport headers
            msg.Recipients.Add(new RecipientItem
            {
                DisplayName = DisplayNameOf(mailbox),
                EmailAddress = AddressOf(mailbox),
                AddressType = "SMTP",
                RecipientType = recipientType,
            });
        }
    }

    private static MailboxAddress? FirstMailbox(InternetAddressList? list) =>
        list?.Mailboxes.FirstOrDefault();

    private static string JoinNames(InternetAddressList list)
    {
        if (list == null) return string.Empty;
        var names = list.Mailboxes.Select(DisplayNameOf);
        return string.Join("; ", names);
    }

    /// <summary>
    /// The text of a mailbox that is only a quoted string, such as <c>"me@example.com"</c>,
    /// or null for any other mailbox. Exchange writes a recipient that was typed and never
    /// resolved this way, and the parser returns it as the address with the quotes kept.
    /// </summary>
    private static string? QuotedText(MailboxAddress mailbox)
    {
        var address = mailbox.Address;
        if (address == null || address.Length < 2 || address[0] != '"' || address[address.Length - 1] != '"')
            return null;

        var text = new StringBuilder(address.Length);
        for (int i = 1; i < address.Length - 1; i++)
        {
            // A backslash quotes the character after it
            if (address[i] == '\\' && i + 1 < address.Length - 1) i++;
            else if (address[i] == '"') return null; // more than one quoted string: a real address with a quoted local part
            text.Append(address[i]);
        }

        return text.ToString().Trim();
    }

    /// <summary>The name a mailbox is shown with: its name, or its address when it has no name.</summary>
    private static string DisplayNameOf(MailboxAddress mailbox)
    {
        if (!string.IsNullOrEmpty(mailbox.Name)) return mailbox.Name;
        return QuotedText(mailbox) ?? mailbox.Address ?? string.Empty;
    }

    /// <summary>The e-mail address of a mailbox, which is empty when it only has a name.</summary>
    private static string AddressOf(MailboxAddress mailbox)
    {
        var quoted = QuotedText(mailbox);
        if (quoted == null) return mailbox.Address ?? string.Empty;

        // The quoted text is the address when it looks like one, and otherwise only a name
        int at = quoted.IndexOf('@');
        bool isAddress = at > 0 && at == quoted.LastIndexOf('@') && at < quoted.Length - 1 && !quoted.Any(char.IsWhiteSpace);
        return isAddress ? quoted : string.Empty;
    }

    /// <summary>A write-only stream that counts the bytes written to it and keeps none of them.</summary>
    private sealed class CountingStream : Stream
    {
        private long _length;
        public override bool CanRead => false;
        public override bool CanSeek => false;
        public override bool CanWrite => true;
        public override long Length => _length;
        public override long Position { get => _length; set => throw new NotSupportedException(); }
        public override void Flush() { }
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => _length += count;
    }

    /// <summary>A read-only stream that also disposes the objects its content is read from.</summary>
    private sealed class OwningStream : Stream
    {
        private readonly Stream _inner;
        private readonly IDisposable[] _owned;

        public OwningStream(Stream inner, params IDisposable[] owned)
        {
            _inner = inner;
            _owned = owned;
        }

        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override void Flush() { }
        public override int Read(byte[] buffer, int offset, int count) => _inner.Read(buffer, offset, count);
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                _inner.Dispose();
                foreach (var owned in _owned) owned.Dispose();
            }
            base.Dispose(disposing);
        }
    }

    // Caps the bytes one converted message may gain from unpacking winmail.dat parts (TNEF), counted across the
    // whole message tree so nested winmail.dat cannot re-expand the same bytes without end. Not thread-safe: a
    // conversion runs on one thread.
    private sealed class TnefBudget
    {
        private long _remaining;

        public TnefBudget(long bytes) => _remaining = bytes;

        // Takes `count` bytes if that many are left, and says so; takes nothing and says no if they would not fit.
        public bool TryTake(long count)
        {
            if (count < 0 || count > _remaining) return false;
            _remaining -= count;
            return true;
        }
    }
}

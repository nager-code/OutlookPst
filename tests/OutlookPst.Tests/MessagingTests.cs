using System.Buffers.Binary;
using System.Security.Cryptography;
using System.Text;
using OutlookPst.Foundation;
using OutlookPst.Ltp;
using OutlookPst.Messaging;
using OutlookPst.Tests.Support;

namespace OutlookPst.Tests;

/// <summary>The messaging API (store, folders, messages, recipients, attachments, bodies) on files OutlookPst wrote.</summary>
public sealed class MessagingTests : IDisposable
{
    private readonly TempDirectory _dir = new();

    public void Dispose() => _dir.Dispose();

    [Fact]
    public void The_store_gives_its_folders_and_their_roles()
    {
        using var pst = PstFile.Open(Mixed());
        var store = pst.Store;
        Assert.Same(store, pst.Store);
        Assert.Equal("Personal Folders", store.DisplayName);

        var top = Assert.IsType<PstFolder>(store.IpmSubtree);
        Assert.Equal("Top of Personal Folders", top.Name);
        Assert.Equal(store.RootFolder.Nid, top.Parent?.Nid);
        Assert.Null(store.RootFolder.Parent);
        Assert.Subset(top.GetFolders().Select(f => f.Name).ToHashSet(), new HashSet<string>(["Inbox", "Archive", "Sent Items", "Contacts", "Calendar", "Deleted Items"]));
        Assert.Same(top.GetFolders(), top.GetFolders());

        var inbox = Folder(store, "Inbox");
        Assert.Equal(SpecialFolder.Inbox, inbox.SpecialFolder);
        Assert.Equal(inbox.Nid, store.GetSpecialFolder(SpecialFolder.Inbox)?.Nid);
        Assert.Equal("Sent Items", store.GetSpecialFolder(SpecialFolder.SentItems)?.Name);
        Assert.Equal("Deleted Items", store.GetSpecialFolder(SpecialFolder.DeletedItems)?.Name);
        Assert.Null(store.GetSpecialFolder(SpecialFolder.Journal));
        Assert.Null(Folder(store, "Archive").SpecialFolder);

        Assert.Equal(2, inbox.ContentCount);
        Assert.Equal(1, inbox.UnreadCount);
        Assert.True(inbox.HasSubfolders);
        Assert.False(inbox.IsHidden);
        Assert.False(inbox.IsSearchFolder);
        Assert.Equal("IPF.Contact", Folder(store, "Contacts").ContainerClass);
        Assert.Equal("IPF.Appointment", Folder(store, "Calendar").ContainerClass);
        Assert.Equal(top.Nid, inbox.Parent?.Nid);

        var projects = Folder(store, "Inbox/Projects");
        Assert.Equal(inbox.Nid, projects.Parent?.Nid);
        Assert.Equal("Projects", store.GetFolder(projects.Nid).Name);
        Assert.Equal(inbox.Nid, store.GetFolder(projects.Nid).Parent?.Nid);

        // What the file does not have.
        Assert.False(store.TryGetFolder(new Nid(NidType.NormalFolder, 0x7FFF), out _));
        Assert.Throws<KeyNotFoundException>(() => store.GetFolder(new Nid(NidType.NormalFolder, 0x7FFF)));
        Assert.Throws<KeyNotFoundException>(() => store.GetFolder(Nid.MessageStore));
        Assert.Throws<KeyNotFoundException>(() => store.GetMessage(inbox.Nid));
    }

    [Fact]
    public void An_entry_ID_of_the_store_gives_the_node_it_refers_to()
    {
        using var pst = PstFile.Open(Mixed());
        var store = pst.Store;
        var entryId = store.Properties.Get(PropertyTags.IpmSubTreeEntryId).GetBinary();
        Assert.True(store.TryGetNid(entryId, out var nid));
        Assert.Equal(store.IpmSubtree?.Nid, nid);

        // An entry ID of another store, or of another form.
        var other = (byte[])entryId.Clone();
        other[5] ^= 0xFF;
        Assert.False(store.TryGetNid(other, out _));
        Assert.False(store.TryGetNid(entryId.AsSpan(0, 20), out _));
    }

    [Fact]
    public void The_contents_table_gives_a_summary_of_each_message()
    {
        using var pst = PstFile.Open(Mixed());
        var inbox = Folder(pst.Store, "Inbox");
        var summaries = inbox.EnumerateMessages().OrderBy(s => s.Subject).ToList();
        Assert.Equal(["Invoice März", "Newsletter"], summaries.Select(s => s.Subject));

        var invoice = summaries[0];
        Assert.Same(inbox, invoice.Folder);
        Assert.Equal(NidType.NormalMessage, invoice.Nid.Type);
        Assert.Equal("IPM.Note", invoice.MessageClass);
        Assert.Equal("Alice", invoice.SenderName);
        Assert.Equal("Erica", invoice.DisplayTo);
        Assert.Equal(SampleStores.March, invoice.ReceivedTime);
        Assert.False(invoice.IsRead);
        Assert.True(invoice.HasAttachments);
        Assert.Equal(PstImportance.Normal, invoice.Importance);
        Assert.Equal(PstSensitivity.Normal, invoice.Sensitivity);
        Assert.True(invoice.Size > 100_000);
        Assert.True(summaries[1].IsRead);
        Assert.False(summaries[1].HasAttachments);

        // The summary and the message agree.
        var message = invoice.Open();
        Assert.Equal(invoice.Nid, message.Nid);
        Assert.Equal(invoice.Subject, message.Subject);
        Assert.Equal(invoice.Size, message.Size);
        Assert.Equal(invoice.Flags, message.Flags);
        Assert.Equal(message.Nid, pst.Store.GetMessage(invoice.Nid).Nid);

        Assert.Empty(inbox.EnumerateAssociatedMessages());
    }

    [Theory]
    [InlineData("Figures", "Figures")]
    [InlineData("  Figures ", "Figures ")]
    [InlineData("RE: Figures", "Figures")]
    [InlineData(" AW:WG:  Fwd: Figures", "Figures")]
    [InlineData("RE:", "")]
    [InlineData("Note: read this", "Note: read this")]
    [InlineData("R2: Figures", "R2: Figures")]
    [InlineData(": Figures", ": Figures")]
    [InlineData("RE : Figures", "RE : Figures")]
    [InlineData(null, "")]
    public void The_topic_of_a_conversation_is_the_subject_without_its_prefixes(string? subject, string topic)
    {
        Assert.Equal(topic, Conversation.StripSubjectPrefixes(subject!));
    }

    [Fact]
    public void A_subject_of_nothing_but_prefixes_is_read_once()
    {
        // Each prefix removed used to copy the rest of the subject: 200,000 of them copied 80 GB.
        string subject = string.Concat(Enumerable.Repeat("RE: ", 200_000)) + "Figures";

        long before = GC.GetAllocatedBytesForCurrentThread();
        string topic = Conversation.StripSubjectPrefixes(subject);
        long allocated = GC.GetAllocatedBytesForCurrentThread() - before;

        Assert.Equal("Figures", topic);
        Assert.True(allocated < 64 * 1024, $"allocated {allocated} bytes");
    }

    [Fact]
    public void A_mail_reads_back_with_what_it_was_written_with()
    {
        var path = _dir.File("mail.pst");
        var index = Conversation.CreateIndex(new DateTime(2026, 1, 2, 3, 4, 5, DateTimeKind.Utc), Conversation.IdFromText("Figures"));
        Pst.Write(path, top =>
        {
            var mail = SampleStores.Mail("Quarterly figures", read: false);
            mail.Body = "Figures attached.";
            mail.DisplayTo = "Erica; Bob";
            mail.DisplayCc = "Carol";
            mail.DisplayBcc = "Dave";
            mail.Recipients.Add(new RecipientItem { DisplayName = "Erica", EmailAddress = "erica@example.com", RecipientType = PropertyTags.RecipTypeTo });
            mail.Recipients.Add(new RecipientItem { DisplayName = "Bob", EmailAddress = "/O=EXAMPLE/OU=SITE/CN=RECIPIENTS/CN=BOB", AddressType = "EX", RecipientType = PropertyTags.RecipTypeTo });
            mail.Recipients.Add(new RecipientItem { DisplayName = "Carol", EmailAddress = "carol@example.com", RecipientType = PropertyTags.RecipTypeCc });
            mail.Recipients.Add(new RecipientItem { DisplayName = "Dave", EmailAddress = "dave@example.com", RecipientType = PropertyTags.RecipTypeBcc });
            mail.ReplyTo.Add(new RecipientItem { DisplayName = "Team", EmailAddress = "team@example.com" });
            mail.ReplyTo.Add(new RecipientItem { DisplayName = "Größe", EmailAddress = "groesse@example.com" });
            mail.Categories.AddRange(["Red category", "Finance"]);
            mail.InternetMessageId = "<figures@example.com>";
            mail.InReplyTo = "<question@example.com>";
            mail.References = "<start@example.com> <question@example.com>";
            mail.TransportHeaders = "Received: from example.com\r\nSubject: Quarterly figures\r\n";
            mail.ConversationTopic = "Figures";
            mail.ConversationIndex = index;
            mail.Importance = PropertyTags.ImportanceHigh;
            mail.Sensitivity = PropertyTags.SensitivityPrivate;
            mail.FollowUpFlag = FollowUpFlag.Flagged;
            mail.IsDraft = true;
            mail.IsFromMe = true;
            mail.SubmitTimeUtc = SampleStores.March.AddMinutes(-5);
            mail.CreationTimeUtc = SampleStores.March.AddMinutes(-10);
            mail.LastModificationTimeUtc = SampleStores.March.AddMinutes(1);
            top.AddFolder("Inbox").AddMessage(mail);
        });

        using var pst = PstFile.Open(path);
        var message = Folder(pst.Store, "Inbox").EnumerateMessages().Single().Open();
        Assert.False(message.IsAttached);
        Assert.Equal("IPM.Note", message.MessageClass);
        Assert.Equal("Quarterly figures", message.Subject);
        Assert.Equal("Figures attached.", message.GetBodyText());
        Assert.Null(message.GetBodyHtml());
        Assert.Null(message.GetBodyRtf());
        Assert.Equal(PstBodyFormat.PlainText, message.BodyFormat);

        var from = Assert.IsType<PstAddress>(message.From);
        Assert.Equal(("Alice", "alice@example.com", "SMTP", "alice@example.com"), (from.DisplayName, from.EmailAddress, from.AddressType, from.SmtpAddress));
        Assert.Equal("Alice <alice@example.com>", from.ToString());
        Assert.Equal("alice@example.com", message.Sender?.SmtpAddress);
        Assert.Equal(("Erica; Bob", "Carol", "Dave"), (message.DisplayTo, message.DisplayCc, message.DisplayBcc));

        var recipients = message.GetRecipients();
        Assert.Equal(["Erica", "Bob", "Carol", "Dave"], recipients.Select(r => r.DisplayName));
        Assert.Equal([PstRecipientType.To, PstRecipientType.To, PstRecipientType.Cc, PstRecipientType.Bcc], recipients.Select(r => r.Type));
        Assert.Equal("erica@example.com", recipients[0].SmtpAddress);
        Assert.Equal(("EX", "/O=EXAMPLE/OU=SITE/CN=RECIPIENTS/CN=BOB"), (recipients[1].AddressType, recipients[1].EmailAddress));
        Assert.Null(recipients[1].SmtpAddress);
        Assert.Same(recipients, message.GetRecipients());

        var replyTo = message.GetReplyTo();
        Assert.Equal(["Team <team@example.com>", "Größe <groesse@example.com>"], replyTo.Select(a => a.ToString()));
        Assert.All(replyTo, a => Assert.Equal("SMTP", a.AddressType));

        Assert.Equal(["Red category", "Finance"], message.Categories);
        Assert.Equal("<figures@example.com>", message.InternetMessageId);
        Assert.Equal("<question@example.com>", message.InReplyTo);
        Assert.Equal("<start@example.com> <question@example.com>", message.References);
        Assert.Equal("Received: from example.com\r\nSubject: Quarterly figures\r\n", message.TransportHeaders);
        Assert.Equal("Figures", message.ConversationTopic);
        Assert.Equal(index, message.ConversationIndex);
        Assert.Equal(PstImportance.High, message.Importance);
        Assert.Equal(PstSensitivity.Private, message.Sensitivity);
        Assert.Equal(FollowUpFlag.Flagged, message.FollowUpFlag);
        Assert.True(message.IsDraft);
        Assert.False(message.IsRead);
        Assert.Equal(PstMessageFlags.Unsent | PstMessageFlags.FromMe, message.Flags & (PstMessageFlags.Unsent | PstMessageFlags.FromMe));
        Assert.Equal(SampleStores.March, message.ReceivedTime);
        Assert.Equal(SampleStores.March.AddMinutes(-5), message.SentTime);
        Assert.Equal(SampleStores.March.AddMinutes(-10), message.CreationTime);
        Assert.Equal(SampleStores.March.AddMinutes(1), message.LastModificationTime);
        Assert.False(message.HasAttachments);
        Assert.Empty(message.GetAttachments());
    }

    [Fact]
    public void Html_and_rtf_bodies_read_back()
    {
        var path = _dir.File("bodies.pst");
        var fromHtml = Encoding.ASCII.GetBytes(@"{\rtf1\ansi\ansicpg1252\fromhtml1 \deff0{\fonttbl{\f0 Arial;}}{\*\htmltag <p>}Hi{\*\htmltag </p>}}");
        var fromText = Encoding.ASCII.GetBytes(@"{\rtf1\ansi\ansicpg1252\fromtext \deff0{\fonttbl{\f0 Arial;}}Line\par Next}");
        Pst.Write(path, top =>
        {
            var inbox = top.AddFolder("Inbox");
            var html = SampleStores.Mail("HTML", read: true);
            html.BodyHtml = "<html><body><p>Grüße aus Köln</p></body></html>";
            inbox.AddMessage(html);

            var rtf = SampleStores.Mail("RTF", read: true);
            rtf.Body = string.Empty;
            rtf.Properties.Add(Property.Binary(0x1009, RtfTests.SimpleExample));
            rtf.Properties.Add(Property.Int32(PropertyTags.NativeBody, 2));
            inbox.AddMessage(rtf);

            var encapsulatedHtml = SampleStores.Mail("RTF with HTML", read: true);
            encapsulatedHtml.Properties.Add(Property.Binary(0x1009, RtfTests.Uncompressed(fromHtml, padding: 0)));
            inbox.AddMessage(encapsulatedHtml);

            var encapsulatedText = SampleStores.Mail("RTF with text", read: true);
            encapsulatedText.Body = string.Empty;
            encapsulatedText.Properties.Add(Property.Binary(0x1009, RtfTests.Uncompressed(fromText, padding: 3)));
            inbox.AddMessage(encapsulatedText);

            // An HTML body in the code page the message names for it, and 8-bit strings in the one it names for them.
            var cyrillic = SampleStores.Mail("Cyrillic", read: true);
            var windows1251 = CodePagesEncodingProvider.Instance.GetEncoding(1251)!;
            cyrillic.Properties.Add(new Property(PropertyTags.Html, PropertyType.Binary, windows1251.GetBytes("<p>Привет</p>")));
            cyrillic.Properties.Add(Property.Int32(PropertyTags.InternetCodepage, 1251));
            cyrillic.Properties.Add(Property.Int32(0x3FFD, 1251));
            cyrillic.Properties.Add(new Property(PropertyTags.TransportMessageHeaders, PropertyType.String8, [.. windows1251.GetBytes("Тема: тест"), 0]));
            inbox.AddMessage(cyrillic);

            var damaged = SampleStores.Mail("Damaged RTF", read: true);
            var broken = (byte[])RtfTests.SimpleExample.Clone();
            broken[30] ^= 0x10;
            damaged.Properties.Add(Property.Binary(0x1009, broken));
            inbox.AddMessage(damaged);
        });

        using (var pst = PstFile.Open(path))
        {
            var inbox = Folder(pst.Store, "Inbox");
            PstMessage Open(string subject) => inbox.EnumerateMessages().Single(s => s.Subject == subject).Open();

            var html = Open("HTML");
            Assert.Equal(PstBodyFormat.Html, html.BodyFormat);
            Assert.Equal("<html><body><p>Grüße aus Köln</p></body></html>", html.GetBodyHtml());

            var rtf = Open("RTF");
            Assert.Equal(PstBodyFormat.Rtf, rtf.BodyFormat);
            Assert.Equal("{\\rtf1\\ansi\\ansicpg1252\\pard hello world}\r\n", rtf.GetBodyRtf());
            Assert.Null(rtf.GetBodyHtml());
            Assert.Equal(string.Empty, rtf.GetBodyText());

            var encapsulatedHtml = Open("RTF with HTML");
            Assert.Equal("<p>Hi</p>", encapsulatedHtml.GetBodyHtml());
            Assert.Equal("RTF with HTML", encapsulatedHtml.GetBodyText());

            var encapsulatedText = Open("RTF with text");
            Assert.Equal("Line\r\nNext", encapsulatedText.GetBodyText());
            Assert.Null(encapsulatedText.GetBodyHtml());

            var cyrillic = Open("Cyrillic");
            Assert.Equal("<p>Привет</p>", cyrillic.GetBodyHtml());
            Assert.Equal("Тема: тест", cyrillic.TransportHeaders);

            var damaged = Open("Damaged RTF");
            Assert.Throws<PstFormatException>(() => damaged.GetBodyRtf());
            Assert.Equal("Damaged RTF", damaged.GetBodyText());
        }

        // Without checksums, what is left of the damaged RTF is read.
        using (var pst = PstFile.Open(path, new PstReadOptions { VerifyChecksums = false }))
        {
            var damaged = Folder(pst.Store, "Inbox").EnumerateMessages().Single(s => s.Subject == "Damaged RTF").Open();
            Assert.StartsWith("{\\rtf1", damaged.GetBodyRtf());
        }
    }

    [Fact]
    public void Attachments_and_an_attached_mail_read_back()
    {
        var path = _dir.File("attachments.pst");
        SampleStores.WriteMixed(path);
        using var pst = PstFile.Open(path);
        var store = pst.Store;

        var invoice = Folder(store, "Inbox").EnumerateMessages().Single(s => s.Subject == "Invoice März").Open();
        Assert.True(invoice.HasAttachments);
        var attachments = invoice.GetAttachments();
        Assert.Same(attachments, invoice.GetAttachments());
        Assert.Equal(["invoice.pdf", "empty.txt"], attachments.Select(a => a.FileName));

        var pdf = attachments[0];
        Assert.Equal(PstAttachMethod.ByValue, pdf.Method);
        Assert.False(pdf.IsMessage);
        Assert.Equal("application/pdf", pdf.MimeType);
        Assert.Equal(100_000, pdf.ContentLength);
        Assert.True(pdf.Size >= 100_000);
        Assert.Equal(SampleStores.Bytes(100_000, seed: 1), pdf.GetContent());
        using (var stream = pdf.OpenRead())
            Assert.Equal(SampleStores.Bytes(100_000, seed: 1), ReadAll(stream));
        Assert.False(pdf.IsHidden);
        Assert.False(pdf.IsRenderedInBody);
        Assert.Null(pdf.ContentId);
        Assert.Throws<InvalidOperationException>(() => pdf.OpenMessage());

        Assert.Equal(0, attachments[1].ContentLength);
        Assert.Empty(attachments[1].GetContent());

        var forward = Folder(store, "Inbox/Projects").EnumerateMessages().Single().Open();
        var attached = Assert.Single(forward.GetAttachments());
        Assert.True(attached.IsMessage);
        Assert.Equal(PstAttachMethod.EmbeddedMessage, attached.Method);
        Assert.Throws<InvalidOperationException>(() => attached.GetContent());
        Assert.Throws<InvalidOperationException>(() => attached.OpenRead());
        Assert.Equal(0, attached.ContentLength); // as documented: a list of attachments with their lengths needs no check

        var inner = attached.OpenMessage();
        Assert.True(inner.IsAttached);
        Assert.Equal("Original question", inner.Subject);
        Assert.Equal("Alice", inner.From?.DisplayName);
        var notes = Assert.Single(inner.GetAttachments());
        Assert.Equal("notes.txt", notes.FileName);
        Assert.Equal("inner"u8.ToArray(), notes.GetContent());
    }

    [Fact]
    public void Attached_messages_are_read_to_a_depth_that_a_message_attached_in_itself_reaches()
    {
        // A damaged file can attach a message in itself: each one opened is the one it was opened from.
        var path = _dir.File("attached.pst");
        using (var session = Pst.Create(path))
        {
            session.AddMessage("Inbox", StoreWriterTests.Nested(2), "IPF.Note");
            Assert.Empty(session.Complete().Failures);
        }

        using var pst = PstFile.Open(path);
        var outer = Assert.Single(Folder(pst.Store, "Inbox").EnumerateMessages()).Open();
        var deep = new PstMessage(pst.Store, outer.Node, attachedDepth: 99);
        var deepest = Assert.Single(deep.GetAttachments()).OpenMessage();
        Assert.Equal("Level 1", deepest.Subject);
        var ex = Assert.Throws<PstFormatException>(() => Assert.Single(deepest.GetAttachments()).OpenMessage());
        Assert.Contains("more than 100 deep", ex.Message);
    }

    [Fact]
    public void Inline_pictures_and_contact_photos_are_marked()
    {
        var path = _dir.File("inline.pst");
        Pst.Write(path, top =>
        {
            var mail = SampleStores.Mail("Logo", read: true);
            mail.BodyHtml = "<img src=\"cid:logo@example\">";
            mail.Attachments.Add(new AttachmentItem { FileName = "logo.png", Content = [1, 2, 3], MimeType = "image/png", ContentId = "logo@example", IsInline = true });
            top.AddFolder("Inbox").AddMessage(mail);
            var contacts = top.AddFolder("Contacts");
            contacts.ContainerClass = "IPF.Contact";
            var contact = new ContactItem { DisplayName = "Erica Mustermann", Email = "erica@example.com", Photo = [9, 8, 7] };
            contacts.AddContact(contact);
        });

        using var pst = PstFile.Open(path);
        var logo = Assert.Single(Folder(pst.Store, "Inbox").EnumerateMessages().Single().Open().GetAttachments());
        Assert.Equal("logo@example", logo.ContentId);
        Assert.True(logo.IsRenderedInBody);
        Assert.True(logo.IsHidden);
        Assert.Equal("image/png", logo.MimeType);

        var contact = Folder(pst.Store, "Contacts").EnumerateMessages().Single().Open();
        Assert.Equal("IPM.Contact", contact.MessageClass);
        var photo = Assert.Single(contact.GetAttachments());
        Assert.True(photo.IsContactPhoto);
        Assert.Equal([9, 8, 7], photo.GetContent());
        var email = PropertyName.FromLid(PropertySets.Address, ItemsLids.Email1DisplayName + 3);
        Assert.True(contact.TryGetNamedValue(email, out var value));
        Assert.Equal("erica@example.com", value.GetString());
        Assert.False(contact.TryGetNamedValue(PropertyName.FromName(PropertySets.PublicStrings, "No such name"), out _));
    }

    [Fact]
    public void Appointments_are_messages_with_named_properties()
    {
        using var pst = PstFile.Open(Mixed());
        var review = Folder(pst.Store, "Calendar").EnumerateMessages().Single().Open();
        Assert.Equal("IPM.Appointment", review.MessageClass);
        Assert.Equal("Review", review.Subject);
        Assert.True(review.TryGetNamedValue(PropertyName.FromLid(PropertySets.Appointment, ItemsLids.AppointmentStartWhole), out var start));
        Assert.Equal(SampleStores.March, start.GetDateTime());
    }

    [Fact]
    public void A_series_with_more_exceptions_or_longer_texts_than_its_blob_counts_stays_within_its_fields()
    {
        var start = new DateTime(2024, 1, 1, 9, 0, 0, DateTimeKind.Utc);
        var many = new Recurrence { Frequency = RecurrenceFrequency.Daily };
        for (int i = 69_999; i >= 0; i--)
            many.Exceptions.Add(new RecurrenceException { OriginalStartUtc = start.AddDays(i), StartUtc = start.AddDays(i).AddHours(1), EndUtc = start.AddDays(i).AddHours(2) });

        // The first 65535 by their original start are kept.
        var kept = ExceptionsOf(RecurrenceBuilder.Build(many, start, start.AddHours(1)));
        Assert.Equal(ushort.MaxValue, kept.Count);
        Assert.Equal(Minutes1601(start), kept[0].Original);
        Assert.Equal(Minutes1601(start.AddDays(ushort.MaxValue - 1)), kept[^1].Original);

        // Texts are cut to what their lengths count, not between the halves of a surrogate pair.
        var one = new Recurrence { Frequency = RecurrenceFrequency.Daily };
        one.Exceptions.Add(new RecurrenceException
        {
            OriginalStartUtc = start, StartUtc = start, EndUtc = start.AddHours(1),
            Subject = new string('s', 70_000),
            Location = new string('l', ushort.MaxValue - 2) + "\U0001F600 and more",
        });
        var texts = Assert.Single(ExceptionsOf(RecurrenceBuilder.Build(one, start, start.AddHours(1))));
        Assert.Equal(new string('s', ushort.MaxValue - 1), texts.Subject);
        Assert.Equal(new string('l', ushort.MaxValue - 2), texts.Location);
    }

    private static uint Minutes1601(DateTime utc) => (uint)(utc - new DateTime(1601, 1, 1, 0, 0, 0, DateTimeKind.Utc)).TotalMinutes;

    // Walks a daily series' PidLidAppointmentRecur blob field by field (MS-OXOCAL 2.2.1.44) and gives the original
    // start and the Unicode subject and location of each exception; every count has to match what follows it.
    private static List<(uint Original, string? Subject, string? Location)> ExceptionsOf(byte[] blob)
    {
        int at = 0;
        ushort U16() { ushort v = BinaryPrimitives.ReadUInt16LittleEndian(blob.AsSpan(at)); at += 2; return v; }
        uint U32() { uint v = BinaryPrimitives.ReadUInt32LittleEndian(blob.AsSpan(at)); at += 4; return v; }

        at += 10 + 12 + 12; // versions, frequency, pattern and calendar type; first time, period, sliding flag; end type, count, first day
        uint deleted = U32();
        at += 4 * (int)deleted;
        uint modified = U32();
        at += 4 * (int)modified;
        at += 8 + 16; // start and end date; the second versions and the time offsets
        int count = U16();
        Assert.Equal(modified, (uint)count);

        var exceptions = new List<(uint Original, string? Subject, string? Location)>();
        var flags = new ushort[count];
        for (int i = 0; i < count; i++)
        {
            at += 8;
            uint original = U32();
            flags[i] = U16();
            foreach (ushort flag in new ushort[] { 0x0001, 0x0010 })
            {
                if ((flags[i] & flag) == 0) continue;
                int withZero = U16(), length = U16();
                Assert.Equal(length + 1, withZero);
                at += length;
            }
            exceptions.Add((original, null, null));
        }
        uint reserved = U32();
        at += (int)reserved; // ReservedBlock1
        for (int i = 0; i < count; i++)
        {
            reserved = U32();
            at += (int)reserved; // ReservedBlockEE1
            if (flags[i] == 0) continue;
            at += 12;
            string? subject = null, location = null;
            if ((flags[i] & 0x0001) != 0) { int n = U16(); subject = Encoding.Unicode.GetString(blob, at, n * 2); at += n * 2; }
            if ((flags[i] & 0x0010) != 0) { int n = U16(); location = Encoding.Unicode.GetString(blob, at, n * 2); at += n * 2; }
            reserved = U32();
            at += (int)reserved; // ReservedBlockEE2
            exceptions[i] = (exceptions[i].Original, subject, location);
        }
        reserved = U32();
        at += (int)reserved; // ReservedBlock2
        Assert.Equal(blob.Length, at);
        return exceptions;
    }

    [Fact]
    public void A_large_store_reads_through_the_API()
    {
        var path = _dir.File("large.pst");
        SampleStores.WriteLarge(path);

        using (var pst = PstFile.Open(path))
        {
            var bulk = Folder(pst.Store, "Bulk");
            var summaries = bulk.EnumerateMessages().ToList();
            Assert.Equal(SampleStores.ManyMessages, summaries.Count);
            Assert.Equal(SampleStores.ManyMessages, bulk.ContentCount);
            Assert.Equal(Enumerable.Range(0, SampleStores.ManyMessages).Select(i => $"Message {i:D4}"), summaries.Select(s => s.Subject).Order());
            Assert.All(summaries, s => Assert.Equal(int.Parse(s.Subject!.AsSpan(8)) % 3 == 0, s.IsRead));

            var big = Folder(pst.Store, "Big");
            var many = big.EnumerateMessages().Single(s => s.Subject == "Many attachments").Open();
            var attachments = many.GetAttachments();
            Assert.Equal(SampleStores.ManyAttachments, attachments.Count);
            for (int i = 0; i < attachments.Count; i += 37)
            {
                Assert.Equal($"part{i:D3}.bin", attachments[i].FileName);
                Assert.Equal(SampleStores.Bytes(64 + i, seed: i), attachments[i].GetContent());
            }

            var large = Assert.Single(big.EnumerateMessages().Single(s => s.Subject == "Large attachment").Open().GetAttachments());
            Assert.Equal(SampleStores.LargeAttachmentLength, large.ContentLength);
            using var stream = large.OpenRead();
            Assert.Equal(SampleStores.LargeContentHash, Convert.ToHexString(SHA256.HashData(stream)));
        }

        // Above the length limit, the content is refused as a whole but streams.
        using (var pst = PstFile.Open(path, new PstReadOptions { MaxValueLength = 1024 * 1024 }))
        {
            var large = Assert.Single(Folder(pst.Store, "Big").EnumerateMessages().Single(s => s.Subject == "Large attachment").Open().GetAttachments());
            Assert.Throws<PstValueTooLargeException>(() => large.GetContent());
            using var stream = large.OpenRead();
            Assert.Equal(SampleStores.LargeContentHash, Convert.ToHexString(SHA256.HashData(stream)));
        }
    }

    [Fact]
    public void Messages_read_in_parallel_read_as_in_sequence()
    {
        var path = _dir.File("large.pst");
        SampleStores.WriteLarge(path);
        using var pst = PstFile.Open(path);
        var summaries = Folder(pst.Store, "Bulk").EnumerateMessages().ToList();
        var sequential = summaries.Select(s => s.Open().Subject + "|" + s.Open().GetBodyText()).ToList();
        var parallel = new string[summaries.Count];
        Parallel.For(0, summaries.Count, i =>
        {
            var message = summaries[i].Open();
            parallel[i] = message.Subject + "|" + message.GetBodyText();
        });
        Assert.Equal(sequential, parallel);
    }

    [Fact]
    public void Reply_to_entries_of_other_kinds_keep_their_names()
    {
        // A list of two entry IDs: one of an address book (not a one-off), one one-off with 8-bit strings.
        var addressBook = new byte[28];
        addressBook[4] = 0xDC;
        var oneOff = new List<byte>(new byte[4]);
        oneOff.AddRange(new byte[] { 0x81, 0x2B, 0x1F, 0xA4, 0xBE, 0xA3, 0x10, 0x19, 0x9D, 0x6E, 0x00, 0xDD, 0x01, 0x0F, 0x54, 0x02 });
        oneOff.AddRange(new byte[] { 0, 0, 0, 0 });
        oneOff.AddRange(Encoding.ASCII.GetBytes("Narrow\0SMTP\0narrow@example.com\0"));
        var list = EntryId.FlatList([addressBook, oneOff.ToArray()]);

        var path = _dir.File("replyto.pst");
        Pst.Write(path, top =>
        {
            var mail = SampleStores.Mail("Reply to", read: true);
            mail.Properties.Add(Property.Binary(PropertyTags.ReplyRecipientEntries, list));
            mail.Properties.Add(Property.Unicode(PropertyTags.ReplyRecipientNames, "Book entry; Narrow"));
            var broken = SampleStores.Mail("Broken reply to", read: true);
            var cut = list.AsSpan(0, 20).ToArray();
            broken.Properties.Add(Property.Binary(PropertyTags.ReplyRecipientEntries, cut));
            var inbox = top.AddFolder("Inbox");
            inbox.AddMessage(mail);
            inbox.AddMessage(broken);
        });

        using var pst = PstFile.Open(path);
        var inbox = Folder(pst.Store, "Inbox");
        var replyTo = inbox.EnumerateMessages().Single(s => s.Subject == "Reply to").Open().GetReplyTo();
        Assert.Equal(2, replyTo.Count);
        Assert.Equal(("Book entry", null), (replyTo[0].DisplayName, replyTo[0].EmailAddress));
        Assert.Equal(("Narrow", "narrow@example.com", "narrow@example.com"), (replyTo[1].DisplayName, replyTo[1].EmailAddress, replyTo[1].SmtpAddress));
        Assert.Throws<PstFormatException>(() => inbox.EnumerateMessages().Single(s => s.Subject == "Broken reply to").Open().GetReplyTo());
    }

    [Fact]
    public void A_subject_marker_is_left_out()
    {
        Assert.Equal("RE: Hello", PstMessage.CleanSubject("\u0001\u0004RE: Hello"));
        Assert.Equal("Hello", PstMessage.CleanSubject("Hello"));
        Assert.Equal("\u0001", PstMessage.CleanSubject("\u0001"));
        Assert.Null(PstMessage.CleanSubject(null));
    }

    [Fact]
    public void A_folder_or_message_that_a_table_lists_but_the_file_lacks_is_reported_where_it_is_read()
    {
        using var pst = PstFile.Open(Mixed());
        var missing = new PstFolder(pst.Store, new Nid(NidType.NormalFolder, 0x7FF0), parent: null);
        Assert.Equal(new Nid(NidType.NormalFolder, 0x7FF0), missing.Nid);
        Assert.Throws<PstFormatException>(() => missing.Name);
        Assert.Throws<PstFormatException>(() => missing.Parent);
        Assert.Empty(missing.GetFolders());
        Assert.Empty(missing.EnumerateMessages());
    }

    [Fact]
    public void Everything_the_API_offers_reads_from_a_sound_file()
    {
        using (var pst = PstFile.Open(Mixed()))
        {
            var (read, damaged) = ApiWalker.Walk(pst);
            Assert.Equal(0, damaged);
            Assert.True(read > 50, $"Only {read} objects read.");
        }

        var large = _dir.File("large.pst");
        SampleStores.WriteLarge(large);
        using (var pst = PstFile.Open(large))
            Assert.Equal(0, ApiWalker.Walk(pst).Damaged);
    }

    [Fact]
    public void Cached_collections_are_handed_out_read_only_so_a_cast_cannot_change_them()
    {
        using var pst = PstFile.Open(Mixed());
        var inbox = Folder(pst.Store, "Inbox");
        var message = inbox.EnumerateMessages().Single(s => s.Subject == "Invoice März").Open();

        // Attachments, recipients and subfolders come back as read-only collections, not the cached List: a cast
        // back to List throws, so one caller cannot clear or reorder what every later caller of the object sees.
        var attachments = message.GetAttachments();
        Assert.Equal(2, attachments.Count);
        Assert.Throws<InvalidCastException>(() => (List<PstAttachment>)attachments);
        Assert.Equal(2, message.GetAttachments().Count);

        var recipients = message.GetRecipients();
        int recipientCount = recipients.Count;
        Assert.Throws<InvalidCastException>(() => (List<PstRecipient>)recipients);
        Assert.Equal(recipientCount, message.GetRecipients().Count);

        var folders = inbox.GetFolders();
        int folderCount = folders.Count;
        Assert.Throws<InvalidCastException>(() => (List<PstFolder>)folders);
        Assert.Equal(folderCount, inbox.GetFolders().Count);

        // The file's named-property map and a table's columns are not handed out as their backing store either.
        var entries = pst.NamedProperties.Entries;
        Assert.Throws<InvalidCastException>(() => (Dictionary<ushort, PropertyName>)entries);

        var row = inbox.EnumerateMessages().First().Row;
        Assert.Throws<InvalidCastException>(() => (TableColumn[])row.Table.Columns);
    }

    private string Mixed()
    {
        var path = _dir.File("mixed.pst");
        if (!File.Exists(path)) SampleStores.WriteMixed(path);
        return path;
    }

    /// <summary>The folder at a path below the top of the store, e.g. "Inbox/Projects".</summary>
    internal static PstFolder Folder(PstStore store, string path)
    {
        var folder = store.IpmSubtree ?? store.RootFolder;
        foreach (var name in path.Split('/'))
            folder = folder.GetFolders().FirstOrDefault(f => f.Name == name)
                ?? throw new Xunit.Sdk.XunitException($"No folder {name} in {folder.Name}: {string.Join(", ", folder.GetFolders().Select(f => f.Name))}");
        return folder;
    }

    private static byte[] ReadAll(Stream stream)
    {
        using var copy = new MemoryStream();
        stream.CopyTo(copy);
        return copy.ToArray();
    }
}

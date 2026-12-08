using System.Text;
using OutlookPst.Foundation;
using OutlookPst.Messaging;
using OutlookPst.Tests.Support;

namespace OutlookPst.Tests;

/// <summary>A store composed in memory and written in one call, read back with an independent reader.</summary>
public sealed class StoreWriterTests : IDisposable
{
    private static readonly DateTime March = new(2026, 3, 14, 9, 15, 0, DateTimeKind.Utc);
    private readonly TempDirectory _dir = new();

    public void Dispose() => _dir.Dispose();

    [Fact]
    public void Rows_that_cannot_be_moved_to_a_temporary_file_stay_in_memory_and_reach_the_file()
    {
        var path = _dir.File("no-spool.pst");
        using (var file = new FileStream(path, FileMode.Create, FileAccess.ReadWrite))
        using (var output = new PstOutputStream(file))
        using (var store = new StoreWriter { MaxRowsInMemory = 3, SpoolDirectory = _dir.File("no-such-directory") })
        {
            store.Begin(output);
            var inbox = store.GetOrCreateFolder("Inbox", "IPF.Note");
            for (int i = 0; i < 8; i++) store.AddMessage(inbox, Mail($"Mail {i}", read: false));

            // A message that fails after its node is written is not counted either.
            var undated = Mail("Before any file time", read: false);
            undated.DeliveryTimeUtc = new DateTime(1500, 1, 1, 0, 0, 0, DateTimeKind.Utc);
            Assert.ThrowsAny<ArgumentException>(() => store.AddMessage(inbox, undated));
            Assert.False(store.IsDamaged);
            store.Complete();
        }

        using var pst = PstFile.Open(path);
        var folder = pst.Store.RootFolder.GetFolders().Single(f => f.Name == "Top of Personal Folders").GetFolders().Single(f => f.Name == "Inbox");
        Assert.Equal(8, folder.ContentCount);
        Assert.Equal(8, folder.UnreadCount);
        Assert.Equal(Enumerable.Range(0, 8).Select(i => $"Mail {i}"), folder.EnumerateMessages().Select(m => m.Open().Subject));
        Assert.Empty(StoreConsistency.Problems(pst));
    }

    [Fact]
    public void The_temporary_file_of_the_rows_is_for_its_owner_alone()
    {
        if (OperatingSystem.IsWindows()) return; // there the directory for temporary files is the user's own

        var spool = _dir.File("spool");
        Directory.CreateDirectory(spool);
        using var file = new FileStream(_dir.File("mode.pst"), FileMode.Create, FileAccess.ReadWrite);
        using var output = new PstOutputStream(file);
        using var store = new StoreWriter { MaxRowsInMemory = 1, SpoolDirectory = spool };
        store.Begin(output);
        store.AddMessage(store.GetOrCreateFolder("Inbox", "IPF.Note"), Mail("Quarterly results: confidential", read: true));

        var rows = Assert.Single(Directory.GetFiles(spool));
        Assert.Equal(UnixFileMode.UserRead | UnixFileMode.UserWrite, File.GetUnixFileMode(rows));
    }

    /// <summary>A message with a message attached, that has a message attached, and so on.</summary>
    internal static MessageItem Nested(int levels)
    {
        var item = new MessageItem { Subject = $"Level {levels}", Body = "Innermost" };
        for (int level = levels - 1; level >= 0; level--)
        {
            var outer = new MessageItem { Subject = $"Level {level}", Body = $"Body {level}" };
            outer.Attachments.Add(new AttachmentItem { FileName = $"Level {level + 1}.msg", EmbeddedMessage = item });
            item = outer;
        }

        return item;
    }

    [Fact]
    public void Folders_and_items_of_every_kind_are_in_the_file()
    {
        var path = _dir.File("store.pst");
        Pst.Write(path, top =>
        {
            var inbox = top.AddFolder("Inbox");
            inbox.SpecialFolder = SpecialFolder.Inbox;
            inbox.AddMessage(Mail("Welcome", read: true));
            inbox.AddFolder("Projects").AddMessage(Mail("Plan 2027", read: false));
            top.AddFolder("Archive");

            var contacts = top.AddFolder("Contacts");
            contacts.ContainerClass = "IPF.Contact";
            contacts.AddContact(new ContactItem { DisplayName = "Erica Mustermann", GivenName = "Erica", Surname = "Mustermann", Email = "erica@example.com" });

            var calendar = top.AddFolder("Calendar");
            calendar.ContainerClass = "IPF.Appointment";
            calendar.AddAppointment(new AppointmentItem { Subject = "Review", StartUtc = March, EndUtc = March.AddHours(1) });

            var tasks = top.AddFolder("Tasks");
            tasks.ContainerClass = "IPF.Task";
            tasks.AddTask(new TaskItem { Subject = "Send the offer", DueUtc = March.AddDays(2) });

            var notes = top.AddFolder("Notes");
            notes.ContainerClass = "IPF.StickyNote";
            notes.AddNote(new NoteItem { Subject = "Call back", Body = "Call back on Monday" });
        });

        var store = XstSnapshot.Read(path);
        Assert.Equal(["Welcome"], store.SubjectsIn("Inbox"));
        Assert.Equal(["Plan 2027"], store.SubjectsIn("Inbox/Projects"));
        Assert.Empty(store.In("Archive"));
        Assert.Single(store.In("Contacts"));
        Assert.Equal(["Review"], store.SubjectsIn("Calendar"));
        Assert.Equal(["Send the offer"], store.SubjectsIn("Tasks"));
        Assert.Equal(["Call back"], store.SubjectsIn("Notes"));
    }

    [Fact]
    public void A_mail_keeps_sender_recipients_read_state_text_and_attachments()
    {
        var path = _dir.File("mail.pst");
        var pdf = Enumerable.Range(0, 100_000).Select(i => (byte)(i * 7)).ToArray();
        Pst.Write(path, top =>
        {
            var mail = Mail("Invoice März", read: false);
            mail.Body = "Dear Erica, the invoice for March is attached. Grüße";
            mail.Recipients.Add(new RecipientItem { DisplayName = "Erica", EmailAddress = "erica@example.com", RecipientType = PropertyTags.RecipTypeTo });
            mail.Recipients.Add(new RecipientItem { DisplayName = "Bob", EmailAddress = "bob@example.com", RecipientType = PropertyTags.RecipTypeCc });
            mail.DisplayTo = "Erica";
            mail.DisplayCc = "Bob";
            mail.Attachments.Add(new AttachmentItem { FileName = "invoice.pdf", Content = pdf, MimeType = "application/pdf" });
            top.AddFolder("Inbox").AddMessage(mail);
        });

        var mailRead = Assert.Single(XstSnapshot.Read(path).In("Inbox"));
        Assert.Equal("Invoice März", mailRead.Subject);
        Assert.Equal("Alice", mailRead.From);
        Assert.Equal("Erica", mailRead.To);
        Assert.Equal("Bob", mailRead.Cc);
        Assert.False(mailRead.IsRead);
        Assert.Contains("Grüße", mailRead.Body, StringComparison.Ordinal);
        var attachment = Assert.Single(mailRead.Attachments);
        Assert.Equal("invoice.pdf", attachment.FileName);
        Assert.Equal(pdf, attachment.Content);
    }

    [Fact]
    public void An_attached_mail_is_stored_as_a_message_of_its_own()
    {
        var path = _dir.File("embedded.pst");
        Pst.Write(path, top =>
        {
            var forwarded = Mail("Original question", read: true);
            forwarded.Body = "What is the plan?";
            var mail = Mail("Fwd: Original question", read: true);
            mail.Attachments.Add(new AttachmentItem { FileName = "Original question", EmbeddedMessage = forwarded });
            top.AddFolder("Inbox").AddMessage(mail);
        });

        var attachment = Assert.Single(Assert.Single(XstSnapshot.Read(path).In("Inbox")).Attachments);
        Assert.NotNull(attachment.Embedded);
        Assert.Equal("Original question", attachment.Embedded.Subject);
        Assert.Contains("What is the plan?", attachment.Embedded.Body, StringComparison.Ordinal);
    }

    [Fact]
    public void A_file_starts_with_the_header_of_a_unicode_pst()
    {
        var path = _dir.File("header.pst");
        Pst.Write(path, top => top.AddFolder("Inbox"));

        var header = File.ReadAllBytes(path).AsSpan(0, 16);
        Assert.Equal("!BDN"u8.ToArray(), header[..4].ToArray());
        Assert.Equal("SM"u8.ToArray(), header[8..10].ToArray());
        // wVer 23: a Unicode PST (MS-PST 2.2.2.6).
        Assert.Equal(23, BitConverter.ToUInt16(header[10..12]));
    }

    internal static MessageItem Mail(string subject, bool read) => new()
    {
        Subject = subject,
        Body = subject,
        SenderName = "Alice",
        SenderEmail = "alice@example.com",
        Flags = read ? PropertyTags.MsgFlagRead : 0,
        DeliveryTimeUtc = March,
        SubmitTimeUtc = March,
        CreationTimeUtc = March,
        LastModificationTimeUtc = March,
    };

    internal static byte[] Utf8(string text) => Encoding.UTF8.GetBytes(text);
}

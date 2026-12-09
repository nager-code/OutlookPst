using OutlookPst;
using OutlookPst.Foundation;
using OutlookPst.Inspection;
using OutlookPst.Ltp;
using OutlookPst.Messaging;
using SharpFuzz;

// Coverage-guided fuzzing of the reader. libFuzzer changes files and keeps the changes that reach new code; this
// program reads each of them as a PST. A damaged file may only end in PstFormatException or
// PstValueTooLargeException, and the report on it may end in nothing at all: anything else that escapes, a hang
// and running out of memory are what libFuzzer reports. The checksums are not verified, so that a change does not
// stop at the first one.
//
//   OutlookPst.Fuzz                 reads what libfuzzer-dotnet gives it (OutlookPst.dll instrumented by sharpfuzz)
//   OutlookPst.Fuzz seeds <folder>  writes the files the fuzzing starts from: small stores written by OutlookPst
//   OutlookPst.Fuzz <file>...       reads each file once, to see what the fuzzer found happen again
if (args.Length == 0)
{
    Fuzzer.LibFuzzer.Run(data => Target.Read(data.ToArray()));
}
else if (args[0] == "seeds" && args.Length == 2)
{
    Seeds.Write(args[1]);
}
else
{
    foreach (string file in args)
    {
        Target.Read(File.ReadAllBytes(file));
        Console.WriteLine($"{file}: read");
    }
}

internal static class Target
{
    private static readonly PstReadOptions Options = new() { VerifyChecksums = false, MaxValueLength = 4 << 20 };

    private static readonly PstReportOptions Report = new() { ComputeHash = false, ScanFreeSpace = false };

    public static void Read(byte[] data)
    {
        PstFile pst;
        try
        {
            pst = PstFile.Open(new MemoryStream(data, writable: false), options: Options);
        }
        catch (Exception ex) when (IsDamage(ex))
        {
            return;
        }
        using (pst)
        {
            Try(() => Walk(pst));
            PstReport.Create(pst, Report);
        }
    }

    // What the reader may throw for a damaged file; anything else is a finding.
    private static bool IsDamage(Exception ex) => ex is PstFormatException or PstValueTooLargeException;

    // Damage ends the part being read, not the whole walk.
    private static void Try(Action read)
    {
        try
        {
            read();
        }
        catch (Exception ex) when (IsDamage(ex))
        {
        }
    }

    private static void Walk(PstFile pst)
    {
        var store = pst.Store;
        Try(() => Values(store.Properties));
        Try(() => _ = store.DisplayName);
        Try(() => _ = pst.NamedProperties.Count);
        foreach (var kind in Enum.GetValues<SpecialFolder>())
            Try(() => _ = store.GetSpecialFolder(kind)?.Name);
        var seen = new HashSet<uint>();
        Try(() => Folder(store.RootFolder, 0, seen));
        Try(() => { if (store.IpmSubtree is { } top) Folder(top, 0, seen); });
    }

    private static void Folder(PstFolder folder, int depth, HashSet<uint> seen)
    {
        if (depth > 64 || !seen.Add(folder.Nid.Value)) return;
        Try(() =>
        {
            _ = (folder.Name, folder.ContainerClass, folder.ContentCount, folder.UnreadCount, folder.HasSubfolders,
                folder.IsHidden, folder.SpecialFolder);
            Values(folder.Properties);
        });
        Try(() => { foreach (var row in folder.EnumerateMessages()) Try(() => Message(row, 0)); });
        Try(() => { foreach (var row in folder.EnumerateAssociatedMessages()) Try(() => Message(row, 0)); });
        Try(() => { foreach (var child in folder.GetFolders()) Folder(child, depth + 1, seen); });
    }

    // A message as its folder lists it, then the message itself.
    private static void Message(PstMessageSummary row, int depth)
    {
        _ = (row.Subject, row.MessageClass, row.Flags, row.IsRead, row.HasAttachments, row.SenderName, row.Size,
            row.SentTime, row.ReceivedTime, row.LastModificationTime, row.DisplayTo, row.DisplayCc, row.Importance);
        Message(row.Open(), depth);
    }

    private static void Message(PstMessage message, int depth)
    {
        Try(() =>
        {
            _ = (message.Subject, message.NormalizedSubject, message.MessageClass, message.Flags, message.Importance,
                message.Sensitivity, message.Size, message.SentTime, message.ReceivedTime, message.CreationTime,
                message.LastModificationTime, message.InternetMessageId, message.InReplyTo, message.References,
                message.TransportHeaders, message.ConversationTopic, message.ConversationIndex, message.Categories,
                message.FollowUpFlag, message.DisplayTo, message.DisplayCc, message.DisplayBcc, message.BodyFormat);
            Address(message.From);
            Address(message.Sender);
            Values(message.Properties);
        });
        Try(() => _ = message.GetBodyText());
        Try(() => _ = message.GetBodyHtml());
        Try(() => _ = message.GetBodyRtf());
        Try(() => { foreach (var recipient in message.GetRecipients()) { _ = recipient.Type; Address(recipient); } });
        Try(() => { foreach (var address in message.GetReplyTo()) Address(address); });
        Try(() => { foreach (var attachment in message.GetAttachments()) Try(() => Attachment(attachment, depth)); });
    }

    private static void Attachment(PstAttachment attachment, int depth)
    {
        Try(() =>
        {
            _ = (attachment.FileName, attachment.DisplayName, attachment.MimeType, attachment.ContentId,
                attachment.ContentLocation, attachment.Method, attachment.Flags, attachment.Size,
                attachment.ContentLength, attachment.RenderingPosition, attachment.IsHidden, attachment.IsContactPhoto);
            Values(attachment.Properties);
        });
        if (attachment.IsMessage)
        {
            if (depth < 8) Message(attachment.OpenMessage(), depth + 1);
        }
        else
        {
            using var content = attachment.OpenRead();
            content.CopyTo(Stream.Null);
        }
    }

    private static void Address(PstAddress? address)
    {
        if (address != null) _ = (address.DisplayName, address.AddressType, address.EmailAddress, address.SmtpAddress);
    }

    private static void Values(PropertyContext properties)
    {
        foreach (var value in properties.Values) Try(() => _ = value.ToObject());
    }
}

internal static class Seeds
{
    public static void Write(string folder)
    {
        Directory.CreateDirectory(folder);
        var time = new DateTime(2026, 3, 1, 9, 30, 0, DateTimeKind.Utc);
        MessageItem Mail(string subject) => new()
        {
            Subject = subject,
            Body = subject,
            SenderName = "Alice",
            SenderEmail = "alice@example.com",
            DeliveryTimeUtc = time,
            SubmitTimeUtc = time,
            CreationTimeUtc = time,
            LastModificationTimeUtc = time,
        };

        Pst.Write(Path.Combine(folder, "empty.pst"), _ => { });

        Pst.Write(Path.Combine(folder, "mail.pst"), top =>
        {
            var inbox = top.AddFolder("Inbox");
            inbox.SpecialFolder = SpecialFolder.Inbox;
            var invoice = Mail("Invoice");
            invoice.Recipients.Add(new RecipientItem { DisplayName = "Erica", EmailAddress = "erica@example.com" });
            invoice.Categories.Add("Finance");
            invoice.Attachments.Add(new AttachmentItem { FileName = "invoice.txt", Content = "Invoice"u8.ToArray(), MimeType = "text/plain" });
            inbox.AddMessage(invoice);
            var html = Mail("Newsletter");
            html.BodyHtml = "<html><body><p>Hello <b>world</b></p></body></html>";
            inbox.AddMessage(html);
            var inner = Mail("Question");
            inner.Attachments.Add(new AttachmentItem { FileName = "notes.txt", Content = "inner"u8.ToArray() });
            var forward = Mail("Fwd: Question");
            forward.Attachments.Add(new AttachmentItem { FileName = "Question", EmbeddedMessage = inner });
            inbox.AddFolder("Projects").AddMessage(forward);
        });

        Pst.Write(Path.Combine(folder, "items.pst"), top =>
        {
            var contacts = top.AddFolder("Contacts");
            contacts.ContainerClass = "IPF.Contact";
            contacts.AddContact(new ContactItem { DisplayName = "Erica Mustermann", Email = "erica@example.com" });
            var calendar = top.AddFolder("Calendar");
            calendar.ContainerClass = "IPF.Appointment";
            calendar.AddAppointment(new AppointmentItem
            {
                Subject = "Review",
                StartUtc = time,
                EndUtc = time.AddHours(1),
                Recurrence = new Recurrence { Frequency = RecurrenceFrequency.Weekly, Days = RecurrenceDays.Monday, End = RecurrenceEnd.AfterCount, Count = 10 },
            });
        });
    }
}

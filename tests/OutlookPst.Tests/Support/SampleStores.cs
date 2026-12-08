using System.Security.Cryptography;
using OutlookPst.Ltp;
using OutlookPst.Messaging;

namespace OutlookPst.Tests.Support;

/// <summary>Stores written with OutlookPst whose content the reader tests know.</summary>
internal static class SampleStores
{
    public static readonly DateTime March = new(2026, 3, 14, 9, 15, 0, DateTimeKind.Utc);

    /// <summary>The size of the attachment of "Large attachment": above what one XBLOCK addresses.</summary>
    public const int LargeAttachmentLength = 9 * 1024 * 1024 + 12_345;

    public const int ManyMessages = 1200;
    public const int ManyAttachments = 400;
    public const int ManyProperties = 40;
    public const int PropertySize = 3000;
    public const ushort FirstCustomProperty = 0x6600;

    /// <summary>A little of everything: folders, mails with recipients and attachments, an attached mail, categories, HTML.</summary>
    public static void WriteMixed(string path) => Pst.Write(path, top =>
    {
        var inbox = top.AddFolder("Inbox");
        inbox.SpecialFolder = SpecialFolder.Inbox;

        var invoice = Mail("Invoice März", read: false);
        invoice.Body = "Dear Erica,\r\nthe invoice for March is attached.\r\nGrüße";
        invoice.Recipients.Add(new RecipientItem { DisplayName = "Erica", EmailAddress = "erica@example.com", RecipientType = PropertyTags.RecipTypeTo });
        invoice.Recipients.Add(new RecipientItem { DisplayName = "Bob", EmailAddress = "bob@example.com", RecipientType = PropertyTags.RecipTypeCc });
        invoice.DisplayTo = "Erica";
        invoice.DisplayCc = "Bob";
        invoice.Categories.AddRange(["Finance", "Blue category"]);
        invoice.Attachments.Add(new AttachmentItem { FileName = "invoice.pdf", Content = Bytes(100_000, seed: 1), MimeType = "application/pdf" });
        invoice.Attachments.Add(new AttachmentItem { FileName = "empty.txt", Content = [] });
        inbox.AddMessage(invoice);

        var html = Mail("Newsletter", read: true);
        html.BodyHtml = "<html><body><p>Hello <b>world</b></p></body></html>";
        inbox.AddMessage(html);

        var forwarded = Mail("Original question", read: true);
        forwarded.Attachments.Add(new AttachmentItem { FileName = "notes.txt", Content = "inner"u8.ToArray() });
        var forward = Mail("Fwd: Original question", read: true);
        forward.Attachments.Add(new AttachmentItem { FileName = "Original question", EmbeddedMessage = forwarded });
        inbox.AddFolder("Projects").AddMessage(forward);

        top.AddFolder("Archive");
        var sent = top.AddFolder("Sent Items");
        sent.SpecialFolder = SpecialFolder.SentItems;
        sent.AddMessage(Mail("Re: Plan 2027", read: true));

        var contacts = top.AddFolder("Contacts");
        contacts.ContainerClass = "IPF.Contact";
        contacts.AddContact(new ContactItem { DisplayName = "Erica Mustermann", GivenName = "Erica", Surname = "Mustermann", Email = "erica@example.com" });

        var calendar = top.AddFolder("Calendar");
        calendar.ContainerClass = "IPF.Appointment";
        calendar.AddAppointment(new AppointmentItem { Subject = "Review", StartUtc = March, EndUtc = March.AddHours(1) });
    });

    /// <summary>
    /// The structures only large content brings: a folder whose contents table keeps its rows in subnode blocks
    /// and has a row index of two levels, a message with more subnodes than one SLBLOCK holds, an attachment on an
    /// XXBLOCK, and a message whose heap spans many blocks.
    /// </summary>
    public static void WriteLarge(string path) => Pst.Write(path, top =>
    {
        var bulk = top.AddFolder("Bulk");
        for (int i = 0; i < ManyMessages; i++)
            bulk.AddMessage(Mail($"Message {i:D4}", read: i % 3 == 0));

        var big = top.AddFolder("Big");
        var attachments = Mail("Many attachments", read: true);
        for (int i = 0; i < ManyAttachments; i++)
            attachments.Attachments.Add(new AttachmentItem { FileName = $"part{i:D3}.bin", Content = Bytes(64 + i, seed: i) });
        big.AddMessage(attachments);

        var large = Mail("Large attachment", read: true);
        large.Attachments.Add(AttachmentItem.FromStream("large.bin", () => new MemoryStream(LargeContent(), writable: false), LargeAttachmentLength));
        big.AddMessage(large);

        var wide = Mail("Many properties", read: true);
        for (int i = 0; i < ManyProperties; i++)
            wide.Properties.Add(Property.Binary((ushort)(FirstCustomProperty + i), Bytes(PropertySize, seed: 1000 + i)));
        big.AddMessage(wide);
    });

    public static MessageItem Mail(string subject, bool read) => new()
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

    /// <summary>Bytes that differ from one seed to the next, the same on every run.</summary>
    public static byte[] Bytes(int length, int seed)
    {
        var bytes = new byte[length];
        new Random(seed).NextBytes(bytes);
        return bytes;
    }

    public static byte[] LargeContent() => Bytes(LargeAttachmentLength, seed: 99);

    public static string LargeContentHash { get; } = Convert.ToHexString(SHA256.HashData(LargeContent()));
}

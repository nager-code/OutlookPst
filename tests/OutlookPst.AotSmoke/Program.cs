using System.Text;
using OutlookPst;
using OutlookPst.Eml;
using OutlookPst.Foundation;
using OutlookPst.Ltp;
using OutlookPst.Messaging;
using OutlookPst.Pim;

// Writes a store with a mail from MIME, a contact from a vCard and an event from an iCalendar file, then reads the
// mail back. Exit code 0 means that everything worked in the Native AOT build.
var path = Path.Combine(Path.GetTempPath(), $"outlookpst-aot-{Guid.NewGuid():N}.pst");
try
{
    using (var session = Pst.Create(path, "AOT smoke test"))
    {
        session.SetSpecialFolder("Inbox", SpecialFolder.Inbox);
        session.AddEml("Inbox", Encoding.ASCII.GetBytes(string.Join("\r\n",
            "From: Alice <alice@example.com>",
            "To: Bob <bob@example.com>",
            "Subject: Native AOT",
            "MIME-Version: 1.0",
            "Content-Type: multipart/mixed; boundary=\"b\"",
            "",
            "--b",
            "Content-Type: text/html; charset=utf-8",
            "",
            "<p>Hello from a trimmed program</p>",
            "--b",
            "Content-Type: text/plain; name=\"a.txt\"",
            "Content-Disposition: attachment; filename=\"a.txt\"",
            "",
            "attachment",
            "--b--",
            "")));
        session.AddVcard("Contacts", Encoding.UTF8.GetBytes("BEGIN:VCARD\r\nVERSION:3.0\r\nFN:Bob\r\nN:;Bob;;;\r\nEND:VCARD\r\n"));
        session.AddIcal("Calendar", Encoding.UTF8.GetBytes(
            "BEGIN:VCALENDAR\r\nBEGIN:VEVENT\r\nSUMMARY:Lunch\r\nDTSTART;TZID=Europe/Berlin:20260310T120000\r\n" +
            "DTEND;TZID=Europe/Berlin:20260310T130000\r\nRRULE:FREQ=WEEKLY;COUNT=4\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n"));
        var result = session.Complete();
        if (result.Failures.Count > 0)
            return Fail("items failed: " + string.Join("; ", result.Failures.Select(f => f.Subject + ": " + f.Error.Message)));
    }

    var header = File.ReadAllBytes(path).AsSpan(0, 12);
    if (!header[..4].SequenceEqual("!BDN"u8) || BitConverter.ToUInt16(header[10..12]) != 23)
        return Fail("the file does not start with the header of a Unicode PST");

    // Read the mail back: folder tree, contents table, message, attachment.
    using (var pst = PstFile.Open(path))
    {
        var top = Children(pst, Nid.RootFolder).Single(n => Name(pst, n) == "Top of Personal Folders");
        var inbox = Children(pst, top).Single(n => Name(pst, n) == "Inbox");
        var row = Assert(pst.ReadTableContext(new Nid(NidType.ContentsTable, inbox.Index)).Rows.SingleOrDefault(), "no mail in the Inbox");
        var mail = pst.GetNode(new Nid(row.RowId));
        if (PropertyContext.Read(mail).Get(PropertyTags.Subject).GetString() != "Native AOT")
            return Fail("the subject does not read back");
        var attachmentRow = TableContext.Read(mail.GetSubnode(new Nid(0x671))).Rows.Single();
        var attachment = PropertyContext.Read(mail.GetSubnode(new Nid(attachmentRow.RowId)));
        if (Encoding.ASCII.GetString(attachment.Get(PropertyTags.AttachDataBinary).GetBinary()) != "attachment")
            return Fail("the attachment does not read back");
    }

    Console.WriteLine($"OK: {new FileInfo(path).Length} bytes written and read back");
    return 0;
}
finally
{
    File.Delete(path);
}

static IEnumerable<Nid> Children(PstFile pst, Nid folder) =>
    pst.ReadTableContext(new Nid(NidType.HierarchyTable, folder.Index)).Rows.Select(r => new Nid(r.RowId));

static string Name(PstFile pst, Nid folder) => pst.ReadPropertyContext(folder).Get(PropertyTags.DisplayName).GetString();

static T Assert<T>(T? value, string reason) where T : class => value ?? throw new InvalidOperationException(reason);

static int Fail(string reason)
{
    Console.Error.WriteLine("FAILED: " + reason);
    return 1;
}

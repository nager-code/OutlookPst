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
    using (var session = Pst.Create(path, new PstExportOptions { StoreDisplayName = "AOT smoke test" }))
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

    // The same through the messaging API: store, special folder, summary, message, body, recipient, attachment.
    using (var pst = PstFile.Open(path))
    {
        var inbox = Assert(pst.Store.GetSpecialFolder(SpecialFolder.Inbox), "the store names no Inbox");
        var mail = Assert(inbox.EnumerateMessages().SingleOrDefault(), "the API finds no mail in the Inbox").Open();
        if (mail.Subject != "Native AOT" || mail.From?.SmtpAddress != "alice@example.com")
            return Fail("the subject or the sender does not read back through the API");
        if (mail.GetBodyHtml()?.Contains("Hello from a trimmed program") != true)
            return Fail("the HTML body does not read back through the API");
        if (mail.GetRecipients().SingleOrDefault()?.SmtpAddress != "bob@example.com")
            return Fail("the recipient does not read back through the API");
        var attachment = Assert(mail.GetAttachments().SingleOrDefault(), "the API finds no attachment");
        if (attachment.FileName != "a.txt" || Encoding.ASCII.GetString(attachment.GetContent()) != "attachment")
            return Fail("the attachment does not read back through the API");
    }

    // A copy of the file with the contact left out and a mail added: the rest is taken over as it is.
    var copy = Path.ChangeExtension(path, ".copy.pst");
    try
    {
        using (var source = PstFile.Open(path))
        {
            var options = new PstCopyOptions();
            var contacts = source.Store.IpmSubtree?.GetFolders().SingleOrDefault(f => f.Name == "Contacts");
            foreach (var contact in contacts?.EnumerateMessages() ?? [])
                options.LeaveOut.Add(contact.Nid);
            using var session = PstExportSession.CreateCopy(source, copy, options);
            session.AddMessage("Inbox", new MessageItem { Subject = "Added to the copy", Body = "copied" });
            if (session.Complete().Failures.Count > 0) return Fail("the mail added to the copy failed");
        }
        using var pst = PstFile.Open(copy);
        var subjects = Assert(pst.Store.GetSpecialFolder(SpecialFolder.Inbox), "the copy names no Inbox")
            .EnumerateMessages().Select(m => m.Subject).Order().ToList();
        if (!subjects.SequenceEqual(["Added to the copy", "Native AOT"]))
            return Fail("the copy does not hold the mails: " + string.Join(", ", subjects));
        if (pst.Store.IpmSubtree?.GetFolders().Single(f => f.Name == "Contacts").ContentCount != 0)
            return Fail("the contact left out is still in the copy");
    }
    finally
    {
        File.Delete(copy);
    }

    // The file changed in place: the mail marked as read and moved, a folder renamed, a mail added.
    {
        var options = new PstUpdateOptions();
        using (var pst = PstFile.Open(path))
        {
            var mail = Assert(pst.Store.GetSpecialFolder(SpecialFolder.Inbox)?.EnumerateMessages().SingleOrDefault(), "no mail to change");
            var calendar = Assert(pst.Store.IpmSubtree?.GetFolders().SingleOrDefault(f => f.Name == "Calendar"), "no calendar");
            var contacts = Assert(pst.Store.IpmSubtree?.GetFolders().SingleOrDefault(f => f.Name == "Contacts"), "no contacts");
            options.MarkAsRead(mail.Nid, read: false);
            options.SetProperty(mail.Nid, Property.Unicode(PropertyTags.Subject, "Changed in place"));
            options.Move(mail.Nid, contacts.Nid);
            options.RenameFolder(calendar.Nid, "Kalender");
        }
        using (var session = PstExportSession.Update(path, options))
        {
            session.AddMessage("Inbox", new MessageItem { Subject = "Added in place", Body = "in place" });
            if (session.Complete().Failures.Count > 0) return Fail("the mail added in place failed");
        }
        using var updated = PstFile.Open(path);
        var top = Assert(updated.Store.IpmSubtree, "the changed file has no folders");
        var moved = top.GetFolders().Single(f => f.Name == "Contacts").EnumerateMessages().Select(m => m.Subject).Order().ToList();
        if (!moved.SequenceEqual(["Bob", "Changed in place"]))
            return Fail("the mail changed in place is not where it should be: " + string.Join(", ", moved));
        if (top.GetFolders().Single(f => f.Name == "Contacts").UnreadCount != 1)
            return Fail("the folder the mail moved to does not count it as unread");
        if (top.GetFolders().All(f => f.Name != "Kalender"))
            return Fail("the folder renamed in place keeps its old name");
        if (updated.Store.GetSpecialFolder(SpecialFolder.Inbox)?.EnumerateMessages().Single().Subject != "Added in place")
            return Fail("the mail added in place is not in the Inbox");
    }

    // A body in compressed RTF only (an uncompressed one, MS-OXRTFCP 2.1.3.1) with HTML in it, in a code page from
    // the provider, through a PST written to a stream.
    var rtf = Encoding.ASCII.GetBytes(@"{\rtf1\ansi\ansicpg1251\fromhtml1 {\*\htmltag <p>}\'cf\'f0\'e8\'e2\'e5\'f2{\*\htmltag </p>}}");
    var compressed = new byte[16 + rtf.Length];
    BitConverter.TryWriteBytes(compressed.AsSpan(0), rtf.Length + 12);
    BitConverter.TryWriteBytes(compressed.AsSpan(4), rtf.Length);
    "MELA"u8.CopyTo(compressed.AsSpan(8));
    rtf.CopyTo(compressed, 16);
    using (var stream = new MemoryStream())
    {
        using (var session = PstExportSession.Create(stream))
        {
            var mail = new MessageItem { Subject = "RTF" };
            mail.Properties.Add(Property.Binary(0x1009, compressed)); // PidTagRtfCompressed
            session.AddMessage("Inbox", mail);
            if (session.Complete().Failures.Count > 0) return Fail("the mail with an RTF body failed");
        }
        stream.Position = 0;
        using var pst = PstFile.Open(stream, leaveOpen: true);
        var html = pst.Store.IpmSubtree?.GetFolders().Single(f => f.Name == "Inbox").EnumerateMessages().Single().Open().GetBodyHtml();
        if (html != "<p>\u041F\u0440\u0438\u0432\u0435\u0442</p>")
            return Fail("the HTML in an RTF body does not read back: " + html);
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

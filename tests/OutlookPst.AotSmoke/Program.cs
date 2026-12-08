using System.Text;
using OutlookPst;
using OutlookPst.Eml;
using OutlookPst.Messaging;
using OutlookPst.Pim;

// Writes a store with a mail from MIME, a contact from a vCard and an event from an iCalendar file, then checks the
// file. Exit code 0 means that everything worked in the Native AOT build.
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
    Console.WriteLine($"OK: {new FileInfo(path).Length} bytes written");
    return 0;
}
finally
{
    File.Delete(path);
}

static int Fail(string reason)
{
    Console.Error.WriteLine("FAILED: " + reason);
    return 1;
}

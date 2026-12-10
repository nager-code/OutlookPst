using OutlookPst;
using OutlookPst.Ltp;
using OutlookPst.Messaging;
using OutlookPst.Eml;
using OutlookPst.Inspection;

static class Snippets
{
    static bool IsDuplicate(PstMessageSummary m) => false;
    static bool IsOld(PstMessageSummary m) => false;
    static IEnumerable<OutlookPst.Foundation.Nid> FindDuplicates(PstFile f) => [];
    static MessageItem newMail = new();

    static void S1()
    {
Pst.Write("out.pst", top =>
{
    var inbox = top.AddFolder("Inbox");
    inbox.SpecialFolder = SpecialFolder.Inbox;
    inbox.AddMessage(new MessageItem { Subject = "Hello", Body = "Hi there", SenderName = "Alice", SenderEmail = "alice@example.com" });
});
    }
    static void S2()
    {
using var session = Pst.Create("mailbox.pst", "Mailbox of Alice");
session.SetSpecialFolder("Inbox", SpecialFolder.Inbox);
foreach (var file in Directory.EnumerateFiles("mails", "*.eml"))
    session.AddEmlFile("Inbox", file);
var result = session.Complete();   // result.Parts: the files written; result.Failures: items left out
    }
    static void S3()
    {
using var pst = PstFile.Open("mailbox.pst");
var inbox = pst.Store.GetSpecialFolder(SpecialFolder.Inbox)!;
foreach (var summary in inbox.EnumerateMessages())
{
    Console.WriteLine($"{summary.ReceivedTime:u}  {summary.SenderName}  {summary.Subject}");

    var message = summary.Open();
    foreach (var recipient in message.GetRecipients())
        Console.WriteLine($"  {recipient.Type}: {recipient.DisplayName} <{recipient.SmtpAddress ?? recipient.EmailAddress}>");
    var html = message.GetBodyHtml();   // also the HTML an RTF body holds; GetBodyText, GetBodyRtf likewise
    foreach (var attachment in message.GetAttachments())
    {
        if (attachment.IsMessage) Console.WriteLine($"  attached mail: {attachment.OpenMessage().Subject}");
        else using (var content = attachment.OpenRead()) { /* attachment.FileName, content.Length … */ }
    }
}
var top = pst.Store.IpmSubtree ?? pst.Store.RootFolder;
foreach (var folder in top.GetFolders())
    Console.WriteLine($"{folder.Name} ({folder.ContentCount}, {folder.SpecialFolder})");
    }
    static void S4()
    {
var report = PstReport.Create("mailbox.pst", new PstReportOptions { ComputeHash = true });

Console.WriteLine(report.Verdict);                     // Consistent, Anomalies or Damaged
Console.WriteLine(report.Content?.MessageCount);       // values: header, storage, content, each folder
foreach (var finding in report.Findings)               // the gravest first
    Console.WriteLine($"{finding.Severity} {finding.Code}: {finding.Message}\n  {finding.Meaning}");

Console.WriteLine(report);                             // the whole report as text
File.WriteAllText("report.json", report.ToJson());     // or as JSON
    }
    static void S5()
    {
var options = new PstUpdateOptions();
using (var pst = PstFile.Open("mailbox.pst"))
{
    var inbox = pst.Store.GetSpecialFolder(SpecialFolder.Inbox)!;
    var archive = pst.Store.IpmSubtree!.GetFolders().Single(f => f.Name == "Archive");
    foreach (var mail in inbox.EnumerateMessages())
    {
        if (IsDuplicate(mail)) options.LeaveOut.Add(mail.Nid);          // deleted
        else if (IsOld(mail)) options.Move(mail.Nid, archive.Nid);     // moved, with its attachments
        else if (!mail.IsRead) options.MarkAsRead(mail.Nid);            // the folder counts anew
        else options.SetProperty(mail.Nid, Property.Unicode(PropertyTags.Subject, "[Seen] " + mail.Subject));
    }
    options.RenameFolder(archive.Nid, "Archive 2026");
}

using var session = PstExportSession.Update("mailbox.pst", options);
session.AddMessage("Inbox", newMail); // folders are found by their names
session.Complete();                    // the change goes into the file here
    }
    static void S6()
    {
using (var source = PstFile.Open("mailbox.pst"))
{
    var options = new PstCopyOptions();
    foreach (var duplicate in FindDuplicates(source))
        options.LeaveOut.Add(duplicate);
    using var session = PstExportSession.CreateCopy(source, "mailbox.new.pst", options);
    session.Complete();
}
File.Replace("mailbox.new.pst", "mailbox.pst", "mailbox.bak.pst");
    }
}

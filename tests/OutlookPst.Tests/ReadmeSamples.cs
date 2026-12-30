using OutlookPst;
using OutlookPst.Eml;
using OutlookPst.Foundation;
using OutlookPst.Inspection;
using OutlookPst.Ltp;
using OutlookPst.Messaging;

namespace OutlookPst.Tests;

/// <summary>
/// The C# examples of the README, word for word, so that they are compiled with the tests; <see cref="ReadmeTests"/>
/// checks that each example of the README is here. The methods are never called: they read and write files the
/// examples only name.
/// </summary>
internal static class ReadmeSamples
{
    // What the examples take as given.
    private static bool IsDuplicate(PstMessageSummary message) => message.Nid.Value == 0;
    private static bool IsOld(PstMessageSummary message) => message.Nid.Value == 0;
    private static IEnumerable<Nid> FindDuplicates(PstFile file) => file.Store.RootFolder.GetFolders().Select(f => f.Nid).Take(0);
    private static readonly MessageItem newMail = new();

    internal static void Example1()
    {
        Pst.Write("out.pst", top =>
        {
            var inbox = top.AddFolder("Inbox");
            inbox.SpecialFolder = SpecialFolder.Inbox;
            inbox.AddMessage(new MessageItem { Subject = "Hello", Body = "Hi there", SenderName = "Alice", SenderEmail = "alice@example.com" });
        });
    }

    internal static void Example2()
    {
        using var session = Pst.Create("mailbox.pst", new PstExportOptions { StoreDisplayName = "Mailbox of Alice" });
        session.SetSpecialFolder("Inbox", SpecialFolder.Inbox);
        foreach (var file in Directory.EnumerateFiles("mails", "*.eml"))
            session.AddEmlFile("Inbox", file);
        var result = session.Complete();   // result.Parts: the files written; result.Failures: items left out
    }

    internal static void Example3()
    {
        using var pst = PstFile.Open("mailbox.pst");
        var inbox = pst.Store.GetSpecialFolder(SpecialFolder.Inbox)!;

        // A folder lists its messages from its contents table: subject, sender, dates, flags, without opening them.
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
                else using (var content = attachment.OpenRead()) { /* attachment.SafeFileName, content.Length … */ }
            }
        }

        // The folder tree as Outlook shows it, from the top of the mailbox (an OST may not name one: use the root).
        var top = pst.Store.IpmSubtree ?? pst.Store.RootFolder;
        foreach (var folder in top.GetFolders())
            Console.WriteLine($"{folder.Name} ({folder.ContentCount}, {folder.SpecialFolder})");
    }

    internal static void Example4()
    {
        var report = PstReport.Create("mailbox.pst", new PstReportOptions { ComputeHash = true });

        Console.WriteLine(report.Verdict);                     // Consistent, Anomalies or Damaged
        Console.WriteLine(report.Content?.MessageCount);       // values: header, storage, content, each folder
        foreach (var finding in report.Findings)               // the gravest first
            Console.WriteLine($"{finding.Severity} {finding.Code}: {finding.Message}\n  {finding.Meaning}");

        Console.WriteLine(report);                             // the whole report as text
        File.WriteAllText("report.json", report.ToJson());     // or as JSON
    }

    internal static void Example5()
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
        session.AddMessage(FolderPath.FromSpecialFolder(SpecialFolder.Inbox), newMail); // the Inbox, as the file calls it
        session.Complete(); // the change goes into the file here
    }

    internal static void Example6()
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

using OutlookPst.Messaging;
using OutlookPst.Tests.Support;

namespace OutlookPst.Tests;

/// <summary>
/// What a folder holds (its container class): the class the items of a folder ask for goes only to a folder made for
/// them that does not say yet what it holds.
/// </summary>
public sealed class FolderClassTests : IDisposable
{
    private readonly TempDirectory _dir = new();

    public void Dispose() => _dir.Dispose();

    private static ContactItem Contact() => new() { DisplayName = "Max Muster", Email = "max@example.com" };

    private static AppointmentItem Appointment() => new()
    {
        Subject = "Meeting",
        StartUtc = new DateTime(2026, 12, 9, 9, 0, 0, DateTimeKind.Utc),
        EndUtc = new DateTime(2026, 12, 9, 10, 0, 0, DateTimeKind.Utc),
    };

    [Fact]
    public void A_folder_made_for_items_of_a_kind_takes_their_class()
    {
        var path = _dir.File("new.pst");
        using (var session = Pst.Create(path))
        {
            session.Add("People", Contact());
            session.EnsureFolder("Meetings");
            session.Add("Meetings", Appointment());
            session.Complete();
        }

        using var pst = PstFile.Open(path);
        Assert.Equal("IPF.Contact", Folder(pst, "People").ContainerClass);
        Assert.Equal("IPF.Appointment", Folder(pst, "Meetings").ContainerClass);
    }

    [Fact]
    public void A_folder_of_a_store_made_in_memory_takes_the_class_of_its_items_as_in_an_export()
    {
        // Before, such a folder had no class: Outlook showed the contacts of a store written in one call as mails.
        var path = _dir.File("graph.pst");
        Pst.Write(path, top =>
        {
            top.AddFolder("People").Add(Contact());
            top.AddFolder("Meetings").Add(Appointment());
            top.AddFolder("Work").Add(new TaskItem { Subject = "Task" });
            top.AddFolder("Slips").Add(new NoteItem { Subject = "Note" });
            var lists = top.AddFolder("Lists");
            lists.Add(new DistributionListItem { Name = "All" });
            lists.Add(Appointment()); // the first item says what the folder holds

            var mails = top.AddFolder("Mails");
            mails.AddMessage(StoreWriterTests.Mail("Mail", read: true));
            mails.Add(Contact());
            var named = top.AddFolder("Named");
            named.ContainerClass = "IPF.Note";
            named.Add(Contact());
            var calendar = top.AddFolder("Agenda");
            calendar.SpecialFolder = SpecialFolder.Calendar;
            calendar.Add(Contact());
        });

        using var pst = PstFile.Open(path);
        string? Class(string name) => Folder(pst, name).ContainerClass;
        Assert.Equal(["IPF.Contact", "IPF.Appointment", "IPF.Task", "IPF.StickyNote", "IPF.Contact"],
            new[] { "People", "Meetings", "Work", "Slips", "Lists" }.Select(Class));
        Assert.Equal([null, "IPF.Note", "IPF.Appointment"], new[] { "Mails", "Named", "Agenda" }.Select(Class));
    }

    [Fact]
    public void An_item_of_the_callers_own_type_is_stored_as_it_says()
    {
        var path = _dir.File("journal.pst");
        using (var session = Pst.Create(path))
        {
            session.Add("Calls", new JournalEntry("Call with Erica"));
            Assert.Empty(session.Complete().Failures);
        }

        using var pst = PstFile.Open(path);
        var folder = Folder(pst, "Calls");
        Assert.Equal("IPF.Journal", folder.ContainerClass);
        var entry = Assert.Single(folder.EnumerateMessages());
        Assert.Equal(("IPM.Activity", "Call with Erica"), (entry.MessageClass, entry.Subject));
    }

    private sealed class JournalEntry(string subject) : IPstItem
    {
        public string ContainerClass => ContainerClasses.Journal;

        public MessageItem ToMessageItem() => new() { MessageClass = "IPM.Activity", Subject = subject };
    }

    [Fact]
    public void A_folder_that_holds_mail_and_Deleted_Items_keep_what_they_are()
    {
        var path = _dir.File("mixed.pst");
        using (var session = Pst.Create(path))
        {
            session.AddMessage("Inbox", StoreWriterTests.Mail("Mail", read: true));
            session.Add("Inbox", Appointment());
            session.Add("Deleted Items", Contact());
            session.SetSpecialFolder("Mail", SpecialFolder.Inbox);
            session.Add("Mail", new TaskItem { Subject = "Task" });
            session.Complete();
        }

        // Before, the Inbox became a calendar, Deleted Items a contacts folder, the folder of the role a task list.
        using var pst = PstFile.Open(path);
        Assert.Null(Folder(pst, "Inbox").ContainerClass);
        Assert.Null(Folder(pst, "Deleted Items").ContainerClass);
        Assert.Equal("IPF.Note", Folder(pst, "Mail").ContainerClass);
    }

    [Fact]
    public void The_folders_of_a_file_changed_or_copied_keep_what_they_are()
    {
        var path = _dir.File("source.pst");
        SampleStores.WriteMixed(path);
        string?[] Classes(string file)
        {
            using var pst = PstFile.Open(file);
            return [Folder(pst, "Inbox").ContainerClass, Folder(pst, "Deleted Items").ContainerClass, Folder(pst, "Archive").ContainerClass];
        }
        var before = Classes(path);

        var copy = _dir.File("copy.pst");
        using (var source = PstFile.Open(path))
        using (var session = PstExportSession.CreateCopy(source, copy))
        {
            session.Add("Deleted Items", new TaskItem { Subject = "Task" });
            session.Add("Inbox", Contact());
            session.Add("Archive", Appointment());
            Assert.Empty(session.Complete().Failures);
        }
        using (var session = PstExportSession.Update(path))
        {
            session.Add("Deleted Items", new TaskItem { Subject = "Task" });
            session.Add("Inbox", Contact());
            session.Add("Archive", Appointment());
            Assert.Empty(session.Complete().Failures);
        }

        Assert.Equal(before, Classes(copy));
        Assert.Equal(before, Classes(path));
    }

    private static PstFolder Folder(PstFile pst, string name) =>
        pst.Store.IpmSubtree!.GetFolders().Single(f => f.Name == name);
}

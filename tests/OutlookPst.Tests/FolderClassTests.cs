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
            session.AddContact("People", Contact());
            session.EnsureFolder("Meetings");
            session.AddAppointment("Meetings", Appointment());
            session.Complete();
        }

        using var pst = PstFile.Open(path);
        Assert.Equal("IPF.Contact", Folder(pst, "People").ContainerClass);
        Assert.Equal("IPF.Appointment", Folder(pst, "Meetings").ContainerClass);
    }

    [Fact]
    public void A_folder_that_holds_mail_and_Deleted_Items_keep_what_they_are()
    {
        var path = _dir.File("mixed.pst");
        using (var session = Pst.Create(path))
        {
            session.AddMessage("Inbox", StoreWriterTests.Mail("Mail", read: true));
            session.AddAppointment("Inbox", Appointment());
            session.AddContact("Deleted Items", Contact());
            session.SetSpecialFolder("Mail", SpecialFolder.Inbox);
            session.AddTask("Mail", new TaskItem { Subject = "Task" });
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
            session.AddTask("Deleted Items", new TaskItem { Subject = "Task" });
            session.AddContact("Inbox", Contact());
            session.AddAppointment("Archive", Appointment());
            Assert.Empty(session.Complete().Failures);
        }
        using (var session = PstExportSession.Update(path))
        {
            session.AddTask("Deleted Items", new TaskItem { Subject = "Task" });
            session.AddContact("Inbox", Contact());
            session.AddAppointment("Archive", Appointment());
            Assert.Empty(session.Complete().Failures);
        }

        Assert.Equal(before, Classes(copy));
        Assert.Equal(before, Classes(path));
    }

    private static PstFolder Folder(PstFile pst, string name) =>
        pst.Store.IpmSubtree!.GetFolders().Single(f => f.Name == name);
}

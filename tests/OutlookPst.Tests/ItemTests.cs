using OutlookPst.Messaging;
using OutlookPst.Tests.Support;

namespace OutlookPst.Tests;

/// <summary>
/// What contacts, appointments, tasks, notes and distribution lists have in common (<see cref="PstItem"/>): the
/// caller's mark and the dates of the item, which reach the file the same way through an export and through a folder.
/// </summary>
public sealed class ItemTests : IDisposable
{
    private static readonly DateTime Created = new(2019, 5, 6, 7, 8, 9, DateTimeKind.Utc);
    private static readonly DateTime Changed = new(2021, 2, 3, 4, 5, 6, DateTimeKind.Utc);

    private readonly TempDirectory _dir = new();

    public void Dispose() => _dir.Dispose();

    private static PstItem[] OneOfEach() =>
    [
        new ContactItem { DisplayName = "Contact" },
        new AppointmentItem { Subject = "Appointment", StartUtc = Created.AddDays(1), EndUtc = Created.AddDays(1).AddHours(1) },
        new TaskItem { Subject = "Task" },
        new NoteItem { Subject = "Note" },
        new DistributionListItem { Name = "List" },
    ];

    private static PstMessage Only(PstFile pst, string folder) =>
        pst.Store.IpmSubtree!.GetFolders().Single(f => f.Name == folder).EnumerateMessages().Single().Open();

    [Fact]
    public void An_item_is_written_with_the_dates_it_names()
    {
        var path = _dir.File("dated.pst");
        using (var session = Pst.Create(path))
        {
            foreach (var item in OneOfEach())
            {
                item.CreationTimeUtc = Created;
                item.LastModificationTimeUtc = Changed;
                session.Add(item.GetType().Name, item);
            }
            Assert.Empty(session.Complete().Failures);
        }

        using var pst = PstFile.Open(path);
        foreach (var item in OneOfEach())
        {
            var message = Only(pst, item.GetType().Name);
            Assert.Equal(Created, message.CreationTime);
            Assert.Equal(Changed, message.LastModificationTime);
        }
    }

    [Fact]
    public void An_item_that_names_no_dates_takes_the_time_it_is_added_at()
    {
        var path = _dir.File("undated.pst");
        var before = DateTime.UtcNow;
        Pst.Write(path, top =>
        {
            foreach (var item in OneOfEach()) top.AddFolder(item.GetType().Name).Add(item);
        });
        var after = DateTime.UtcNow;

        using var pst = PstFile.Open(path);
        foreach (var item in OneOfEach())
        {
            var message = Only(pst, item.GetType().Name);
            Assert.InRange(message.CreationTime!.Value, before, after);
            Assert.InRange(message.LastModificationTime!.Value, before, after);
        }
    }

    [Fact]
    public void One_date_of_an_item_can_be_named_without_the_other()
    {
        var before = DateTime.UtcNow;
        var made = new NoteItem { Subject = "Made", CreationTimeUtc = Created }.ToMessageItem();
        var changed = new NoteItem { Subject = "Changed", LastModificationTimeUtc = Changed }.ToMessageItem();

        Assert.Equal(Created, made.CreationTimeUtc);
        Assert.InRange(made.LastModificationTimeUtc, before, DateTime.UtcNow);
        Assert.InRange(changed.CreationTimeUtc, before, DateTime.UtcNow);
        Assert.Equal(Changed, changed.LastModificationTimeUtc);
    }

    [Fact]
    public void The_message_of_an_item_carries_its_tag()
    {
        foreach (var item in OneOfEach())
        {
            item.Tag = item.GetType();
            Assert.Same(item.GetType(), item.ToMessageItem().Tag);
        }
        Assert.All(OneOfEach(), item => Assert.Null(item.ToMessageItem().Tag));
    }

    [Fact]
    public void An_item_that_cannot_be_written_comes_back_with_its_tag()
    {
        var path = _dir.File("tagged.pst");
        Pst.Write(path, top => top.AddFolder("People").Add(new ContactItem { DisplayName = "There" }));

        PstExportResult result;
        using (var session = PstExportSession.Update(path, new PstUpdateOptions { CreateMissingFolders = false }))
        {
            session.Add("People", new ContactItem { DisplayName = "Written", Tag = "id-1" });
            session.Add("Nowhere", new ContactItem { DisplayName = "Refused", Tag = "id-2" });
            session.Add("Nowhere", new TaskItem { Subject = "Untagged" });
            result = session.Complete();
        }

        Assert.Equal([("Refused", (object?)"id-2"), ("Untagged", null)], result.Failures.Select(f => (f.Subject, f.Tag)));
        Assert.Equal(["There", "Written"], XstSnapshot.Read(path).SubjectsIn("People"));
    }

    [Fact]
    public void A_folder_takes_the_class_named_by_a_constant()
    {
        var path = _dir.File("classes.pst");
        using (var session = Pst.Create(path))
        {
            session.EnsureFolder("Diary", ContainerClasses.Journal);
            session.AddMessage("Mails", StoreWriterTests.Mail("Hello", read: true), ContainerClasses.Mail);
            Assert.Empty(session.Complete().Failures);
        }

        using var pst = PstFile.Open(path);
        var folders = pst.Store.IpmSubtree!.GetFolders();
        Assert.Equal("IPF.Journal", folders.Single(f => f.Name == "Diary").ContainerClass);
        Assert.Equal("IPF.Note", folders.Single(f => f.Name == "Mails").ContainerClass);
    }

    [Fact]
    public void The_constants_are_the_classes_the_items_ask_for()
    {
        Assert.Equal(
            [ContainerClasses.Contacts, ContainerClasses.Appointments, ContainerClasses.Tasks, ContainerClasses.Notes, ContainerClasses.Contacts],
            OneOfEach().Select(item => item.ContainerClass));
    }
}

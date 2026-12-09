using OutlookPst.Messaging;
using OutlookPst.Tests.Support;

namespace OutlookPst.Tests;

/// <summary>Pst.Write: a file from a tree of folders held in memory, in one call.</summary>
public sealed class PstWriteTests : IDisposable
{
    private readonly TempDirectory _dir = new();

    public void Dispose() => _dir.Dispose();

    [Fact]
    public void A_write_that_fails_leaves_no_file_and_the_file_that_was_there_as_it_was()
    {
        var path = _dir.File("mailbox.pst");
        Pst.Write(path, top => top.AddFolder("Inbox").AddMessage(StoreWriterTests.Mail("Kept", read: true)));
        var before = File.ReadAllBytes(path);

        // A message from before the first time a file can hold stops the write when the file is half written.
        Assert.ThrowsAny<ArgumentException>(() => Pst.Write(path, top =>
        {
            var inbox = top.AddFolder("Inbox");
            inbox.AddMessage(StoreWriterTests.Mail("Written first", read: true));
            inbox.AddMessage(new MessageItem { Subject = "Too old", DeliveryTimeUtc = new DateTime(1500, 1, 1, 0, 0, 0, DateTimeKind.Utc) });
        }));

        Assert.Equal(before, File.ReadAllBytes(path));
        Assert.Equal(["mailbox.pst"], Directory.GetFiles(_dir.Path).Select(Path.GetFileName));

        var fresh = _dir.File("fresh.pst");
        Assert.ThrowsAny<ArgumentException>(() => Pst.Write(fresh, top =>
            top.AddFolder("Inbox").AddMessage(new MessageItem { Subject = "Too old", DeliveryTimeUtc = new DateTime(1500, 1, 1, 0, 0, 0, DateTimeKind.Utc) })));
        Assert.False(File.Exists(fresh));
        Assert.Equal(["mailbox.pst"], Directory.GetFiles(_dir.Path).Select(Path.GetFileName));
    }

    [Fact]
    public void A_write_replaces_the_file_that_was_there()
    {
        var path = _dir.File("mailbox.pst");
        Pst.Write(path, top => top.AddFolder("Inbox").AddMessage(StoreWriterTests.Mail("First", read: true)));
        Pst.Write(path, top => top.AddFolder("Inbox").AddMessage(StoreWriterTests.Mail("Second", read: true)));

        Assert.Equal(["Second"], XstSnapshot.Read(path).SubjectsIn("Inbox"));
        Assert.Equal(["mailbox.pst"], Directory.GetFiles(_dir.Path).Select(Path.GetFileName));
    }

    [Fact]
    public void A_Deleted_Items_at_the_top_is_the_one_of_the_store()
    {
        var path = _dir.File("deleted.pst");
        Pst.Write(path, top =>
        {
            top.AddFolder("Deleted Items").AddMessage(StoreWriterTests.Mail("Thrown away", read: true));
            top.AddFolder("Projects").AddFolder("Deleted Items").AddMessage(StoreWriterTests.Mail("A folder of its own", read: true));
        });

        using var pst = PstFile.Open(path);
        var deleted = Assert.Single(pst.Store.IpmSubtree!.GetFolders(), f => f.Name == "Deleted Items");
        Assert.Equal(SpecialFolder.DeletedItems, deleted.SpecialFolder);
        Assert.Equal(["Thrown away"], deleted.EnumerateMessages().Select(m => m.Subject));
        var inProjects = pst.Store.IpmSubtree!.GetFolders().Single(f => f.Name == "Projects").GetFolders().Single();
        Assert.Equal(["A folder of its own"], inProjects.EnumerateMessages().Select(m => m.Subject));
        Assert.Empty(StoreConsistency.Problems(pst));
    }
}

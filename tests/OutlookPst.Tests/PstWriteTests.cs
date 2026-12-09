using OutlookPst.Ltp;
using OutlookPst.Messaging;
using OutlookPst.Ndb;
using OutlookPst.Tests.Support;

namespace OutlookPst.Tests;

/// <summary>Pst.Write: a file from a tree of folders held in memory, in one call.</summary>
public sealed class PstWriteTests : IDisposable
{
    private readonly TempDirectory _dir = new();

    public void Dispose() => _dir.Dispose();

    [Theory]
    [InlineData(1)]
    [InlineData(401)] // several regions of the allocation maps, and blocks that end off a page boundary
    public void A_written_file_marks_as_used_only_the_space_that_its_blocks_and_pages_use(int messages)
    {
        var path = _dir.File($"marks-{messages}.pst");
        Pst.Write(path, top =>
        {
            var inbox = top.AddFolder("Inbox");
            for (int i = 0; i < messages; i++)
                inbox.AddMessage(new MessageItem { Subject = $"Message {i}", Body = new string('x', 2000 + i) });
        });

        using var pst = PstFile.Open(path);
        Assert.True(messages == 1 || (long)pst.Header.IbFileEof > 2L * Foundation.PstConstants.AMapSpan);
        Assert.Empty(NdbConsistency.Problems(pst));
    }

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

    [Fact]
    public void Every_heap_of_a_written_file_is_laid_out_as_Outlook_lays_it_out()
    {
        // A message whose values fill some 150 pages of its heap, past the pages 8 and 136, which note how full
        // the 128 pages are that they start; one with more small values than the 2047 a page can name; and a
        // folder whose tables are written page by page.
        static byte[] Value(int i, int length) => Enumerable.Range(0, length).Select(k => (byte)(i * 31 + k)).ToArray();
        var large = new MessageItem { Subject = "Large values" };
        for (int i = 0; i < 300; i++) large.Properties.Add(Property.Binary((ushort)(0x6600 + i), Value(i, 3000)));
        var many = new MessageItem { Subject = "Many values" };
        for (int i = 0; i < 2500; i++) many.Properties.Add(Property.Binary((ushort)(0x6600 + i), Value(i, 1)));
        var path = _dir.File("heaps.pst");
        Pst.Write(path, top =>
        {
            var inbox = top.AddFolder("Inbox");
            inbox.AddMessage(large);
            inbox.AddMessage(many);
            for (int i = 0; i < 1000; i++) inbox.AddMessage(new MessageItem { Subject = $"Message {i} " + new string('x', 100) });
        });

        // Every page as Outlook writes it: a full block but the last one, the map right after the items, at most
        // 2047 of them, and how full it is noted where the heap notes it.
        using var pst = PstFile.Open(path);
        int heaps = 0, mostPages = 0;
        void Check(Node node)
        {
            var data = node.ReadData();
            if (data.BlockCount > 0 && data.ReadBlock(0) is { Length: >= 12 } first && first[2] == HeapOnNodeBuilder.HnSignature)
            {
                var pages = TableConsistency.Pages(node);
                Assert.Empty(TableConsistency.HeapProblems(node, asWeWrite: true, levelsOf: Enumerable.Range(0, pages.Count)).Select(p => $"{node.Nid}: {p}"));
                Assert.All(pages, page => Assert.InRange(page.Items.Count, 1, 2047));
                heaps++;
                mostPages = Math.Max(mostPages, pages.Count);
            }
            foreach (var id in node.SubnodeIds)
                if (node.TryGetSubnode(id, out var subnode)) Check(subnode);
        }
        foreach (var entry in pst.Nodes.EnumerateNodes()) Check(pst.GetNode(entry.Nid));
        Assert.True(heaps > 10, $"{heaps} heaps");
        Assert.True(mostPages > 136, $"The largest heap has {mostPages} pages.");
        Assert.Empty(NdbConsistency.Problems(pst));

        // And every value reads back.
        var messages = pst.Store.IpmSubtree!.GetFolders().Single(f => f.Name == "Inbox").EnumerateMessages().ToList();
        Assert.Equal(1002, messages.Count);
        var readLarge = messages.Single(m => m.Subject == "Large values").Open();
        for (int i = 0; i < 300; i++) Assert.Equal(Value(i, 3000), readLarge.Properties.Get((ushort)(0x6600 + i)).GetBinary());
        var readMany = messages.Single(m => m.Subject == "Many values").Open();
        for (int i = 0; i < 2500; i++) Assert.Equal(Value(i, 1), readMany.Properties.Get((ushort)(0x6600 + i)).GetBinary());
    }
}

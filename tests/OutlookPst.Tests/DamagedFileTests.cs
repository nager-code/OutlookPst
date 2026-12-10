using System.Buffers.Binary;
using OutlookPst.Foundation;
using OutlookPst.Inspection;
using OutlookPst.Ltp;
using OutlookPst.Messaging;
using OutlookPst.Ndb;
using OutlookPst.Tests.Support;

namespace OutlookPst.Tests;

/// <summary>
/// Damaged and prepared files. Whatever the bytes, the reader must end, and it may only report the damage as a
/// <see cref="PstFormatException"/> or a <see cref="PstValueTooLargeException"/>: no other exception, no endless loop,
/// no allocation the file asks for without having the bytes.
/// </summary>
public sealed class DamagedFileTests : IDisposable
{
    private readonly TempDirectory _dir = new();

    public void Dispose() => _dir.Dispose();

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task Random_damage_is_reported_and_nothing_else(bool verifyChecksums)
    {
        var path = _dir.File("mixed.pst");
        SampleStores.WriteMixed(path);
        await RandomDamage(await File.ReadAllBytesAsync(path, TestContext.Current.CancellationToken), verifyChecksums, runs: 300);
    }

    [Fact]
    public async Task Random_damage_to_an_Outlook_file_is_reported_and_nothing_else()
    {
        var bytes = await File.ReadAllBytesAsync(await TestFiles.DistributionList(), TestContext.Current.CancellationToken);
        await RandomDamage(bytes, verifyChecksums: false, runs: 200);
    }

    [Fact]
    public async Task Random_damage_to_an_OST_with_compressed_blocks_is_reported_and_nothing_else()
    {
        var bytes = await File.ReadAllBytesAsync(await TestFiles.Ost2013(), TestContext.Current.CancellationToken);
        await RandomDamage(bytes, verifyChecksums: false, runs: 40);
    }

    [Fact]
    public async Task Random_damage_to_an_ANSI_file_with_cyclic_encoding_is_reported_and_nothing_else()
    {
        var original = _dir.File("mixed.pst");
        SampleStores.WriteMixed(original);
        var ansi = _dir.File("mixed-ansi.pst");
        NdbRewriter.Rewrite(original, ansi, PstFormat.Ansi, BlockEncoding.Cyclic);
        await RandomDamage(await File.ReadAllBytesAsync(ansi, TestContext.Current.CancellationToken), verifyChecksums: false, runs: 200);
    }

    [Fact]
    public void A_file_cut_short_is_reported()
    {
        var path = _dir.File("mixed.pst");
        SampleStores.WriteMixed(path);
        var bytes = File.ReadAllBytes(path);

        foreach (int length in new[] { 0, 1, 100, 563, 564, 4096, bytes.Length / 2, bytes.Length - 1 })
            ReadToTheEnd(bytes.AsSpan(0, length).ToArray(), verifyChecksums: true, $"cut to {length} bytes");
    }

    [Fact]
    public void A_file_that_is_no_PST_is_refused()
    {
        var notPst = new byte[4096];
        "%PDF-1.7"u8.CopyTo(notPst);
        var ex = Assert.Throws<PstFormatException>(() => PstFile.Open(new MemoryStream(notPst)));
        Assert.Contains("not a PST", ex.Message, StringComparison.OrdinalIgnoreCase);
        Assert.Throws<PstFormatException>(() => PstFile.Open(new MemoryStream()));
    }

    [Fact]
    public void A_list_that_names_one_block_again_and_again_is_reported()
    {
        // The way a file of a few kilobytes claims an attachment of 4 GB: every entry of a list of data blocks
        // names the same block, and the total is what that adds up to.
        var path = _dir.File("mixed.pst");
        SampleStores.WriteMixed(path);
        var bytes = File.ReadAllBytes(path);
        var options = new PstReadOptions { VerifyChecksums = false };
        BlockEntry list;
        using (var pst = PstFile.Open(new MemoryStream(bytes), options: options))
        {
            list = pst.Nodes.EnumerateBlocks().First(b => b.Bid.IsInternal && pst.Nodes.ReadBlock(b) is [0x01, 0x01, ..]);
            Assert.Equal(100_000, pst.Nodes.ReadData(list.Bid).Length);
        }

        var block = bytes.AsSpan((int)list.Offset, list.StoredSize);
        int count = System.Buffers.Binary.BinaryPrimitives.ReadUInt16LittleEndian(block.Slice(2));
        Assert.True(count > 2);
        for (int i = 1; i < count; i++) block.Slice(8, 8).CopyTo(block.Slice(8 + i * 8));
        System.Buffers.Binary.BinaryPrimitives.WriteUInt32LittleEndian(block.Slice(4), (uint)(count * 8176));

        using var damaged = PstFile.Open(new MemoryStream(bytes), options: options);
        var ex = Assert.Throws<PstFormatException>(() => damaged.Nodes.ReadData(list.Bid));
        Assert.Contains("more than once", ex.Message);
    }

    [Fact]
    public void Subnode_lists_that_name_one_list_again_and_again_are_not_copied_without_end()
    {
        // Four lists of 340 entries, each entry naming the list below: 340 to the third paths lead to the last list,
        // from a file of a few kilobytes. Copied as named, that would be 39 million lists of 8 KB.
        var path = WriteNodes("shared-lists.pst", ndb =>
        {
            var data = ndb.AddBlock([1, 2, 3]);
            var below = new Bid(0);
            for (int level = 0; level < 4; level++)
            {
                var entries = Enumerable.Range(0, SubnodeBlockBuilder.MaxSlEntries)
                    .Select(i => new SlEntry(new Nid(NidType.Attachment, (uint)(i + 1)), data, below)).ToList();
                below = ndb.AddBlock(SubnodeBlockBuilder.BuildSlBlock(entries), isInternal: true);
            }
            ndb.AddNode(new Nid(NidType.NormalMessage, 1), data, below, Nid.RootFolder);
        });

        using var source = PstFile.Open(path);
        var node = source.Nodes.EnumerateNodes().Single();
        using var target = new PstOutputStream(new MemoryStream());
        var copier = new NodeCopier(source.Nodes, new NdbWriter(target));
        var ex = Assert.Throws<PstFormatException>(() => copier.CopyNode(node));
        Assert.Contains("more than once below one node", ex.Message);
        // A list named once below each of two nodes is copied for each of them.
        var single = WriteNodes("one-list-two-nodes.pst", ndb =>
        {
            var data = ndb.AddBlock([1, 2, 3]);
            var list = ndb.AddBlock(SubnodeBlockBuilder.BuildSlBlock([new SlEntry(new Nid(NidType.Attachment, 1), data, new Bid(0))]), isInternal: true);
            ndb.AddNode(new Nid(NidType.NormalMessage, 1), data, list, Nid.RootFolder);
            ndb.AddNode(new Nid(NidType.NormalMessage, 2), data, list, Nid.RootFolder);
        });
        using var shared = PstFile.Open(single);
        var again = new NodeCopier(shared.Nodes, new NdbWriter(new PstOutputStream(new MemoryStream())));
        foreach (var each in shared.Nodes.EnumerateNodes()) again.CopyNode(each);
        Assert.Equal(12, again.BytesCopied);
    }

    [Fact]
    public void Subnode_lists_nested_deeper_than_any_message_are_not_copied()
    {
        var path = WriteNodes("deep-lists.pst", ndb =>
        {
            var data = ndb.AddBlock([1, 2, 3]);
            var below = new Bid(0);
            for (int level = 0; level < 1000; level++)
                below = ndb.AddBlock(SubnodeBlockBuilder.BuildSlBlock([new SlEntry(new Nid(NidType.Attachment, 1), data, below)]), isInternal: true);
            ndb.AddNode(new Nid(NidType.NormalMessage, 1), data, below, Nid.RootFolder);
        });

        using var source = PstFile.Open(path);
        var copier = new NodeCopier(source.Nodes, new NdbWriter(new PstOutputStream(new MemoryStream())));
        var ex = Assert.Throws<PstFormatException>(() => copier.CopyNode(source.Nodes.EnumerateNodes().Single()));
        Assert.Contains("nest too deep", ex.Message);
    }

    [Fact]
    public void Folders_that_a_damaged_file_puts_in_a_ring_are_walked_to_an_end()
    {
        var path = _dir.File("ring.pst");
        using (var session = Pst.Create(path))
        {
            session.AddMessage(FolderPath.FromNames("A", "B", "C"), StoreWriterTests.Mail("Mail", read: true));
            Assert.Empty(session.Complete().Failures);
        }
        Nid a, b, c;
        using (var pst = PstFile.Open(path))
        {
            var folder = pst.Store.IpmSubtree!.GetFolders().Single(f => f.Name == "A");
            a = folder.Nid;
            b = Assert.Single(folder.GetFolders()).Nid;
            c = Assert.Single(Assert.Single(folder.GetFolders()).GetFolders()).Nid;
        }

        // C lists what A lists, B, which C is in; and the file puts A below C.
        using (var file = PstExportSession.InPlaceFile.Open(path, handle => new UpdateTarget(handle, ownsHandle: false)))
        {
            var nodes = file.File.Nodes;
            Assert.True(nodes.TryFindNode(new Nid(NidType.HierarchyTable, a.Index), out var tableOfA));
            file.Updater.AddReference(tableOfA.DataBid);
            file.Updater.AddReference(tableOfA.SubnodeBid);
            file.Updater.AddNode(new Nid(NidType.HierarchyTable, c.Index), tableOfA.DataBid, tableOfA.SubnodeBid, c);
            Assert.True(nodes.TryFindNode(a, out var folderA));
            file.Updater.KeepNode(folderA, c);
            file.Updater.Commit();
        }

        using (var pst = PstFile.Open(path))
        {
            // A walk down the tree ends: B is below A, C below B, and B is not below C again.
            int Count(PstFolder folder) => 1 + folder.GetFolders().Sum(Count);
            var top = pst.Store.IpmSubtree!;
            var folderA = top.GetFolders().Single(f => f.Name == "A");
            Assert.Equal(3, Count(folderA));
            Assert.Empty(Assert.Single(Assert.Single(folderA.GetFolders()).GetFolders()).GetFolders());
            Assert.True(Count(top) > 3);

            // From C as the file has it, B is below C, and C is not below B.
            var folderC = pst.Store.GetFolder(c);
            Assert.Equal(b, Assert.Single(folderC.GetFolders()).Nid);
            Assert.Equal(2, Count(folderC));

            // A walk up the tree is told that it would not end.
            foreach (var nid in new[] { a, b, c })
                Assert.Contains("ring", Assert.Throws<PstFormatException>(() => pst.Store.GetFolder(nid).Parent).Message);
            Assert.Equal(top.Nid, top.GetFolders().Single(f => f.Name == "A").Parent!.Nid);
        }
    }

    [Fact]
    public void Nodes_that_all_name_the_same_data_are_not_copied_past_four_times_the_file()
    {
        // 3000 nodes name one data tree of 100 blocks, 800 KB: a file of 1 MB whose copy would write 2.4 GB. A copy
        // stops at four times the size of the file and 64 MB more.
        var path = WriteNodes("shared-data.pst", ndb =>
        {
            var block = new byte[8000];
            var blocks = Enumerable.Range(0, 100).Select(_ => ndb.AddBlock(block)).ToList();
            var tree = DataTreeBuilder.BuildFromWrittenBlocks(ndb, blocks, blocks.Select(_ => block.Length).ToList());
            for (uint i = 1; i <= 3000; i++) ndb.AddNode(new Nid(NidType.NormalMessage, i), tree, new Bid(0), Nid.RootFolder);
        });

        using var source = PstFile.Open(path);
        long length = new FileInfo(path).Length;
        Assert.True(length < 2 << 20, $"The file has {length} bytes.");
        var copied = _dir.File("copy.pst");
        using var output = new PstOutputStream(new FileStream(copied, FileMode.Create, FileAccess.ReadWrite));
        var copier = new NodeCopier(source.Nodes, new NdbWriter(output));
        int nodes = 0;
        var ex = Assert.Throws<PstFormatException>(() =>
        {
            foreach (var node in source.Nodes.EnumerateNodes())
            {
                copier.CopyNode(node);
                nodes++;
            }
        });
        Assert.Contains("four times the size of the file", ex.Message);
        Assert.True(copier.BytesCopied <= length * 4 + (64 << 20), $"{copier.BytesCopied} bytes were copied.");
        Assert.InRange(nodes, 10, 3000 - 1);
    }

    // A file of nothing but blocks and nodes: the node database, without a store above it.
    private string WriteNodes(string name, Action<NdbWriter> fill)
    {
        var path = _dir.File(name);
        using (var output = new PstOutputStream(new FileStream(path, FileMode.Create, FileAccess.ReadWrite)))
        {
            var writer = new NdbWriter(output);
            fill(writer);
            writer.Finalize();
        }
        return path;
    }

    [Fact]
    public void A_list_of_lists_that_names_one_list_again_and_again_is_reported_before_it_is_read_out()
    {
        // A list of lists names one list 1021 times, and that list names one block 1021 times, all in two blocks of
        // 8 KB. Read out first and checked after, that is a million look-ups and 32 MB of entries on a Unicode
        // file, and 3.5 GB on an OST, whose lists hold eight times as many.
        Bid top = default;
        var path = WriteNodes("list-of-lists.pst", ndb =>
        {
            var data = ndb.AddBlock([1, 2, 3, 4, 5, 6, 7, 8]);
            var list = ndb.AddBlock(DataList(level: 1, total: 0, Enumerable.Repeat(data, 1021)), isInternal: true);
            top = ndb.AddBlock(DataList(level: 2, total: uint.MaxValue, Enumerable.Repeat(list, 1021)), isInternal: true);
            ndb.AddNode(new Nid(NidType.NormalMessage, 1), top, new Bid(0), Nid.RootFolder);
        });

        using var pst = PstFile.Open(path);
        long before = GC.GetAllocatedBytesForCurrentThread();
        var ex = Assert.Throws<PstFormatException>(() => pst.Nodes.ReadData(top));
        long allocated = GC.GetAllocatedBytesForCurrentThread() - before;
        Assert.Contains("more than once", ex.Message);
        Assert.True(allocated < 1 << 20, $"Reading the list took {allocated} bytes.");
    }

    [Fact]
    public void Data_that_names_a_block_or_a_list_twice_is_not_changed_in_place()
    {
        // The file gives a block one reference for each list that names it. Kept in one place and given new content
        // in the other, the block lost two references and got one: it was given up while the new list named it.
        Bid blockTwice = default, listTwice = default, blockInTwoLists = default;
        var path = WriteNodes("named-twice.pst", ndb =>
        {
            var a = ndb.AddBlock([1, 2, 3, 4, 5, 6, 7, 8]);
            var b = ndb.AddBlock([9, 10, 11, 12, 13, 14, 15, 16]);
            blockTwice = ndb.AddBlock(DataList(level: 1, total: 24, [a, b, a]), isInternal: true);
            var both = ndb.AddBlock(DataList(level: 1, total: 16, [a, b]), isInternal: true);
            var onlyA = ndb.AddBlock(DataList(level: 1, total: 8, [a]), isInternal: true);
            listTwice = ndb.AddBlock(DataList(level: 2, total: 32, [both, both]), isInternal: true);
            blockInTwoLists = ndb.AddBlock(DataList(level: 2, total: 24, [both, onlyA]), isInternal: true);
            ndb.AddNode(new Nid(NidType.NormalMessage, 1), blockTwice, new Bid(0), Nid.RootFolder);
            ndb.AddNode(new Nid(NidType.NormalMessage, 2), listTwice, new Bid(0), Nid.RootFolder);
            ndb.AddNode(new Nid(NidType.NormalMessage, 3), blockInTwoLists, new Bid(0), Nid.RootFolder);
        });

        using var pst = PstFile.Open(path);
        foreach (var (root, what) in new[] { (blockTwice, "names block"), (listTwice, "names list"), (blockInTwoLists, "names block") })
        {
            var ex = Assert.Throws<PstFormatException>(() => new DataTreeChange(pst.Nodes, root));
            Assert.Contains(what, ex.Message);
            Assert.Contains("more than once", ex.Message);
        }
    }

    [Fact]
    public void A_block_the_file_counts_too_few_references_for_is_kept_when_they_are_counted()
    {
        // Two nodes share each of the first two blocks, which the file counts as referred to once, as a damaged file
        // or another program can have them; the third counts more references than it has. The first node goes.
        Bid shared = default, untouched = default, tooHigh = default;
        string Write(string name) => WriteNodes(name, ndb =>
        {
            shared = ndb.AddBlock([1, 2, 3, 4, 5, 6, 7, 8]);
            untouched = ndb.AddBlock([9, 10, 11, 12]);
            tooHigh = ndb.AddBlock([13, 14], isInternal: false, refCount: 9);
            ndb.AddNode(new Nid(NidType.NormalMessage, 1), shared, new Bid(0), Nid.RootFolder);
            ndb.AddNode(new Nid(NidType.NormalMessage, 2), shared, new Bid(0), Nid.RootFolder);
            ndb.AddNode(new Nid(NidType.NormalMessage, 3), untouched, new Bid(0), Nid.RootFolder);
            ndb.AddNode(new Nid(NidType.NormalMessage, 4), untouched, new Bid(0), Nid.RootFolder);
            ndb.AddNode(new Nid(NidType.NormalMessage, 5), tooHigh, new Bid(0), Nid.RootFolder);
        });
        void DeleteFirst(string path, bool verify, int tooLow)
        {
            using var file = PstExportSession.InPlaceFile.Open(path, handle => new UpdateTarget(handle, ownsHandle: false), verify);
            Assert.Equal(tooLow, file.Updater.BlocksCountedTooLow);
            file.Updater.DeleteNode(new Nid(NidType.NormalMessage, 1));
            file.Updater.Commit();
        }

        // Taken at its word, the count lets the shared block go while the second node still names it.
        var trusted = Write("trusted.pst");
        DeleteFirst(trusted, verify: false, tooLow: 0);
        using (var pst = PstFile.Open(trusted))
            Assert.False(pst.Nodes.TryFindBlock(shared, out _));

        // Counted, it stays, and both counts that were too low are put right; the one too high stays.
        var counted = Write("counted.pst");
        DeleteFirst(counted, verify: true, tooLow: 2);
        using (var pst = PstFile.Open(counted))
        {
            Assert.Equal(new byte[] { 1, 2, 3, 4, 5, 6, 7, 8 }, pst.Nodes.ReadData(shared).ToArray());
            Assert.True(pst.Nodes.TryFindBlock(shared, out var a));
            Assert.Equal(2, a.RefCount);
            Assert.True(pst.Nodes.TryFindBlock(untouched, out var b));
            Assert.Equal(3, b.RefCount);
            Assert.True(pst.Nodes.TryFindBlock(tooHigh, out var c));
            Assert.Equal(9, c.RefCount);
        }
    }

    [Fact]
    public void A_change_in_place_gives_up_no_space_beyond_the_end_the_file_had()
    {
        // Space past the old end is space the change took for what it writes: given up, it would be marked free.
        var path = WriteNodes("space.pst", ndb =>
            ndb.AddNode(new Nid(NidType.NormalMessage, 1), ndb.AddBlock([1, 2, 3, 4, 5, 6, 7, 8]), new Bid(0), Nid.RootFolder));
        using var pst = PstFile.Open(path);
        var space = new SpaceMap(pst.Nodes);
        long taken;
        do taken = space.Allocate(PstConstants.MaxBlockSize, page: false);
        while (taken < space.InitialFileEnd);

        Assert.Throws<PstFormatException>(() => space.Release(taken, PstConstants.MaxBlockSize));
        Assert.Throws<PstFormatException>(() => space.Release(space.InitialFileEnd - 64, 128));
        space.Release(space.InitialFileEnd - 64, 64);
    }

    // An XBLOCK or XXBLOCK (MS-PST 2.2.2.8.3.2) naming the given blocks.
    private static byte[] DataList(int level, uint total, IEnumerable<Bid> ids)
    {
        var list = ids.ToList();
        var bytes = new byte[8 + list.Count * 8];
        bytes[0] = 0x01;
        bytes[1] = (byte)level;
        BinaryPrimitives.WriteUInt16LittleEndian(bytes.AsSpan(2), (ushort)list.Count);
        BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan(4), total);
        for (int i = 0; i < list.Count; i++) BinaryPrimitives.WriteUInt64LittleEndian(bytes.AsSpan(8 + i * 8), list[i].Value);
        return bytes;
    }

    [Fact]
    public void A_damaged_header_is_found_by_its_checksum()
    {
        var path = _dir.File("mixed.pst");
        SampleStores.WriteMixed(path);
        var bytes = File.ReadAllBytes(path);
        bytes[300] ^= 0x01; // inside both CRCs, outside every field the reader uses

        Assert.Throws<PstFormatException>(() => PstFile.Open(new MemoryStream(bytes)));
        using var pst = PstFile.Open(new MemoryStream(bytes), options: new PstReadOptions { VerifyChecksums = false });
        Assert.NotEmpty(PstWalker.Walk(pst));
    }

    [Fact]
    public void A_damaged_block_is_found_by_its_checksum()
    {
        var path = _dir.File("mixed.pst");
        SampleStores.WriteMixed(path);
        BlockEntry block;
        using (var pst = PstFile.Open(path))
            block = pst.Nodes.EnumerateBlocks().First(b => !b.Bid.IsInternal && b.Size > 100);
        var bytes = File.ReadAllBytes(path);
        bytes[block.Offset + 50] ^= 0x40;

        using (var pst = PstFile.Open(new MemoryStream(bytes)))
        {
            var ex = Assert.Throws<PstFormatException>(() => pst.Nodes.ReadBlock(block.Bid));
            Assert.Equal(block.Offset, ex.Offset);
        }
        using (var pst = PstFile.Open(new MemoryStream(bytes), options: new PstReadOptions { VerifyChecksums = false }))
            Assert.Equal(block.Size, pst.Nodes.ReadBlock(block.Bid).Length);
    }

    [Fact]
    public void A_B_tree_page_that_points_to_itself_is_reported()
    {
        var path = _dir.File("large.pst");
        SampleStores.WriteLarge(path);
        var bytes = File.ReadAllBytes(path);
        var root = ReadHeader(bytes).BrefNbt;
        Assert.True(bytes[root.Ib + 491] > 0, "The node B-tree of the large store has more than one level.");

        // The second entry of the root (key, BID, IB) points to the root itself.
        var entry = bytes.AsSpan((int)root.Ib + 24);
        BinaryPrimitives.WriteUInt64LittleEndian(entry[8..], root.Bid.Value);
        BinaryPrimitives.WriteUInt64LittleEndian(entry[16..], root.Ib);
        FixPageCrc(bytes, root.Ib);

        using var pst = PstFile.Open(new MemoryStream(bytes));
        Assert.Throws<PstFormatException>(() => pst.Nodes.EnumerateNodes().Count());
        // A search does not remember the pages it read: the level of the page tells it went in a circle.
        ulong key = BinaryPrimitives.ReadUInt64LittleEndian(entry);
        var ex = Assert.Throws<PstFormatException>(() => pst.Nodes.TryFindNode(new Nid((uint)key), out _));
        Assert.Contains("level", ex.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void A_B_tree_page_reached_twice_is_reported()
    {
        var path = _dir.File("large.pst");
        SampleStores.WriteLarge(path);
        var bytes = File.ReadAllBytes(path);
        var root = ReadHeader(bytes).BrefNbt;
        int count = bytes[root.Ib + 488];
        Assert.True(count >= 2);

        // The last entry of the root points to the page of the first: same level, but that page is read twice.
        var first = bytes.AsSpan((int)root.Ib, 24);
        var last = bytes.AsSpan((int)root.Ib + (count - 1) * 24, 24);
        first[8..].CopyTo(last[8..]);
        FixPageCrc(bytes, root.Ib);

        using var pst = PstFile.Open(new MemoryStream(bytes));
        Assert.Throws<PstFormatException>(() => pst.Nodes.EnumerateNodes().Count());
    }

    [Fact]
    public void A_page_with_another_ID_than_its_reference_is_reported()
    {
        var path = _dir.File("large.pst");
        SampleStores.WriteLarge(path);
        var bytes = File.ReadAllBytes(path);
        var root = ReadHeader(bytes).BrefBbt;
        BinaryPrimitives.WriteUInt64LittleEndian(bytes.AsSpan((int)root.Ib + 504), root.Bid.Value + 4);

        using var pst = PstFile.Open(new MemoryStream(bytes), options: new PstReadOptions { VerifyChecksums = false });
        Assert.Throws<PstFormatException>(() => pst.Nodes.EnumerateBlocks().Count());
    }

    [Fact]
    public void A_data_tree_that_claims_more_bytes_than_its_blocks_hold_is_reported()
    {
        var path = _dir.File("large.pst");
        SampleStores.WriteLarge(path);
        BlockEntry xxblock;
        using (var pst = PstFile.Open(path))
        {
            var attachment = Assert.Single(ReaderRoundTripTests.Attachments(ReaderRoundTripTests.FindMessage(pst, "Big", "Large attachment")));
            var value = attachment.Get(PropertyTags.AttachDataBinary);
            Assert.True(value.IsInSubnode);
            Assert.True(pst.Nodes.TryFindBlock(attachment.Node.GetSubnode(value.SubnodeNid).DataBid, out xxblock));
        }

        var bytes = File.ReadAllBytes(path);
        Assert.Equal(2, bytes[xxblock.Offset + 1]); // an XXBLOCK: btype, cLevel, cEnt, lcbTotal, then BIDs
        BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan((int)xxblock.Offset + 4), uint.MaxValue);
        FixBlockCrc(bytes, xxblock);

        using (var pst = PstFile.Open(new MemoryStream(bytes)))
        {
            var ex = Assert.ThrowsAny<IOException>(() => pst.Nodes.ReadData(xxblock.Bid));
            Assert.True(PstWalker.IsReportedDamage(ex), ex.ToString());
        }
    }

    [Fact]
    public void A_subnode_index_that_points_to_itself_is_reported()
    {
        var path = _dir.File("large.pst");
        SampleStores.WriteLarge(path);
        BlockEntry siblock;
        using (var pst = PstFile.Open(path))
            Assert.True(pst.Nodes.TryFindBlock(ReaderRoundTripTests.FindMessage(pst, "Big", "Many attachments").SubnodeBid, out siblock));

        var bytes = File.ReadAllBytes(path);
        Assert.Equal(1, bytes[siblock.Offset + 1]); // an SIBLOCK: header of 8 bytes, then entries of NID and BID
        BinaryPrimitives.WriteUInt64LittleEndian(bytes.AsSpan((int)siblock.Offset + 8 + 16 + 8), siblock.Bid.Value);
        FixBlockCrc(bytes, siblock);

        using var pst2 = PstFile.Open(new MemoryStream(bytes));
        var message = ReaderRoundTripTests.FindMessage(pst2, "Big", "Many attachments");
        Assert.Throws<PstFormatException>(() => message.SubnodeIds.Count);

        var loop = Assert.Single(pst2.CreateReport().Findings, f => f.Code == "subnode-loop");
        Assert.Equal(PstFindingSeverity.Error, loop.Severity);
        Assert.Contains($"0x{siblock.Bid.Value & ~Bid.ReservedMask:X}", loop.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void A_message_attached_to_itself_is_read_to_a_depth_and_no_further_and_reported()
    {
        var path = _dir.File("mixed.pst");
        SampleStores.WriteMixed(path);
        var bytes = File.ReadAllBytes(path);
        using (var pst = PstFile.Open(path))
        {
            // The message in Inbox/Projects carries one message as attachment. Its entry in the attachment's list of
            // subnodes is made to point to the data and subnodes of the outer message, which so is attached to itself.
            var summary = Inbox(pst).GetFolders().Single().EnumerateMessages().Single();
            Assert.True(pst.Nodes.TryGetNode(summary.Nid, out var outer));
            var attachment = summary.Open().GetAttachments().Single();
            var inner = attachment.OpenMessage().Node;
            Assert.True(pst.Nodes.TryFindBlock(outer.GetSubnode(attachment.Nid).SubnodeBid, out var list));
            Assert.Equal(0, bytes[list.Offset + 1]); // an SLBLOCK: header of 8 bytes, then entries of NID, data and subnodes
            int count = BinaryPrimitives.ReadUInt16LittleEndian(bytes.AsSpan((int)list.Offset + 2));
            int patched = 0;
            for (int i = 0; i < count; i++)
            {
                int at = (int)list.Offset + 8 + i * 24;
                if ((uint)BinaryPrimitives.ReadUInt64LittleEndian(bytes.AsSpan(at)) != inner.Nid.Value) continue;
                BinaryPrimitives.WriteUInt64LittleEndian(bytes.AsSpan(at + 8), outer.DataBid.Value);
                BinaryPrimitives.WriteUInt64LittleEndian(bytes.AsSpan(at + 16), outer.SubnodeBid.Value);
                patched++;
            }
            Assert.Equal(1, patched);
            FixBlockCrc(bytes, list);
        }

        using var damaged = PstFile.Open(new MemoryStream(bytes));
        var message = Inbox(damaged).GetFolders().Single().EnumerateMessages().Single().Open();
        int depth = 0;
        var stop = Assert.Throws<PstFormatException>(() =>
        {
            for (; depth < 1000; depth++)
            {
                message = message.GetAttachments().Single().OpenMessage();
                Assert.Equal("Fwd: Original question", message.Subject);
            }
        });
        Assert.Equal(100, depth);
        Assert.Contains("more than 100 deep", stop.Message, StringComparison.Ordinal);

        var report = damaged.CreateReport();
        var loop = Assert.Single(report.Findings, f => f.Code == "subnode-loop");
        Assert.Equal(PstFindingSeverity.Error, loop.Severity);
        Assert.Equal(PstReportVerdict.Damaged, report.Verdict);
    }

    private static PstFolder Inbox(PstFile pst) => pst.Store.IpmSubtree!.GetFolders().Single(f => f.Name == "Inbox");

    [Fact]
    public void A_heap_item_outside_its_block_is_reported()
    {
        var path = _dir.File("mixed.pst");
        SampleStores.WriteMixed(path);
        BlockEntry block;
        using (var pst = PstFile.Open(path))
            block = pst.Nodes.TryFindBlock(pst.GetNode(Nid.MessageStore).DataBid, out var e) ? e : throw new InvalidOperationException();

        var bytes = File.ReadAllBytes(path);
        int ibHnpm = BinaryPrimitives.ReadUInt16LittleEndian(bytes.AsSpan((int)block.Offset));
        // The end of the first allocation moves far behind the end of the block.
        BinaryPrimitives.WriteUInt16LittleEndian(bytes.AsSpan((int)block.Offset + ibHnpm + 6), 0xFFF0);
        FixBlockCrc(bytes, block);

        using var pst2 = PstFile.Open(new MemoryStream(bytes));
        Assert.Throws<PstFormatException>(() => pst2.ReadPropertyContext(Nid.MessageStore));
    }

    [Fact]
    public void A_name_to_ID_map_whose_stream_has_another_type_is_reported()
    {
        var path = _dir.File("mixed.pst");
        SampleStores.WriteMixed(path);
        BlockEntry block;
        using (var pst = PstFile.Open(path))
        {
            Assert.True(pst.NamedProperties.Count > 0);
            var node = pst.GetNode(Nid.NameToIdMap);
            Assert.Equal(1, node.ReadData().BlockCount);
            block = node.ReadData().GetBlockEntry(0);
        }

        // The record of the GUID stream in the property context: key 0x0002, type binary (0x0102), becomes an integer.
        var bytes = File.ReadAllBytes(path);
        var data = bytes.AsSpan((int)block.Offset, block.Size);
        ReadOnlySpan<byte> record = [0x02, 0x00, 0x02, 0x01];
        int at = data.IndexOf(record);
        Assert.True(at >= 0 && data[(at + 1)..].IndexOf(record) < 0, "The record is found once.");
        data[at + 2] = 0x03;
        data[at + 3] = 0x00;
        FixBlockCrc(bytes, block);

        using var damaged = PstFile.Open(new MemoryStream(bytes));
        Assert.Throws<PstFormatException>(() => damaged.NamedProperties);
    }

    [Fact]
    public void A_name_to_ID_map_whose_entries_all_name_one_long_name_keeps_it_once()
    {
        // 32768 entries name one name of 16 KB. Read for each entry, that was 512 MB of strings from a map of 280 KB.
        var strings = NameStream(16 * 1024);
        var path = WriteNameToIdMap("one-name.pst", Enumerable.Range(0, 0x8000).Select(i => (0u, (ushort)i)), strings);

        using var pst = PstFile.Open(path);
        long before = GC.GetAllocatedBytesForCurrentThread();
        var map = pst.NamedProperties;
        long allocated = GC.GetAllocatedBytesForCurrentThread() - before;
        Assert.Equal(0x8000, map.Count);
        Assert.Single(map.Entries.Select(e => e.Value).Distinct());
        Assert.True(map.TryGetName(0xFFFF, out var last) && last.Name!.Length == 8 * 1024 - 2);
        Assert.True(allocated < 32 << 20, $"Reading the map took {allocated} bytes.");
    }

    [Fact]
    public void A_name_to_ID_map_whose_names_overlap_is_reported_once()
    {
        // Every fourth byte of the string stream starts a name of 32 KB, so 8000 entries could name 8000 names of
        // 32 KB in a stream of 64 KB. Names have places of their own; these overlap.
        var strings = new byte[64 * 1024];
        for (int i = 0; i < strings.Length; i += 4) BinaryPrimitives.WriteUInt32LittleEndian(strings.AsSpan(i), 0x8000);
        var path = WriteNameToIdMap("overlapping-names.pst", Enumerable.Range(0, 8000).Select(i => ((uint)i * 4, (ushort)i)), strings);

        using var pst = PstFile.Open(path);
        var ex = Assert.Throws<PstFormatException>(() => pst.NamedProperties);
        Assert.Contains("overlap", ex.Message);
        // The map is not read again each time it is asked for.
        Assert.Same(ex, Assert.Throws<PstFormatException>(() => pst.NamedProperties));
    }

    // A string stream of the name-to-ID map holding one name of the given length in bytes.
    private static byte[] NameStream(int length)
    {
        var bytes = new byte[4 + length];
        BinaryPrimitives.WriteUInt32LittleEndian(bytes, (uint)length - 4);
        bytes.AsSpan(4, length - 4).Fill((byte)'A');
        return bytes;
    }

    // A file with nothing but a name-to-ID map, whose entries give string names at the offsets given, under PS_MAPI.
    private string WriteNameToIdMap(string name, IEnumerable<(uint Offset, ushort Index)> names, byte[] strings)
    {
        var entries = new List<byte>();
        foreach (var (offset, index) in names)
        {
            var entry = new byte[8];
            BinaryPrimitives.WriteUInt32LittleEndian(entry, offset);
            BinaryPrimitives.WriteUInt16LittleEndian(entry.AsSpan(4), (1 << 1) | 1);
            BinaryPrimitives.WriteUInt16LittleEndian(entry.AsSpan(6), index);
            entries.AddRange(entry);
        }
        var content = new PropertyContextBuilder()
            .Add(Property.Binary(PropertyTags.NameidStreamGuid, []))
            .Add(Property.Binary(PropertyTags.NameidStreamEntry, entries.ToArray()))
            .Add(Property.Binary(PropertyTags.NameidStreamString, strings))
            .Build();
        return WriteNodes(name, ndb =>
        {
            var data = DataTreeBuilder.BuildFromBlocks(ndb, content.MainBlocks);
            var subnodes = content.Subnodes.Select(sn => new SlEntry(sn.Nid, DataTreeBuilder.Build(ndb, sn.Data!), new Bid(0))).ToList();
            ndb.AddNode(Nid.NameToIdMap, data, subnodes.Count > 0 ? SubnodeBlockBuilder.Build(ndb, subnodes) : new Bid(0), new Nid(0));
        });
    }

    [Fact]
    public void A_table_whose_rows_are_too_short_for_their_ID_is_reported()
    {
        var path = _dir.File("mixed.pst");
        SampleStores.WriteMixed(path);
        BlockEntry block;
        using (var pst = PstFile.Open(path))
        {
            var data = pst.GetNode(new Nid(NidType.HierarchyTable, pst.Store.IpmSubtree!.Nid.Index)).ReadData();
            Assert.Equal(1, data.BlockCount);
            block = data.GetBlockEntry(0);
        }

        // The TCINFO, the item the heap starts from (hidUserRoot at 4, the page map at ibHnpm): no columns, and
        // rows of one byte. The layout adds up, but a row cannot hold the 4 bytes of its ID.
        var bytes = File.ReadAllBytes(path);
        var heap = bytes.AsSpan((int)block.Offset, block.Size);
        int map = BinaryPrimitives.ReadUInt16LittleEndian(heap);
        int index = (int)((BinaryPrimitives.ReadUInt32LittleEndian(heap[4..]) >> 5) & 0x7FF);
        var info = heap[BinaryPrimitives.ReadUInt16LittleEndian(heap[(map + 4 + 2 * (index - 1))..])..];
        Assert.Equal(TableContext.ClientSignature, info[0]);
        info[1] = 0;                 // cCols
        info.Slice(2, 6).Clear();    // the ends of the 4-, 2- and 1-byte columns
        BinaryPrimitives.WriteUInt16LittleEndian(info[8..], 1); // the size of a row
        FixBlockCrc(bytes, block);

        using var damaged = PstFile.Open(new MemoryStream(bytes));
        Assert.Throws<PstFormatException>(() => damaged.Store.IpmSubtree!.GetFolders());
    }

    [Fact]
    public void A_hierarchy_table_whose_rows_live_in_blocks_the_file_lacks_does_not_size_a_list_from_the_count()
    {
        // A folder's hierarchy table can claim a huge row count from the sizes its row-matrix blocks declare, while
        // none of those blocks is in the file. GetFolders must grow its list as it reads rows and report the first
        // absent row, never reserve one row's worth of capacity for every claimed row before a single row is read.
        var source = _dir.File("small.pst");
        SampleStores.WriteMixed(source);

        var s = Synth.From(source, PstFormat.Unicode);
        int leafSize = s.L.MaxBlockDataSize / 4 * 4;                        // whole 4-byte rows per block
        ulong rows = s.AddPhantomTree(leaves: 24_000, size: leafSize);      // ~49 million rows, not one block present
        var (data, sub) = s.AddLtp(RowsOnlyTable(), new[] { (0x3Fu, rows, 0UL) });
        var hierarchy = new Nid(NidType.HierarchyTable, Nid.RootFolder.Index);
        s.SetNode(hierarchy.Value, data, sub, Nid.RootFolder.Value);
        var bytes = s.Write();

        using var pst = PstFile.Open(new MemoryStream(bytes));
        Assert.True(pst.ReadTableContext(hierarchy).RowCount > 40_000_000, "the table must claim far more rows than the file holds");

        // The thread's own allocation, not the process's: GetFolders runs here, so tests on other threads do not count.
        long before = GC.GetAllocatedBytesForCurrentThread();
        var ex = Record.Exception(() => pst.Store.RootFolder.GetFolders());
        long allocated = GC.GetAllocatedBytesForCurrentThread() - before;

        Assert.IsType<PstFormatException>(ex);
        // The old code took the list's capacity from the row count: ~49 M * 8 bytes is about 390 MB, asked for before
        // a single row had been read. Growing the list from empty allocates a few kilobytes before the first row fails.
        Assert.True(allocated < 16_000_000, $"GetFolders allocated {allocated:N0} bytes, as if it had sized a list from the claimed row count.");
    }

    /// <summary>A table heap without columns: rows of 4 bytes (only their IDs) whose row matrix lies in subnode 0x3F.</summary>
    private static LtpContent RowsOnlyTable()
    {
        var hn = new HeapOnNodeBuilder(TableContext.ClientSignature);
        var bth = hn.Add(new byte[] { BTreeOnHeap.HeaderType, 4, 4, 0, 0, 0, 0, 0 });
        var info = new byte[TableInfo.Size];
        info[0] = TableContext.ClientSignature;
        for (int i = 0; i < 4; i++) BinaryPrimitives.WriteUInt16LittleEndian(info.AsSpan(2 + 2 * i), 4); // rgib: rows of 4 bytes
        BinaryPrimitives.WriteUInt32LittleEndian(info.AsSpan(10), bth.Value);
        BinaryPrimitives.WriteUInt32LittleEndian(info.AsSpan(14), 0x3F);                                 // hnidRows: subnode
        hn.UserRoot = hn.Add(info);
        return new LtpContent(hn.Build(), Array.Empty<LtpSubnode>());
    }

    [Fact]
    public void A_table_whose_rows_are_larger_than_the_limit_for_values_is_reported_before_they_are_read()
    {
        // The rows of a table are counted from the sizes of their blocks, which a file can claim without having
        // them: an OST of 10 MB can claim 4 GB of rows. They are held to the limit a value is held to.
        var path = _dir.File("many.pst");
        Pst.Write(path, top =>
        {
            var folder = top.AddFolder("Many");
            for (int i = 0; i < 2000; i++) folder.AddMessage(new MessageItem { Subject = $"Message {i}" });
        });
        long heap, rows;
        using (var pst = PstFile.Open(path))
        {
            var folder = pst.Store.IpmSubtree!.GetFolders().Single(f => f.Name == "Many");
            Assert.Equal(2000, folder.EnumerateMessages().Count());
            var table = pst.ReadTableContext(new Nid(NidType.ContentsTable, folder.Nid.Index));
            heap = table.Node.ReadData().Length;
            rows = (long)table.RowCount * table.RowSize;
        }
        // A limit the heap of the table, and every other value of the file, keeps to, and its rows do not.
        long limit = heap + 1024;
        Assert.True(rows > limit, $"The heap of the table has {heap} bytes, its rows {rows}.");

        using var limited = PstFile.Open(path, new PstReadOptions { MaxValueLength = limit });
        var many = limited.Store.IpmSubtree!.GetFolders().Single(f => f.Name == "Many");
        var ex = Assert.Throws<PstValueTooLargeException>(() => many.EnumerateMessages().First());
        Assert.True(ex.Length > limit && ex.Length != heap, $"The value is {ex.Length} bytes.");
    }

    [Fact]
    public void A_folder_a_hierarchy_table_lists_twice_is_one_subfolder()
    {
        var path = _dir.File("mixed.pst");
        SampleStores.WriteMixed(path);
        BlockEntry block;
        int count;
        using (var pst = PstFile.Open(path))
        {
            count = pst.Store.IpmSubtree!.GetFolders().Count;
            var data = pst.GetNode(new Nid(NidType.HierarchyTable, pst.Store.IpmSubtree!.Nid.Index)).ReadData();
            Assert.Equal(1, data.BlockCount);
            block = data.GetBlockEntry(0);
        }
        Assert.True(count >= 2, $"The sample has {count} folders at the top.");

        // The second row gets the ID of the first.
        var bytes = File.ReadAllBytes(path);
        var heap = bytes.AsSpan((int)block.Offset, block.Size);
        var info = HeapItem(heap, BinaryPrimitives.ReadUInt32LittleEndian(heap[4..]));
        int rowSize = BinaryPrimitives.ReadUInt16LittleEndian(info[8..]);
        var rows = HeapItem(heap, BinaryPrimitives.ReadUInt32LittleEndian(info[14..]));
        rows[..4].CopyTo(rows[rowSize..]);
        FixBlockCrc(bytes, block);

        using var damaged = PstFile.Open(new MemoryStream(bytes));
        var folders = damaged.Store.IpmSubtree!.GetFolders();
        Assert.Equal(count - 1, folders.Count);
        Assert.Equal(folders.Count, folders.Select(f => f.Nid).Distinct().Count());
    }

    // An item of a heap of one block (MS-PST 2.3.1): the page map at ibHnpm gives where each item starts and ends.
    private static Span<byte> HeapItem(Span<byte> heap, uint hid)
    {
        int map = BinaryPrimitives.ReadUInt16LittleEndian(heap);
        int index = (int)((hid >> 5) & 0x7FF);
        int start = BinaryPrimitives.ReadUInt16LittleEndian(heap[(map + 4 + 2 * (index - 1))..]);
        int end = BinaryPrimitives.ReadUInt16LittleEndian(heap[(map + 4 + 2 * index)..]);
        return heap[start..end];
    }

    [Theory]
    [InlineData(0x41469240FFFFFFFFUL)] // 2958465.9999999995 days: rounds to the end of the year 9999
    [InlineData(0x4146924100000000UL)] // 2958466 days: after the year 9999
    [InlineData(0x7FF8000000000000UL)] // not a number
    public void An_application_time_past_the_year_9999_is_reported(ulong bits)
    {
        var bytes = BitConverter.GetBytes(bits);
        var path = _dir.File("apptime.pst");
        Pst.Write(path, top =>
        {
            var message = new MessageItem { Subject = "When" };
            message.Properties.Add(new Property(0x6700, PropertyType.AppTime, bytes));
            message.Properties.Add(new Property(0x6701, PropertyType.MultipleAppTime, [.. BitConverter.GetBytes(45000.5), .. bytes]));
            top.AddFolder("Times").AddMessage(message);
        });

        using var pst = PstFile.Open(path);
        var properties = pst.Store.IpmSubtree!.GetFolders().Single(f => f.Name == "Times").EnumerateMessages().Single().Open().Properties;
        Assert.True(properties.TryGetValue(0x6700, out var single));
        Assert.True(properties.TryGetValue(0x6701, out var multiple));
        Assert.Throws<PstFormatException>(() => single.GetDateTime());
        Assert.Throws<PstFormatException>(() => multiple.GetDateTimeArray());
        Assert.Throws<PstFormatException>(() => single.ToObject());
    }

    [Fact]
    public async Task A_compressed_block_zlib_cannot_read_is_reported()
    {
        var bytes = await File.ReadAllBytesAsync(await TestFiles.Ost2013(), TestContext.Current.CancellationToken);
        var options = new PstReadOptions { VerifyChecksums = false };
        BlockEntry block;
        using (var pst = PstFile.Open(new MemoryStream(bytes), options: options))
            block = pst.Nodes.EnumerateBlocks().First(b => b.IsCompressed);

        // A zlib header that asks for a preset dictionary (FDICT): zlib answers with an error code of its own,
        // not with "invalid data".
        Assert.Equal(0x78, bytes[block.Offset]);
        bytes[block.Offset + 1] = 0xBB;

        using var damaged = PstFile.Open(new MemoryStream(bytes), options: options);
        Assert.Throws<PstFormatException>(() => damaged.Nodes.ReadBlock(block));
    }

    /// <summary>
    /// Damages a file in many ways, one after the other, and reads each to the end. <c>OUTLOOKPST_DAMAGE_FACTOR</c>
    /// multiplies the number of runs, for a longer search than the test suite makes.
    /// </summary>
    private static async Task RandomDamage(byte[] original, bool verifyChecksums, int runs)
    {
        int factor = int.TryParse(Environment.GetEnvironmentVariable("OUTLOOKPST_DAMAGE_FACTOR"), out int f) && f > 0 ? f : 1;
        runs *= factor;
        var random = new Random(4711);
        var task = Task.Run(() =>
        {
            for (int run = 0; run < runs; run++)
            {
                var bytes = (byte[])original.Clone();
                int changes = 1 + random.Next(8);
                var where = new List<int>();
                for (int i = 0; i < changes; i++)
                {
                    // Half of the changes go to the first 64 KB, where the header, the B-trees of small files and
                    // the first blocks are.
                    int at = random.Next(2) == 0 ? random.Next(Math.Min(bytes.Length, 65536)) : random.Next(bytes.Length);
                    bytes[at] = random.Next(3) switch { 0 => (byte)random.Next(256), 1 => (byte)(bytes[at] ^ (1 << random.Next(8))), _ => 0xFF };
                    where.Add(at);
                }
                ReadToTheEnd(bytes, verifyChecksums, $"run {run}, bytes changed at {string.Join(", ", where)}");
            }
        }, TestContext.Current.CancellationToken);

        var finished = await Task.WhenAny(task, Task.Delay(TimeSpan.FromMinutes(5 * factor), TestContext.Current.CancellationToken));
        Assert.True(finished == task, "Reading damaged files did not end.");
        await task;
    }

    private static void ReadToTheEnd(byte[] bytes, bool verifyChecksums, string what)
    {
        var options = new PstReadOptions { VerifyChecksums = verifyChecksums, MaxValueLength = 64 * 1024 * 1024 };
        try
        {
            using var pst = PstFile.Open(new MemoryStream(bytes), options: options);
            PstWalker.Walk(pst);
            _ = pst.NamedProperties.Count;
            ReaderSnapshot.Read(pst);
        }
        catch (Exception ex) when (PstWalker.IsReportedDamage(ex))
        {
        }
        catch (Exception ex)
        {
            Assert.Fail($"{what}: {ex}");
        }

        // The messaging API, from a fresh start: it goes on past the damage it finds.
        try
        {
            using var pst = PstFile.Open(new MemoryStream(bytes), options: options);
            ApiWalker.Walk(pst);
        }
        catch (Exception ex) when (PstWalker.IsReportedDamage(ex))
        {
        }
        catch (Exception ex)
        {
            Assert.Fail($"{what}, messaging API: {ex}");
        }
    }

    private static PstHeader ReadHeader(byte[] bytes) => HeaderReader.Read(bytes.AsSpan(0, HeaderReader.ReadSize), verifyChecksums: true);

    // Unicode page: trailer at 496 (ptype, ptypeRepeat, wSig, dwCRC, bid); the CRC covers the 496 bytes before it.
    private static void FixPageCrc(byte[] bytes, ulong ib) =>
        BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan((int)ib + 500), Crc.Compute(bytes.AsSpan((int)ib, 496)));

    // Unicode block: trailer at the end of its span (cb, wSig, dwCRC, bid); the CRC covers the cb bytes of data.
    private static void FixBlockCrc(byte[] bytes, BlockEntry block)
    {
        long trailer = block.Offset + (block.StoredSize + 16 + 63) / 64 * 64 - 16;
        Assert.Equal(block.StoredSize, BinaryPrimitives.ReadUInt16LittleEndian(bytes.AsSpan((int)trailer)));
        BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan((int)trailer + 4), Crc.Compute(bytes.AsSpan((int)block.Offset, block.StoredSize)));
    }

    [Fact]
    public void A_folder_whose_hierarchy_table_lists_itself_is_not_its_own_subfolder_so_a_walk_down_ends()
    {
        var path = _dir.File("folder-cycle.pst");
        Pst.Write(path, top => top.AddFolder("A").AddFolder("Sub"));

        // Point folder A's hierarchy table at its parent's, so A lists A as a subfolder: a walk that follows
        // subfolders would otherwise go round for ever (a recursive one until it overflows the stack).
        var bytes = File.ReadAllBytes(path);
        uint a, parentTable, aTable;
        using (var pst = PstFile.Open(new MemoryStream(bytes)))
        {
            var top = pst.Store.IpmSubtree!;
            a = top.GetFolders().Single(f => f.Name == "A").Nid.Value;
            parentTable = new Nid(NidType.HierarchyTable, top.Nid.Index).Value;
            aTable = new Nid(NidType.HierarchyTable, new Nid(a).Index).Value;
        }
        ulong parentData = 0;
        var entries = new List<(int Page, int Offset)>();
        for (int page = 0x4400; page + 512 <= bytes.Length; page += 512)
        {
            if (bytes[page + 496] != (byte)PageType.Nbt || bytes[page + 497] != (byte)PageType.Nbt || bytes[page + 491] != 0) continue;
            for (int i = 0; i < bytes[page + 488]; i++)
            {
                uint nid = BinaryPrimitives.ReadUInt32LittleEndian(bytes.AsSpan(page + i * 32));
                if (nid == parentTable) parentData = BinaryPrimitives.ReadUInt64LittleEndian(bytes.AsSpan(page + i * 32 + 8));
                if (nid == aTable) entries.Add((page, page + i * 32));
            }
        }
        Assert.NotEqual(0UL, parentData);
        var (p, o) = Assert.Single(entries);
        BinaryPrimitives.WriteUInt64LittleEndian(bytes.AsSpan(o + 8), parentData);
        BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan(p + 500), Crc.Compute(bytes.AsSpan(p, 496)));
        File.WriteAllBytes(path, bytes);

        using var file = PstFile.Open(path);
        var folder = file.Store.IpmSubtree!.GetFolders().Single(f => f.Name == "A");
        // A lists what its parent lists, itself among them. A folder that is the one listing it or above it is left
        // out, so A is not its own subfolder, and a walk down every subfolder comes to an end.
        Assert.DoesNotContain(folder.GetFolders(), f => f.Nid == folder.Nid);
        int seen = 0;
        var pending = new Stack<PstFolder>([file.Store.IpmSubtree!]);
        while (pending.Count > 0)
        {
            Assert.True(++seen < 1000, "the walk down the folders does not end");
            foreach (var child in pending.Pop().GetFolders()) pending.Push(child);
        }
    }

}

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
        Assert.Equal(64, depth);
        Assert.Contains("64 levels", stop.Message, StringComparison.Ordinal);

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
    public void A_folder_whose_hierarchy_table_lists_itself_stops_with_a_format_error_instead_of_descending_without_end()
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
        int depth = 0;
        Assert.Throws<PstFormatException>(() =>
        {
            while (depth < 100_000)
            {
                folder = folder.GetFolders().Single(f => f.Name == "A");
                depth++;
            }
        });
        // It stopped at the depth limit, after descending into A again and again, not after an unbounded walk.
        Assert.True(depth > 200 && depth <= PstConstants.MaxFolderDepth, $"the walk went {depth} deep before it stopped");
    }

}

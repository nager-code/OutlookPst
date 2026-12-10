using System.Buffers.Binary;
using System.Text;
using OutlookPst.Foundation;
using OutlookPst.Ltp;
using OutlookPst.Messaging;
using OutlookPst.Ndb;
using OutlookPst.Tests.Support;

namespace OutlookPst.Tests;

/// <summary>
/// A table of a file that is changed in place: rows are added, taken out and given other values. The table then
/// holds the rows it should, its index finds every one of them, the pages of its heap are laid out as Outlook
/// lays them out, and of the blocks it had nearly all stay where they are.
/// </summary>
public sealed class TableChangeTests : IDisposable
{
    private static readonly Nid TableNid = new(NidType.ContentsTable, 0x7000);
    private static readonly uint Subject = TableContextBuilder.Tag(PropertyTags.Subject, PropertyType.String);
    private static readonly uint Size = TableContextBuilder.Tag(PropertyTags.MessageSize, PropertyType.Integer32);
    private static readonly uint Time = TableContextBuilder.Tag(PropertyTags.MessageDeliveryTime, PropertyType.Time);

    // With these columns a row takes 25 bytes: 327 rows fill a block, and 447 row IDs an item of the index.
    private const int RowsPerBlock = 327;
    private const int RecordsPerItem = 447;

    private readonly TempDirectory _dir = new();
    private HashSet<string>? _knownProblems;

    public void Dispose() => _dir.Dispose();

    private sealed record Row(uint Id, Dictionary<uint, byte[]> Cells);

    private static Row RowOf(int i, int subjectLength = -1)
    {
        var cells = new Dictionary<uint, byte[]> { [Size] = BitConverter.GetBytes(i * 3) };
        // Now and then a row without a subject, with an empty one, or without a time.
        if (i % 11 != 3)
        {
            string subject = subjectLength >= 0 ? new string((char)('a' + i % 26), subjectLength) : i % 13 == 5 ? "" : $"Message {i} about the report";
            cells[Subject] = Encoding.Unicode.GetBytes(subject);
        }
        if (i % 5 != 0) cells[Time] = BitConverter.GetBytes(SampleStores.March.AddMinutes(i).ToFileTimeUtc());
        return new Row(new Nid(NidType.NormalMessage, (uint)(0x10000 + i)).Value, cells);
    }

    private static List<Row> Rows(int from, int count) => Enumerable.Range(from, count).Select(i => RowOf(i)).ToList();

    public static TheoryData<int, int[]> Additions => new()
    {
        { 200, [1] },                          // the last block of the rows and the last item of the index grow
        { RowsPerBlock - 1, [1, 1, 1] },       // the block of the rows gets full, then a second one begins
        { RowsPerBlock, [1] },                 // a full last block becomes a block in the middle
        { RecordsPerItem - 1, [1, 1, 1] },     // the one item of the index gets full, then a level above it begins
        { RecordsPerItem, [1] },
        { 2 * RecordsPerItem, [1, 500] },      // the last item of two is full
        { 1000, [700, 1, 2000] },              // many rows at once, over several blocks and items
        { 150, [RowsPerBlock * 3 - 150] },     // ends with a block that is exactly full
    };

    [Theory]
    [MemberData(nameof(Additions))]
    public void Rows_added_to_a_table_are_at_its_end_and_found_through_its_index(int before, int[] added)
    {
        var rows = Rows(0, before);
        var path = FileWith(rows);
        AssertTable(path, rows, null);

        foreach (int count in added)
        {
            var blocksBefore = Blocks(path);
            var more = Rows(rows.Count, count);
            Assert.True(Append(path, more));
            rows.AddRange(more);
            AssertTable(path, rows, blocksBefore);
        }
    }

    [Fact]
    public void A_table_whose_header_does_not_add_up_is_not_changed_in_place()
    {
        // TCINFO has the 4-byte cells end after the 2-byte ones. The reader refuses such a table, and the change in
        // place, which reads the header with it, gives it up too: the table would be written as a whole, which
        // reads it and says what is wrong.
        var path = FileWith(Rows(0, 200), damage: (block, info) =>
            BinaryPrimitives.WriteUInt16LittleEndian(block.AsSpan(info + 2), (ushort)(BinaryPrimitives.ReadUInt16LittleEndian(block.AsSpan(info + 4)) + 1)));
        using (var pst = PstFile.Open(path))
            Assert.Contains("row layout", Assert.Throws<PstFormatException>(() => pst.ReadTableContext(TableNid)).Message);
        Assert.False(Append(path, Rows(200, 1)));
    }

    [Fact]
    public void A_table_whose_list_of_row_blocks_names_a_block_twice_is_not_changed_in_place()
    {
        // The list of the blocks of the rows names its first block in place of its second, and says the bytes that
        // adds up to. Reading the data refuses such a list, and the change in place, which reads the lists with
        // the same checks, gives the table up.
        var path = FileWith(Rows(0, 1000), rowData: (updater, rows, rowSize) =>
        {
            int perBlock = RowsPerBlock * rowSize;
            var blocks = new List<byte[]>();
            for (int at = 0; at < rows.Length; at += perBlock)
            {
                // As the writer has them: every block but the last one full.
                var block = new byte[at + perBlock < rows.Length ? PstConstants.MaxBlockDataSize : rows.Length - at];
                rows.AsSpan(at, Math.Min(perBlock, rows.Length - at)).CopyTo(block);
                blocks.Add(block);
            }
            var bids = blocks.Select(block => updater.AddBlock(block)).ToList();
            bids[1] = bids[0];
            uint total = (uint)(blocks.Sum(b => b.Length) - blocks[1].Length + blocks[0].Length);
            return updater.AddBlock(DataTreeBuilder.BuildXBlock(bids, total, level: 1), isInternal: true);
        });
        using (var pst = PstFile.Open(path))
            Assert.Contains("more than once", Assert.Throws<PstFormatException>(() => pst.ReadTableContext(TableNid)).Message);
        Assert.False(Append(path, Rows(1000, 1)));
    }

    [Fact]
    public void A_row_added_to_a_large_table_leaves_nearly_all_of_its_blocks_where_they_are()
    {
        var rows = Rows(0, 30000);
        var path = FileWith(rows);
        var before = Blocks(path);
        long lengthBefore = new FileInfo(path).Length;

        var more = Rows(rows.Count, 1);
        Assert.True(Append(path, more));
        rows.AddRange(more);

        var after = AssertTable(path, rows, before);
        Assert.True(before.Heap.Count > 100 && before.Rows.Count > 90, $"The table has {before.Heap.Count} blocks of heap and {before.Rows.Count} of rows.");
        Assert.True(after.Heap.Intersect(before.Heap).Count() >= before.Heap.Count - 3,
            $"Of {before.Heap.Count} blocks of the heap, {after.Heap.Intersect(before.Heap).Count()} stayed.");
        Assert.Equal(before.Rows.Count - 1, after.Rows.Intersect(before.Rows).Count());
        Assert.Equal(lengthBefore, new FileInfo(path).Length);
    }

    [Fact]
    public void A_heap_of_one_block_grows_into_several_and_a_list_of_blocks_into_a_list_of_lists()
    {
        // Rows without values in the heap: the heap is one block, with the index of the rows and little else.
        var rows = Enumerable.Range(0, 150).Select(i => RowOf(i, subjectLength: 0)).ToList();
        var path = FileWith(rows);
        Assert.Single(Blocks(path).Heap);
        var more = Enumerable.Range(150, 100).Select(i => RowOf(i, subjectLength: 300)).ToList();
        Assert.True(Append(path, more));
        rows.AddRange(more);
        Assert.True(AssertTable(path, rows, null).Heap.Count > 5);

        // A heap of nearly as many blocks as one list names, and then of more.
        rows = Enumerable.Range(0, 28500).Select(i => RowOf(i, subjectLength: 140)).ToList();
        path = FileWith(rows, "lists.pst");
        var before = Blocks(path);
        Assert.InRange(before.Heap.Count, 900, 1021);
        more = Enumerable.Range(rows.Count, 5000).Select(i => RowOf(i, subjectLength: 140)).ToList();
        Assert.True(Append(path, more));
        rows.AddRange(more);
        var after = AssertTable(path, rows, before);
        Assert.True(after.Heap.Count > 1040, $"The heap has {after.Heap.Count} blocks.");
        Assert.True(after.Heap.Intersect(before.Heap).Count() >= before.Heap.Count - 4);

        // And one more row to the heap under a list of lists: the first list stays as it is.
        before = after;
        more = [RowOf(rows.Count)];
        Assert.True(Append(path, more));
        rows.AddRange(more);
        after = AssertTable(path, rows, before);
        Assert.True(after.Heap.Intersect(before.Heap).Count() >= before.Heap.Count - 3);
    }

    [Fact]
    public void A_table_with_more_subnodes_than_one_list_holds_takes_rows()
    {
        // Every subject is too large for the heap and lies in a subnode of its own: more than an SLBLOCK lists.
        var rows = Enumerable.Range(0, 400).Select(i => RowOf(i * 11 + 1, subjectLength: 2000)).ToList();
        for (int i = 0; i < rows.Count; i++) rows[i] = new Row(RowOf(i).Id, rows[i].Cells);
        var path = FileWith(rows);
        using (var pst = PstFile.Open(path))
        {
            var node = pst.GetNode(TableNid);
            Assert.True(node.SubnodeIds.Count > SubnodeBlockBuilder.MaxSlEntries);
            Assert.Equal(1, pst.Nodes.ReadBlock(node.SubnodeBid)[1]);
        }

        var more = Rows(rows.Count, 3);
        Assert.True(Append(path, more));
        rows.AddRange(more);
        AssertTable(path, rows, null);
        using var after = PstFile.Open(path);
        Assert.Equal(1, after.Nodes.ReadBlock(after.GetNode(TableNid).SubnodeBid)[1]);
    }

    [Fact]
    public void Many_small_additions_keep_the_table_whole_and_its_heap_without_waste()
    {
        var random = new Random(7);
        var rows = Rows(0, 400);
        var path = FileWith(rows);
        for (int round = 0; round < 150; round++)
        {
            var blocksBefore = Blocks(path);
            var more = new List<Row>();
            int count = random.Next(10) == 0 ? random.Next(50, 400) : random.Next(1, 6);
            // Subjects of every length the heap takes, so that the pages fill in many ways.
            for (int i = 0; i < count; i++)
                more.Add(RowOf(rows.Count + i, random.Next(8) == 0 ? random.Next(0, 1790) : random.Next(0, 60)));
            Assert.True(Append(path, more));
            rows.AddRange(more);
            if (round % 10 == 9 || round < 20) AssertTable(path, rows, blocksBefore);
        }
        AssertTable(path, rows, null);

        // The room the additions left unused: what is kept for the end of the index to grow into, and little more.
        using var pst = PstFile.Open(path);
        var pages = TableConsistency.Pages(pst.GetNode(TableNid));
        long free = pages.Take(pages.Count - 1).Sum(p => (long)p.Length - p.MapEnd);
        long used = pages.Sum(p => (long)p.MapEnd);
        Assert.True(free < used / 10, $"Of {used} bytes of heap in {pages.Count} pages, {free} more lie unused.");
    }

    [Fact]
    public void An_index_whose_top_item_is_full_gets_a_level_more()
    {
        // 447 items of 447 row IDs under one item that names them all.
        var rows = Rows(0, RecordsPerItem * RecordsPerItem);
        var path = FileWith(rows);
        Assert.Equal(1, IndexLevels(path));

        foreach (int count in new[] { 1, 1, 3000 })
        {
            var blocksBefore = Blocks(path);
            var more = Rows(rows.Count, count);
            Assert.True(Append(path, more));
            rows.AddRange(more);
            AssertTable(path, rows, blocksBefore);
            Assert.Equal(2, IndexLevels(path));
        }
    }

    [Fact]
    public void Changes_that_cannot_be_made_where_the_table_is_are_refused_and_nothing_is_written()
    {
        // A table with few rows keeps them in its heap: it is written as a whole.
        var small = FileWith(Rows(0, 20), "small.pst");
        byte[] smallBefore = File.ReadAllBytes(small);
        Assert.False(Append(small, Rows(20, 1)));
        Assert.False(Apply(small, t => t.Remove(RowOf(3).Id)));
        Assert.Equal(smallBefore, File.ReadAllBytes(small));

        var rows = Rows(0, 600);
        // The subject of one row is too large for the heap and lies in a subnode of its own.
        rows[100] = new Row(rows[100].Id, RowOf(100, subjectLength: 2000).Cells);
        var path = FileWith(rows);
        byte[] before = File.ReadAllBytes(path);

        // A row with an ID the table has.
        Assert.False(Append(path, [RowOf(300)]));
        Assert.False(Append(path, [RowOf(599)]));
        // A column the table does not have, or has for values of another size.
        var other = RowOf(600);
        other.Cells[TableContextBuilder.Tag(PropertyTags.Importance, PropertyType.Integer32)] = BitConverter.GetBytes(1);
        Assert.False(Append(path, [other]));
        var wider = RowOf(600);
        wider.Cells.Remove(Size);
        wider.Cells[TableContextBuilder.Tag(PropertyTags.MessageSize, PropertyType.Integer64)] = BitConverter.GetBytes(1L);
        Assert.False(Append(path, [wider]));
        Assert.False(Apply(path, t => t.Change(rows[5].Id, new Dictionary<uint, byte[]?> { [TableContextBuilder.Tag(PropertyTags.Importance, PropertyType.Integer32)] = null })));
        // A value too large for the heap needs a subnode of its own.
        Assert.False(Append(path, [RowOf(600, subjectLength: 1791)]));
        Assert.False(Apply(path, t => t.Change(rows[5].Id, new Dictionary<uint, byte[]?> { [Subject] = new byte[3582] })));
        // A row the table does not have.
        Assert.False(Apply(path, t => !t.HasRow(RowOf(600).Id) && t.HasRow(rows[599].Id) && t.Remove(RowOf(600).Id)));
        Assert.False(Apply(path, t => t.Change(RowOf(600).Id, new Dictionary<uint, byte[]?> { [Size] = new byte[4] })));
        // A change that is refused takes the changes before it with it.
        Assert.False(Append(path, [RowOf(600), RowOf(601), RowOf(601)]));
        Assert.False(Apply(path, t => t.Remove(rows[7].Id) && t.Remove(rows[7].Id)));
        Assert.Equal(before, File.ReadAllBytes(path));

        // The largest value the heap takes goes in, and the other cells of the row with the large value change.
        var largest = RowOf(601, subjectLength: 1790);
        Assert.True(Append(path, [largest]));
        rows.Add(largest);
        Assert.True(Apply(path, t => t.Change(rows[100].Id, new Dictionary<uint, byte[]?> { [Size] = BitConverter.GetBytes(77) })));
        rows[100].Cells[Size] = BitConverter.GetBytes(77);
        AssertTable(path, rows, null);

        // The last row of a table stays: a table without rows is laid out in another way.
        var gone = rows.Where(r => r != rows[100] && r != rows[5]).ToList();
        Assert.True(Apply(path, t => gone.All(r => t.Remove(r.Id))));
        var two = new List<Row>(rows);
        foreach (var row in gone) Take(two, row.Id);
        Assert.Equal(2, two.Count);
        AssertTable(path, two, null);
        before = File.ReadAllBytes(path);
        Assert.False(Apply(path, t => t.Remove(rows[5].Id) && t.Remove(rows[100].Id)));
        Assert.Equal(before, File.ReadAllBytes(path));
        Assert.True(Apply(path, t => t.Remove(rows[5].Id)));
        AssertTable(path, [rows[100]], null);
        Assert.False(Apply(path, t => t.Remove(rows[100].Id)));
    }

    // ----- rows taken out -----

    public static TheoryData<int, int[]> Removals => new()
    {
        { 600, [250] },                             // a row in the middle: the last row takes its place
        { 600, [0] },                               // the first row: the first key of the index changes
        { 600, [599] },                             // the last row: no row moves
        { 600, [598, 598, 0, 0, 300] },
        { RowsPerBlock + 1, [5] },                  // the last block of the rows goes, and one block needs no list
        { RowsPerBlock + 1, [RowsPerBlock] },
        { 2 * RowsPerBlock + 3, [0, 1, 2, 3, 4] },  // the last block goes, then the last but one gets shorter
        { RecordsPerItem + 1, [RecordsPerItem] },   // an item of the index loses its only record and is given up
        { RecordsPerItem + 1, [0] },                // the last row moves, and the record for it in the other item
        { 2 * RecordsPerItem + 5, [RecordsPerItem] }, // the first record of the second item: the level above names another key
    };

    [Theory]
    [MemberData(nameof(Removals))]
    public void Rows_taken_out_of_a_table_leave_their_places_to_its_last_rows(int before, int[] positions)
    {
        var rows = Rows(0, before);
        var path = FileWith(rows);

        // One at a time, and then all of them in one go on a table as it was.
        var model = new List<Row>(rows);
        foreach (int position in positions)
        {
            var blocksBefore = Blocks(path);
            uint id = model[position].Id;
            Assert.True(Apply(path, t => t.Remove(id) && !t.HasRow(id) && t.RowsRemoved == 1));
            Take(model, id);
            AssertTable(path, model, blocksBefore);
        }

        var again = FileWith(rows, "again.pst");
        var all = new List<Row>(rows);
        var ids = new List<uint>();
        foreach (int position in positions)
        {
            ids.Add(all[position].Id);
            Take(all, all[position].Id);
        }
        var blocks = Blocks(again);
        Assert.True(Apply(again, t => ids.All(t.Remove)));
        AssertTable(again, all, blocks);
        Assert.Equal(model.Select(r => r.Id), all.Select(r => r.Id));
    }

    [Fact]
    public void An_item_of_the_index_that_loses_all_its_rows_is_given_up_and_rows_with_its_IDs_come_back()
    {
        // Three items of the index under one: 447 row IDs, 447, and 100.
        var rows = Rows(0, 2 * RecordsPerItem + 100);
        var path = FileWith(rows);
        Assert.Equal(1, IndexLevels(path));
        int places = FreePlaces(path);

        // The item in the middle, in one go.
        var middle = rows.Skip(RecordsPerItem).Take(RecordsPerItem).ToList();
        Assert.True(Apply(path, t => middle.All(r => t.Remove(r.Id))));
        foreach (var row in middle) Take(rows, row.Id);
        AssertTable(path, rows, null);
        // Its values gave up their places in the heap, and so did the item.
        Assert.True(FreePlaces(path) > places + middle.Count(r => r.Cells.TryGetValue(Subject, out var s) && s.Length > 0));

        // The first item, row by row from its end, and then the last one but for a row: one item of one row is left.
        var first = rows.Where(r => r.Id < middle[0].Id).OrderByDescending(r => r.Id).ToList();
        Assert.True(Apply(path, t => first.All(r => t.Remove(r.Id))));
        foreach (var row in first) Take(rows, row.Id);
        AssertTable(path, rows, null);
        var rest = rows.OrderBy(r => r.Id).Skip(1).ToList();
        Assert.True(Apply(path, t => rest.All(r => t.Remove(r.Id))));
        foreach (var row in rest) Take(rows, row.Id);
        Assert.Single(rows);
        AssertTable(path, rows, null);
        Assert.Equal(1, IndexLevels(path));

        // Rows with IDs below the one that is left, with its neighbours, and above it.
        var back = first.Take(300).Concat(middle).Concat(rest.Take(50)).ToList();
        Assert.True(Apply(path, t => back.All(r => t.Add(r.Id, r.Cells))));
        rows.AddRange(back);
        AssertTable(path, rows, null);
    }

    [Fact]
    public void A_value_in_a_subnode_of_its_own_goes_with_its_row_or_when_the_row_gets_another()
    {
        // Every hundredth subject is too large for the heap and lies in a subnode of its own.
        var rows = Rows(0, 800);
        for (int i = 50; i < rows.Count; i += 100) rows[i] = new Row(rows[i].Id, RowOf(i, subjectLength: 2000 + i).Cells);
        var path = FileWith(rows);
        SortedSet<uint> Subnodes()
        {
            using var pst = PstFile.Open(path);
            var (has, named) = TableConsistency.ValueSubnodes(pst, TableNid);
            Assert.Equal(named, has);
            return has;
        }
        Assert.Equal(8, Subnodes().Count);

        // The row goes: so does the subnode. So it does when the row gets a value for the heap, an empty one, or none.
        Assert.True(Apply(path, t => t.Remove(rows[150].Id)
            && t.Change(rows[250].Id, new Dictionary<uint, byte[]?> { [Subject] = Encoding.Unicode.GetBytes("Short now") })
            && t.Change(rows[350].Id, new Dictionary<uint, byte[]?> { [Subject] = null })
            && t.Change(rows[450].Id, new Dictionary<uint, byte[]?> { [Subject] = [] })
            && t.Change(rows[550].Id, new Dictionary<uint, byte[]?> { [Size] = BitConverter.GetBytes(9) })));
        rows[250].Cells[Subject] = Encoding.Unicode.GetBytes("Short now");
        rows[350].Cells.Remove(Subject);
        rows[450].Cells[Subject] = [];
        rows[550].Cells[Size] = BitConverter.GetBytes(9);
        Take(rows, rows[150].Id);
        AssertTable(path, rows, null);
        Assert.Equal(4, Subnodes().Count);

        // A value that needs a subnode of its own is not given to a row this way.
        byte[] before = File.ReadAllBytes(path);
        Assert.False(Apply(path, t => t.Change(rows[50].Id, new Dictionary<uint, byte[]?> { [Subject] = new byte[3582] })));
        Assert.Equal(before, File.ReadAllBytes(path));

        // All of them: the list of the subnodes of the table names the rows only.
        var large = rows.Where(r => r.Cells.TryGetValue(Subject, out var subject) && subject.Length > 3580).ToList();
        Assert.Equal(4, large.Count);
        Assert.True(Apply(path, t => large.All(r => t.Remove(r.Id))));
        foreach (var row in large) Take(rows, row.Id);
        AssertTable(path, rows, null);
        Assert.Empty(Subnodes());
    }

    [Fact]
    public void A_subnode_two_rows_name_for_a_value_stays_until_both_rows_are_gone()
    {
        var rows = Rows(0, 400);
        rows[50] = new Row(rows[50].Id, RowOf(50, subjectLength: 2000).Cells);
        var path = FileWith(rows);

        // Nothing writes a table so, and no file was seen to have one: the row after is made to name the subnode
        // by hand.
        using (var file = PstExportSession.InPlaceFile.Open(path, handle => new UpdateTarget(handle, ownsHandle: false)))
        {
            var nodes = file.File.Nodes;
            Assert.True(nodes.TryFindNode(TableNid, out var node));
            var table = file.File.ReadTableContext(TableNid);
            Assert.True(table.TryGetColumn(Subject, out var column));
            var heap = HeapOnNode.Read(nodes.OpenNode(node));
            var rowsNid = new Nid(BitConverter.ToUInt32(heap.GetItem(heap.UserRoot).Span.Slice(14)));
            var data = new DataTreeChange(nodes, nodes.ReadSubnodeMap(node.SubnodeBid)[rowsNid].BidData);
            byte[] block = (byte[])data.Read(0).Clone();
            block.AsSpan(50 * table.RowSize + column.Offset, 4).CopyTo(block.AsSpan(51 * table.RowSize + column.Offset));
            data.Replace(0, block);
            Bid subnodes = SubnodeListChange.ReplaceData(nodes, file.Updater, node.SubnodeBid, rowsNid, data.Write(file.Updater));
            file.Updater.AddReference(node.DataBid);
            file.Updater.AddNode(TableNid, node.DataBid, subnodes, node.ParentNid);
            file.Updater.Commit();
        }
        rows[51].Cells[Subject] = rows[50].Cells[Subject];
        AssertTable(path, rows, null);
        int Subnodes()
        {
            using var pst = PstFile.Open(path);
            return TableConsistency.ValueSubnodes(pst, TableNid).Has.Count;
        }

        // One of the two rows goes: the other still reads its value.
        Assert.True(Apply(path, t => t.Remove(rows[50].Id)));
        Take(rows, rows[50].Id);
        AssertTable(path, rows, null);
        Assert.Equal(1, Subnodes());

        Assert.True(Apply(path, t => t.Change(rows[51].Id, new Dictionary<uint, byte[]?> { [Subject] = Encoding.Unicode.GetBytes("In the heap now") })));
        rows[51].Cells[Subject] = Encoding.Unicode.GetBytes("In the heap now");
        AssertTable(path, rows, null);
        Assert.Equal(0, Subnodes());
    }

    [Fact]
    public void Values_in_subnodes_go_from_a_table_with_more_subnodes_than_one_list_holds()
    {
        // Every subject lies in a subnode of its own: two SLBLOCKs under an SIBLOCK.
        var rows = Enumerable.Range(0, 400).Select(i => new Row(RowOf(i).Id, RowOf(i * 11 + 1, subjectLength: 2000).Cells)).ToList();
        var path = FileWith(rows);
        int Lists()
        {
            using var pst = PstFile.Open(path);
            var (has, named) = TableConsistency.ValueSubnodes(pst, TableNid);
            Assert.Equal(named, has);
            byte[] top = pst.Nodes.ReadBlock(pst.GetNode(TableNid).SubnodeBid);
            return top[1] == 0 ? 0 : BitConverter.ToUInt16(top, 2);
        }
        Assert.Equal(2, Lists());

        // Some of each list, then the first one of each, then all of the second list but the rows.
        var gone = rows.Where((_, i) => i % 7 == 3).ToList();
        Assert.True(Apply(path, t => gone.All(r => t.Remove(r.Id))));
        foreach (var row in gone) Take(rows, row.Id);
        AssertTable(path, rows, null);
        Assert.Equal(2, Lists());

        // Every row that names a subnode of the list that does not hold the rows: that list goes, and one is left
        // under the SIBLOCK.
        using (var pst = PstFile.Open(path))
        {
            var node = pst.GetNode(TableNid);
            byte[] top = pst.Nodes.ReadBlock(node.SubnodeBid);
            uint second = (uint)BitConverter.ToUInt64(top, 8 + 16);
            var heap = HeapOnNode.Read(node);
            bool rowsInSecond = BitConverter.ToUInt32(heap.GetItem(heap.UserRoot).Span.Slice(14)) >= second;
            var table = pst.ReadTableContext(TableNid);
            gone = rows.Where(r => table.TryFindRow(r.Id, out var row) && row.Values.Any(v => v.IsInSubnode && v.SubnodeNid.Value >= second != rowsInSecond)).ToList();
        }
        Assert.InRange(gone.Count, 10, rows.Count - 10);
        Assert.True(Apply(path, t => gone.All(r => t.Remove(r.Id))));
        foreach (var row in gone) Take(rows, row.Id);
        AssertTable(path, rows, null);
        Assert.Equal(1, Lists());

        // And every other row with a value in a subnode but one.
        gone = rows.Skip(1).ToList();
        Assert.True(Apply(path, t => gone.All(r => t.Remove(r.Id))));
        foreach (var row in gone) Take(rows, row.Id);
        AssertTable(path, rows, null);
        Assert.Equal(1, Lists());
    }

    // ----- cells with other values -----

    [Fact]
    public void Cells_get_other_values_where_their_rows_are()
    {
        var rows = Rows(0, 3000);
        var path = FileWith(rows);
        (HashSet<ulong> Heap, HashSet<ulong> Rows) Changed(Row row, uint tag, byte[]? value, int heapBlocks, int rowBlocks)
        {
            var before = Blocks(path);
            Assert.True(Apply(path, t => t.Change(row.Id, new Dictionary<uint, byte[]?> { [tag] = value }) && t.RowsChanged == 1));
            if (value == null) row.Cells.Remove(tag);
            else row.Cells[tag] = value;
            var after = AssertTable(path, rows, before);
            Assert.InRange(after.Heap.Count, before.Heap.Count, before.Heap.Count + 1); // a large value may need a page of its own
            Assert.InRange(before.Heap.Count - after.Heap.Intersect(before.Heap).Count(), heapBlocks == 0 ? 0 : 1, heapBlocks);
            Assert.Equal(before.Rows.Count - rowBlocks, after.Rows.Intersect(before.Rows).Count());
            return after;
        }

        // A value that lies in the row: one block of the rows is written, and nothing of the heap.
        Changed(rows[700], Size, BitConverter.GetBytes(123456), heapBlocks: 0, rowBlocks: 1);
        Changed(rows[701], Time, null, heapBlocks: 0, rowBlocks: 1);
        Changed(rows[700], Time, BitConverter.GetBytes(SampleStores.March.AddDays(40).ToFileTimeUtc()), heapBlocks: 0, rowBlocks: 1);
        Assert.False(rows[1500].Cells.ContainsKey(Time));
        Changed(rows[1500], Time, BitConverter.GetBytes(SampleStores.March.AddDays(41).ToFileTimeUtc()), heapBlocks: 0, rowBlocks: 1);

        // A value in the heap of the size it had, and a smaller one: its page is written (and the page that notes
        // how full it is), and no row, as the row names the value where it was.
        string subject = Encoding.Unicode.GetString(rows[900].Cells[Subject]);
        Changed(rows[900], Subject, Encoding.Unicode.GetBytes(new string('x', subject.Length)), heapBlocks: 2, rowBlocks: 0);
        Changed(rows[900], Subject, Encoding.Unicode.GetBytes("Short"), heapBlocks: 2, rowBlocks: 0);
        // A larger one stays where it is when its page has the room, which the smaller one before it left.
        Changed(rows[901], Subject, Encoding.Unicode.GetBytes(subject + " and more"), heapBlocks: 2, rowBlocks: 0);
        // One that its page has no room for goes to another page, and the row names it there.
        Changed(rows[902], Subject, Encoding.Unicode.GetBytes(new string('y', 1500)), heapBlocks: 3, rowBlocks: 1);
        // An empty value and no value give up the place in the heap; a row without a value gets one.
        Changed(rows[903], Subject, [], heapBlocks: 2, rowBlocks: 1);
        Changed(rows[904], Subject, null, heapBlocks: 2, rowBlocks: 1);
        Assert.False(rows[3].Cells.ContainsKey(Subject));
        Changed(rows[3], Subject, Encoding.Unicode.GetBytes("Now with a subject"), heapBlocks: 3, rowBlocks: 1);
        Changed(rows[903], Subject, Encoding.Unicode.GetBytes("No longer empty"), heapBlocks: 3, rowBlocks: 1);

        // Values the rows have already: there is nothing to write.
        Assert.True(Apply(path, t =>
            t.Change(rows[700].Id, new Dictionary<uint, byte[]?> { [Size] = BitConverter.GetBytes(123456), [Subject] = rows[700].Cells[Subject] })
            && t.Change(rows[904].Id, new Dictionary<uint, byte[]?> { [Subject] = null, [Time] = rows[904].Cells[Time] })
            && t.Change(rows[18].Id, new Dictionary<uint, byte[]?> { [Subject] = [] })
            && !t.Changed && t.RowsChanged == 0));
    }

    // ----- rows with IDs between those of the table -----

    [Fact]
    public void Rows_with_IDs_between_those_of_the_table_go_where_they_belong_in_its_index()
    {
        // One full item of the index, with every second ID.
        var rows = Enumerable.Range(0, RecordsPerItem).Select(i => RowOf(1000 + 2 * i)).ToList();
        var path = FileWith(rows);
        Assert.Equal(0, IndexLevels(path));
        void Add(params Row[] more)
        {
            var before = Blocks(path);
            Assert.True(Apply(path, t => more.All(r => t.Add(r.Id, r.Cells))));
            rows.AddRange(more);
            AssertTable(path, rows, before);
        }

        // In the middle of the full item: it is halved, and a level above names the halves.
        Add(RowOf(1401));
        Assert.Equal(1, IndexLevels(path));
        // Below every ID of the table: the first key of the index is another one.
        Add(RowOf(999));
        Add(RowOf(5), RowOf(3), RowOf(4));
        // Into both halves until they are full and halved again, and at the end.
        Add(Enumerable.Range(0, RecordsPerItem).Select(i => RowOf(1001 + 2 * i)).Where(r => rows.All(known => known.Id != r.Id)).ToArray());
        Add(RowOf(5000), RowOf(4000), RowOf(4500));
        Add(Enumerable.Range(2000, 1500).Reverse().Select(i => RowOf(i)).ToArray());
        Assert.Equal(1, IndexLevels(path));
    }

    // ----- everything at once -----

    [Fact]
    public void Many_changes_of_every_kind_keep_the_table_whole()
    {
        var random = new Random(11);
        var used = new HashSet<int>();
        Row Fresh(int i)
        {
            used.Add(i);
            return RowOf(i, random.Next(6) == 0 ? random.Next(0, 1790) : random.Next(0, 60));
        }
        var rows = Enumerable.Range(0, 800).Select(i => Fresh(2000 + 3 * i)).ToList();
        var path = FileWith(rows);
        int above = 5000;

        for (int round = 0; round < 160; round++)
        {
            var blocksBefore = Blocks(path);
            var model = rows.Select(r => new Row(r.Id, new Dictionary<uint, byte[]>(r.Cells))).ToList();
            // Mostly a few changes; now and then many, and for a while far more rows go than come.
            int count = random.Next(8) == 0 ? random.Next(50, 300) : random.Next(1, 8);
            int removing = round is >= 60 and < 85 ? 80 : 35;
            Assert.True(Apply(path, table =>
            {
                for (int i = 0; i < count; i++)
                {
                    int kind = random.Next(100);
                    if (kind < removing)
                    {
                        if (model.Count < 3) continue;
                        uint id = model[random.Next(model.Count)].Id;
                        if (!table.Remove(id)) return false;
                        Take(model, id);
                    }
                    else if (kind < removing + 30 && removing < 80)
                    {
                        var row = model[random.Next(model.Count)];
                        var cells = new Dictionary<uint, byte[]?>();
                        if (random.Next(2) == 0) cells[Size] = BitConverter.GetBytes(random.Next());
                        if (random.Next(3) == 0) cells[Time] = random.Next(3) == 0 ? null : BitConverter.GetBytes(SampleStores.March.AddMinutes(random.Next(100000)).ToFileTimeUtc());
                        if (random.Next(2) == 0)
                            cells[Subject] = random.Next(8) == 0 ? null : Encoding.Unicode.GetBytes(new string((char)('A' + random.Next(26)), random.Next(5) == 0 ? random.Next(0, 1790) : random.Next(0, 80)));
                        if (!table.Change(row.Id, cells)) return false;
                        foreach (var (tag, value) in cells)
                        {
                            if (value == null) row.Cells.Remove(tag);
                            else row.Cells[tag] = value;
                        }
                    }
                    else
                    {
                        // An ID above those of the table, or one between them or below them.
                        int n = random.Next(3) == 0 ? above++ : random.Next(0, 5000);
                        if (!used.Add(n)) continue;
                        var row = RowOf(n, random.Next(6) == 0 ? random.Next(0, 1790) : random.Next(0, 60));
                        if (!table.Add(row.Id, row.Cells)) return false;
                        model.Add(row);
                    }
                }
                return table.RowCount == model.Count;
            }));
            rows = model;
            if (round % 8 == 7 || round < 12 || round is >= 60 and < 90) AssertTable(path, rows, blocksBefore);
        }
        AssertTable(path, rows, null);
        Assert.InRange(rows.Count, 3, 100000);
    }

    [Fact]
    public void A_row_taken_out_of_a_large_table_and_a_cell_changed_leave_nearly_all_of_its_blocks_where_they_are()
    {
        var rows = Rows(0, 30000);
        var path = FileWith(rows);
        var before = Blocks(path);
        long lengthBefore = new FileInfo(path).Length;

        Assert.True(Apply(path, t => t.Remove(rows[40].Id)
            && t.Change(rows[20000].Id, new Dictionary<uint, byte[]?> { [Size] = BitConverter.GetBytes(5) })
            && t.Change(rows[10000].Id, new Dictionary<uint, byte[]?> { [Subject] = Encoding.Unicode.GetBytes("Another subject, longer than the one the row had before") })));
        rows[20000].Cells[Size] = BitConverter.GetBytes(5);
        rows[10000].Cells[Subject] = Encoding.Unicode.GetBytes("Another subject, longer than the one the row had before");
        Take(rows, rows[40].Id);

        var after = AssertTable(path, rows, before);
        Assert.True(before.Heap.Count > 100 && before.Rows.Count > 90, $"The table has {before.Heap.Count} blocks of heap and {before.Rows.Count} of rows.");
        // Of the heap: the pages of the values of the row that went, of its record in the index and of the record
        // of the row that took its place, of the subject, and of how full those pages are.
        Assert.True(after.Heap.Intersect(before.Heap).Count() >= before.Heap.Count - 7,
            $"Of {before.Heap.Count} blocks of the heap, {after.Heap.Intersect(before.Heap).Count()} stayed.");
        // Of the rows: the block of the row that went, the last block, and those of the two rows that changed.
        Assert.True(after.Rows.Intersect(before.Rows).Count() >= before.Rows.Count - 4,
            $"Of {before.Rows.Count} blocks of the rows, {after.Rows.Intersect(before.Rows).Count()} stayed.");
        // The blocks written need room before the ones they replace give theirs up: at most the file grows by
        // one map of its space, of the 2.8 MB it has.
        Assert.InRange(new FileInfo(path).Length, lengthBefore, lengthBefore + 0x3E000);
    }

    [Theory]
    [InlineData("harris", 2)]
    [InlineData("pereira", 8)]
    [InlineData("south", 5)]
    [InlineData("lay", 11)]
    public async Task Rows_are_added_to_the_tables_Outlook_wrote(string name, int tables)
    {
        var path = _dir.File(name + ".pst");
        File.Copy(await EnronFile(name), path);
        var subject = new PropertyTag(Subject);

        // What every contents table lists, before.
        var before = new Dictionary<uint, List<(uint Id, string? Subject)>>();
        var blocksBefore = new Dictionary<uint, (HashSet<ulong> Heap, HashSet<ulong> Rows)>();
        var problemsBefore = new Dictionary<uint, List<string>>();
        List<string> ndbBefore;
        using (var pst = PstFile.Open(path))
        {
            ndbBefore = NdbConsistency.Problems(pst);
            foreach (var node in pst.Nodes.EnumerateNodes().Where(n => n.Nid.Type == NidType.ContentsTable))
            {
                before[node.Nid.Value] = Listed(pst, node.Nid, subject);
                blocksBefore[node.Nid.Value] = TableConsistency.Blocks(pst, node.Nid);
                problemsBefore[node.Nid.Value] = TableConsistency.Problems(pst, node.Nid);
            }
        }

        var appended = new HashSet<uint>();
        var added = new List<(uint Id, string? Subject)>();
        for (int i = 0; i < 5; i++) added.Add((new Nid(NidType.NormalMessage, (uint)(0x3000000 + i)).Value, i == 2 ? null : $"Added to the table {i}"));
        using (var file = PstExportSession.InPlaceFile.Open(path, handle => new UpdateTarget(handle, ownsHandle: false)))
        {
            foreach (var node in file.File.Nodes.EnumerateNodes().Where(n => n.Nid.Type == NidType.ContentsTable).ToList())
            {
                var table = TableChange.Open(file.File.Nodes, node);
                if (table == null || !table.HasColumn(Subject)) continue;
                foreach (var (id, text) in added)
                    Assert.True(table.Add(id, text == null ? new Dictionary<uint, byte[]>() : new Dictionary<uint, byte[]> { [Subject] = Encoding.Unicode.GetBytes(text) }));
                var (data, subnodes) = table.Write(file.Updater);
                file.Updater.AddNode(node.Nid, data, subnodes, node.ParentNid);
                appended.Add(node.Nid.Value);
            }
            file.Updater.Commit();
        }

        // The tables with their rows in a subnode took the rows.
        Assert.Equal(blocksBefore.Where(b => b.Value.Rows.Count > 0).Select(b => b.Key).Order(), appended.Order());
        Assert.Equal(tables, appended.Count);
        using var updated = PstFile.Open(path);
        Assert.Equal(0x02, updated.Header.AMapValid);
        Assert.DoesNotContain(NdbConsistency.Problems(updated), p => !ndbBefore.Contains(p));
        int manyPages = 0;
        foreach (var (nid, rows) in before)
        {
            var table = new Nid(nid);
            var expected = appended.Contains(nid) ? rows.Concat(added).ToList() : rows;
            Assert.Equal(expected, Listed(updated, table, subject));
            Assert.Equal(problemsBefore[nid], TableConsistency.Problems(updated, table));
            if (!appended.Contains(nid)) continue;
            var (heap, rowBlocks) = TableConsistency.Blocks(updated, table);
            var (heapBefore, rowBlocksBefore) = blocksBefore[nid];
            if (heapBefore.Count > 8)
            {
                manyPages++;
                Assert.True(heap.Intersect(heapBefore).Count() >= heapBefore.Count - 4, $"Of {heapBefore.Count} blocks of the heap of {table}, {heap.Intersect(heapBefore).Count()} stayed.");
            }
            Assert.True(rowBlocks.Intersect(rowBlocksBefore).Count() >= rowBlocksBefore.Count - 1);
        }
        // One table of this mailbox has a heap of 26 pages and an index of two levels.
        if (name == "harris") Assert.Equal(1, manyPages);
    }

    [Theory]
    [InlineData("harris", 2)]
    [InlineData("pereira", 8)]
    [InlineData("south", 5)]
    [InlineData("lay", 11)]
    public async Task Rows_of_the_tables_Outlook_wrote_are_taken_out_changed_and_put_between_the_others(string name, int tables)
    {
        var path = _dir.File(name + ".pst");
        File.Copy(await EnronFile(name), path);
        var subject = new PropertyTag(Subject);

        var before = new Dictionary<uint, List<(uint Id, string? Subject)>>();
        var problemsBefore = new Dictionary<uint, List<string>>();
        var rowsBefore = new Dictionary<uint, SortedDictionary<uint, string>>();
        var placesBefore = new Dictionary<uint, int>();
        var subnodesBefore = new Dictionary<uint, (SortedSet<uint> Has, SortedSet<uint> Named)>();
        static bool IsRows(Nid nid) => nid.Type is NidType.ContentsTable or NidType.SearchContentsTable;
        List<string> ndbBefore;
        using (var pst = PstFile.Open(path))
        {
            ndbBefore = NdbConsistency.Problems(pst);
            foreach (var node in pst.Nodes.EnumerateNodes().Where(n => IsRows(n.Nid)))
            {
                try
                {
                    before[node.Nid.Value] = Listed(pst, node.Nid, subject);
                }
                catch (NotSupportedException)
                {
                    continue; // a table of the kind [MS-PST] does not describe
                }
                problemsBefore[node.Nid.Value] = TableConsistency.Problems(pst, node.Nid);
                rowsBefore[node.Nid.Value] = TableConsistency.RowsById(pst, node.Nid);
                placesBefore[node.Nid.Value] = TableConsistency.Pages(pst.GetNode(node.Nid)).Sum(p => p.Free);
                subnodesBefore[node.Nid.Value] = TableConsistency.ValueSubnodes(pst, node.Nid);
            }
        }

        // Of every table: each seventh row goes, each fifth of the rest gets another subject or none, and rows
        // come with IDs below, between and above the ones it has.
        var expected = new Dictionary<uint, List<(uint Id, string? Subject)>>();
        var touched = new Dictionary<uint, HashSet<uint>>();
        using (var file = PstExportSession.InPlaceFile.Open(path, handle => new UpdateTarget(handle, ownsHandle: false)))
        {
            foreach (var node in file.File.Nodes.EnumerateNodes().Where(n => before.ContainsKey(n.Nid.Value)).ToList())
            {
                var table = TableChange.Open(file.File.Nodes, node);
                if (table == null || !table.HasColumn(Subject)) continue;
                var model = new List<(uint Id, string? Subject)>(before[node.Nid.Value]);
                var ids = model.Select(r => r.Id).ToList();
                var changed = touched[node.Nid.Value] = [];
                for (int i = 0; i < ids.Count; i += 7)
                {
                    Assert.True(table.Remove(ids[i]));
                    int at = model.FindIndex(r => r.Id == ids[i]);
                    model[at] = model[^1];
                    model.RemoveAt(model.Count - 1);
                    changed.Add(ids[i]);
                }
                for (int i = 1; i < ids.Count; i += 5)
                {
                    if (i % 7 == 0) continue;
                    string? text = i % 3 == 0 ? null : i % 3 == 1 ? $"Row {ids[i]:X} with another subject, which is longer than most" : "Re";
                    Assert.True(table.Change(ids[i], new Dictionary<uint, byte[]?> { [Subject] = text == null ? null : Encoding.Unicode.GetBytes(text) }));
                    model[model.FindIndex(r => r.Id == ids[i])] = (ids[i], text);
                    changed.Add(ids[i]);
                }
                uint between = ids.Order().ElementAt(ids.Count / 2) + 1;
                foreach (uint id in new[] { 0x24u, between, between + 1, 0x7F000004u, 0x44u })
                {
                    Assert.False(table.HasRow(id));
                    Assert.True(table.Add(id, new Dictionary<uint, byte[]> { [Subject] = Encoding.Unicode.GetBytes($"Put in as {id:X}") }));
                    model.Add((id, $"Put in as {id:X}"));
                    changed.Add(id);
                }
                Assert.Equal(model.Count, table.RowCount);
                var (data, subnodes) = table.Write(file.Updater);
                file.Updater.AddNode(node.Nid, data, subnodes, node.ParentNid);
                expected[node.Nid.Value] = model;
            }
            file.Updater.Commit();
        }

        Assert.Equal(tables, expected.Count);
        using var updated = PstFile.Open(path);
        Assert.Equal(0x02, updated.Header.AMapValid);
        Assert.DoesNotContain(NdbConsistency.Problems(updated), p => !ndbBefore.Contains(p));
        int subnodesGone = 0;
        foreach (var (nid, rows) in before)
        {
            var table = new Nid(nid);
            Assert.Equal(expected.TryGetValue(nid, out var model) ? model : rows, Listed(updated, table, subject));
            Assert.Equal(problemsBefore[nid], TableConsistency.Problems(updated, table));
            if (model == null) continue;
            // Every row that was left alone has the values it had, each of them.
            var now = TableConsistency.RowsById(updated, table);
            foreach (var (id, values) in rowsBefore[nid])
                if (!touched[nid].Contains(id)) Assert.Equal(values, now[id]);
            Assert.True(TableConsistency.Pages(updated.GetNode(table)).Sum(p => p.Free) > placesBefore[nid]);
            // The subnodes with values: those the rows that are left name, and no other. Outlook has values of
            // a kilobyte and more in subnodes, and some of them went with their rows.
            Assert.Equal(subnodesBefore[nid].Named, subnodesBefore[nid].Has);
            var (has, named) = TableConsistency.ValueSubnodes(updated, table);
            Assert.Equal(named, has);
            subnodesGone += subnodesBefore[nid].Has.Count - has.Count;
        }
        Assert.True(subnodesGone >= 2, $"{subnodesGone} subnodes with values went.");
    }

    // ----- helpers -----

    private static TableContextBuilder Columns() => new TableContextBuilder()
        .AddColumn(PropertyTags.Subject, PropertyType.String)
        .AddColumn(PropertyTags.MessageSize, PropertyType.Integer32)
        .AddColumn(PropertyTags.MessageDeliveryTime, PropertyType.Time);

    // A file with a table of the rows, written as a whole, as a node of its own.
    // A file with the table; damage gets the block of the heap with TCINFO and where TCINFO starts in it, and
    // rowData, when given, writes the rows (with their size) in place of the writer.
    private string FileWith(List<Row> rows, string name = "table.pst", Action<byte[], int>? damage = null,
        Func<NdbUpdater, byte[], int, Bid>? rowData = null)
    {
        var path = _dir.File(name);
        SampleStores.WriteMixed(path);
        using var file = PstExportSession.InPlaceFile.Open(path, handle => new UpdateTarget(handle, ownsHandle: false));
        var updater = file.Updater;
        var builder = Columns();
        foreach (var row in rows) builder.AddRow(row.Id, row.Cells);
        var content = builder.Build();
        if (damage != null)
        {
            // TCINFO is the item the heap starts from (hidUserRoot at 4 of the first block), found through the page
            // map (at ibHnpm) of the block the HID names.
            uint root = BinaryPrimitives.ReadUInt32LittleEndian(content.MainBlocks[0].AsSpan(4));
            var block = content.MainBlocks[(int)(root >> 16)];
            int map = BinaryPrimitives.ReadUInt16LittleEndian(block);
            int index = (int)((root >> 5) & 0x7FF);
            damage(block, BinaryPrimitives.ReadUInt16LittleEndian(block.AsSpan(map + 4 + 2 * (index - 1))));
        }
        Bid data = DataTreeBuilder.BuildFromBlocks(updater, content.MainBlocks);
        var subnodes = content.Subnodes.Select(s => new SlEntry(s.Nid, DataTreeBuilder.Build(updater, s.Data!), default)).ToList();
        if (content.RowMatrix is { } matrix)
            subnodes.Add(new SlEntry(matrix.Nid, rowData?.Invoke(updater, matrix.Rows, matrix.RowSize) ?? DataTreeBuilder.BuildRowMatrix(updater, matrix.Rows, matrix.RowSize), default));
        updater.AddNode(TableNid, data, subnodes.Count > 0 ? SubnodeBlockBuilder.Build(updater, subnodes) : default, default);
        updater.Commit();
        return path;
    }

    private static Task<string> EnronFile(string name) => name switch
    {
        "harris" => TestFiles.EnronHarris(),
        "pereira" => TestFiles.EnronPereira(),
        "south" => TestFiles.EnronSouth(),
        _ => TestFiles.EnronLay(),
    };

    // Adds the rows to the table in place; false, with nothing written, when one of them is refused.
    private static bool Append(string path, List<Row> rows) => Apply(path, table => rows.All(row => table.Add(row.Id, row.Cells)));

    // Changes the table in place; false, with nothing written, when the table cannot be changed so or the change says so.
    private static bool Apply(string path, Func<TableChange, bool> change)
    {
        using var file = PstExportSession.InPlaceFile.Open(path, handle => new UpdateTarget(handle, ownsHandle: false));
        Assert.True(file.File.Nodes.TryFindNode(TableNid, out var node));
        var table = TableChange.Open(file.File.Nodes, node);
        if (table == null || !change(table)) return false;
        Assert.False(table.Failed);
        var (data, subnodes) = table.Write(file.Updater);
        file.Updater.AddNode(TableNid, data, subnodes, node.ParentNid);
        file.Updater.Commit();
        return true;
    }

    // A row that is taken out leaves its place to the last row.
    private static void Take(List<Row> rows, uint id)
    {
        int at = rows.FindIndex(r => r.Id == id);
        Assert.True(at >= 0);
        rows[at] = rows[^1];
        rows.RemoveAt(rows.Count - 1);
    }

    // The places in the heap of the table that an item gave up.
    private static int FreePlaces(string path)
    {
        using var pst = PstFile.Open(path);
        return TableConsistency.Pages(pst.GetNode(TableNid)).Sum(p => p.Free);
    }

    private static (HashSet<ulong> Heap, HashSet<ulong> Rows) Blocks(string path)
    {
        using var pst = PstFile.Open(path);
        return TableConsistency.Blocks(pst, TableNid);
    }

    private static int IndexLevels(string path)
    {
        using var pst = PstFile.Open(path);
        var heap = HeapOnNode.Read(pst.GetNode(TableNid));
        var info = heap.GetItem(heap.UserRoot).Span;
        return heap.GetItem(new Hid(BitConverter.ToUInt32(info.Slice(10)))).Span[3];
    }

    private static List<(uint Id, string? Subject)> Listed(PstFile pst, Nid nid, PropertyTag subject) =>
        pst.ReadTableContext(nid).Rows.Select(r => (r.RowId, r.TryGetValue(subject, out var value) ? value.GetString() : null)).ToList();

    // The table holds the rows, in their order, each found through the index; its pages are laid out as this
    // library lays them out, with the fill level noted for every page written since blocksBefore; and the node
    // database counts its references right.
    private (HashSet<ulong> Heap, HashSet<ulong> Rows) AssertTable(string path, List<Row> rows, (HashSet<ulong> Heap, HashSet<ulong> Rows)? blocksBefore)
    {
        using var pst = PstFile.Open(path);
        var node = pst.GetNode(TableNid);
        var data = node.ReadData();
        var written = blocksBefore is { } before
            ? Enumerable.Range(0, data.BlockCount).Where(i => !before.Heap.Contains(data.GetBlockEntry(i).Bid.Value)).ToList()
            : [];
        Assert.Empty(TableConsistency.Problems(pst, TableNid, asWeWrite: true, levelsOf: written));

        var table = pst.ReadTableContext(TableNid);
        Assert.Equal(rows.Count, table.RowCount);
        for (int i = 0; i < rows.Count; i++)
        {
            var row = table.GetRow(i);
            Assert.Equal(rows[i].Id, row.RowId);
            foreach (uint tag in new[] { Subject, Size, Time })
            {
                bool has = row.TryGetValue(new PropertyTag(tag), out var value);
                Assert.Equal(rows[i].Cells.ContainsKey(tag), has);
                if (has) Assert.Equal(rows[i].Cells[tag], value!.GetRawBytes());
            }
        }

        Assert.DoesNotContain(NdbConsistency.Problems(pst), p => !KnownProblems().Contains(p));
        return TableConsistency.Blocks(pst, TableNid);
    }

    // What the check of the node database finds in the file the tables are added to, before they are.
    private HashSet<string> KnownProblems()
    {
        if (_knownProblems != null) return _knownProblems;
        var path = _dir.File("original.pst");
        SampleStores.WriteMixed(path);
        using var original = PstFile.Open(path);
        return _knownProblems = NdbConsistency.Problems(original).ToHashSet();
    }
}

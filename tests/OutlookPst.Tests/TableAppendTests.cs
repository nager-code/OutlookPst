using System.Text;
using OutlookPst.Foundation;
using OutlookPst.Ltp;
using OutlookPst.Messaging;
using OutlookPst.Ndb;
using OutlookPst.Tests.Support;

namespace OutlookPst.Tests;

/// <summary>
/// Rows added to a table of a file that is changed in place: the table then holds the rows it had and the new
/// ones, its index finds every one of them, the pages of its heap are laid out as Outlook lays them out, and of
/// the blocks it had nearly all stay where they are.
/// </summary>
public sealed class TableAppendTests : IDisposable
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
    public void Rows_that_cannot_be_added_at_the_end_are_refused_and_nothing_is_written()
    {
        // A table with few rows keeps them in its heap: it is written as a whole.
        var small = FileWith(Rows(0, 20), "small.pst");
        byte[] smallBefore = File.ReadAllBytes(small);
        Assert.False(Append(small, Rows(20, 1)));
        Assert.Equal(smallBefore, File.ReadAllBytes(small));

        var rows = Rows(0, 600);
        var path = FileWith(rows);
        byte[] before = File.ReadAllBytes(path);

        // An ID that is not above those of the table belongs between its rows.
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
        // A value too large for the heap needs a subnode of its own.
        Assert.False(Append(path, [RowOf(600, subjectLength: 1791)]));
        // A row that is refused takes the rows before it with it.
        Assert.False(Append(path, [RowOf(600), RowOf(601), RowOf(601)]));
        Assert.Equal(before, File.ReadAllBytes(path));

        // And the largest value the heap takes goes in.
        var largest = RowOf(601, subjectLength: 1790);
        Assert.True(Append(path, [largest]));
        rows.Add(largest);
        AssertTable(path, rows, null);
    }

    [Theory]
    [InlineData("harris", 2)]
    [InlineData("pereira", 8)]
    [InlineData("south", 5)]
    [InlineData("lay", 11)]
    public async Task Rows_are_added_to_the_tables_Outlook_wrote(string name, int tables)
    {
        var path = _dir.File(name + ".pst");
        File.Copy(await (name switch
        {
            "harris" => TestFiles.EnronHarris(),
            "pereira" => TestFiles.EnronPereira(),
            "south" => TestFiles.EnronSouth(),
            _ => TestFiles.EnronLay(),
        }), path);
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
                var table = TableAppend.Open(file.File.Nodes, node);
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

    // ----- helpers -----

    private static TableContextBuilder Columns() => new TableContextBuilder()
        .AddColumn(PropertyTags.Subject, PropertyType.String)
        .AddColumn(PropertyTags.MessageSize, PropertyType.Integer32)
        .AddColumn(PropertyTags.MessageDeliveryTime, PropertyType.Time);

    // A file with a table of the rows, written as a whole, as a node of its own.
    private string FileWith(List<Row> rows, string name = "table.pst")
    {
        var path = _dir.File(name);
        SampleStores.WriteMixed(path);
        using var file = PstExportSession.InPlaceFile.Open(path, handle => new UpdateTarget(handle, ownsHandle: false));
        var updater = file.Updater;
        var builder = Columns();
        foreach (var row in rows) builder.AddRow(row.Id, row.Cells);
        var content = builder.Build();
        Bid data = DataTreeBuilder.BuildFromBlocks(updater, content.MainBlocks);
        var subnodes = content.Subnodes.Select(s => new SlEntry(s.Nid, DataTreeBuilder.Build(updater, s.Data!), default)).ToList();
        if (content.RowMatrix is { } matrix)
            subnodes.Add(new SlEntry(matrix.Nid, DataTreeBuilder.BuildRowMatrix(updater, matrix.Rows, matrix.RowSize), default));
        updater.AddNode(TableNid, data, subnodes.Count > 0 ? SubnodeBlockBuilder.Build(updater, subnodes) : default, default);
        updater.Commit();
        return path;
    }

    // Adds the rows to the table in place; false, with nothing written, when one of them is refused.
    private static bool Append(string path, List<Row> rows)
    {
        using var file = PstExportSession.InPlaceFile.Open(path, handle => new UpdateTarget(handle, ownsHandle: false));
        Assert.True(file.File.Nodes.TryFindNode(TableNid, out var node));
        var table = TableAppend.Open(file.File.Nodes, node);
        if (table == null) return false;
        foreach (var row in rows)
            if (!table.Add(row.Id, row.Cells)) return false;
        var (data, subnodes) = table.Write(file.Updater);
        file.Updater.AddNode(TableNid, data, subnodes, node.ParentNid);
        file.Updater.Commit();
        return true;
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

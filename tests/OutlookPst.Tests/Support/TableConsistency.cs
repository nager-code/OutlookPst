using System.Buffers.Binary;
using OutlookPst.Foundation;
using OutlookPst.Ltp;
using OutlookPst.Ndb;

namespace OutlookPst.Tests.Support;

/// <summary>
/// Checks a table context from what its blocks say: the pages of its heap, the index of its rows down to every
/// record, and that every row is found through the index and gives its values.
/// </summary>
internal static class TableConsistency
{
    private const int BlockSize = 8176;

    /// <summary>A page of a heap as its block has it.</summary>
    internal sealed record HeapPage(int Length, int HeaderSize, int Map, int MapEnd, int Free, List<(int Start, int End)> Items, int Level);

    /// <summary>
    /// What is wrong with the table of a node: with its heap (<see cref="HeapProblems"/>), with the index of its
    /// rows, and with its rows.
    /// </summary>
    public static List<string> Problems(PstFile pst, Nid nid, bool asWeWrite = false, IEnumerable<int>? levelsOf = null)
    {
        var node = pst.GetNode(nid);
        var problems = HeapProblems(node, asWeWrite, levelsOf);

        TableContext table;
        HeapOnNode heap;
        try
        {
            table = TableContext.Read(node);
            heap = HeapOnNode.Read(node);
        }
        catch (PstFormatException e)
        {
            problems.Add(e.Message);
            return problems;
        }

        // The index of the rows: every item holds whole records in the order of their keys, an item above the
        // lowest level names each item below it by its first key, and every record names a row with its ID.
        var info = heap.GetItem(heap.UserRoot).Span;
        var header = heap.GetItem(new Hid(BinaryPrimitives.ReadUInt32LittleEndian(info.Slice(10)))).Span;
        int valueSize = header[2];
        int levels = header[3];
        var root = new Hid(BinaryPrimitives.ReadUInt32LittleEndian(header.Slice(4)));
        var positions = new HashSet<uint>();
        long previous = -1;
        int records = 0;
        void Walk(Hid hid, int level, uint? firstKey)
        {
            if (!heap.TryGetItem(hid, out var memory) || memory.Length == 0)
            {
                problems.Add($"the index names the item {hid.Value:X}, which the heap does not have");
                return;
            }
            var item = memory.Span;
            int size = level == 0 ? 4 + valueSize : 8;
            if (item.Length % size != 0 || item.Length > 3580)
            {
                problems.Add($"the item {hid.Value:X} of the index is {item.Length} bytes long");
                return;
            }
            if (firstKey is { } first && BinaryPrimitives.ReadUInt32LittleEndian(item) != first)
                problems.Add($"the item {hid.Value:X} of the index starts with {BinaryPrimitives.ReadUInt32LittleEndian(item):X}, the level above says {first:X}");
            for (int i = 0; i < item.Length / size; i++)
            {
                uint key = BinaryPrimitives.ReadUInt32LittleEndian(item.Slice(i * size));
                if (level > 0)
                {
                    Walk(new Hid(BinaryPrimitives.ReadUInt32LittleEndian(item.Slice(i * size + 4))), level - 1, key);
                    continue;
                }
                if (key <= previous) problems.Add($"the index has the row {key:X} after {previous:X}");
                previous = key;
                records++;
                uint position = valueSize == 2 ? BinaryPrimitives.ReadUInt16LittleEndian(item.Slice(i * size + 4)) : BinaryPrimitives.ReadUInt32LittleEndian(item.Slice(i * size + 4));
                if (position >= table.RowCount || !positions.Add(position))
                    problems.Add($"the index gives the row {key:X} the position {position}, which is taken or beyond the {table.RowCount} rows");
                else if (table.GetRow((int)position).RowId != key)
                    problems.Add($"the index gives the row {key:X} the position {position}, where the row {table.GetRow((int)position).RowId:X} is");
            }
        }
        if (!root.IsNull) Walk(root, levels, null);
        if (records != table.RowCount)
            problems.Add($"the index lists {records} rows, the table has {table.RowCount}");

        foreach (var row in table.Rows)
        {
            try
            {
                if (!table.TryFindRow(row.RowId, out var found) || found.Index != row.Index)
                    problems.Add($"the row {row.RowId:X} at {row.Index} is not found through the index");
                foreach (var value in row.Values) _ = value.GetRawBytes();
            }
            catch (PstFormatException e)
            {
                problems.Add($"the row {row.RowId:X}: {e.Message}");
            }
        }
        return problems;
    }

    /// <summary>
    /// What is wrong with the pages of the heap of a node: every page but the last one is a full block. With
    /// <paramref name="asWeWrite"/>, the pages are also held to the way this library lays them out, which is the
    /// way of Outlook: the items from the head of the page on, the page map right after them, the count of free
    /// places right, the last page no longer than its map; and for the pages named in <paramref name="levelsOf"/>
    /// the fill level that is noted for them.
    /// </summary>
    public static List<string> HeapProblems(Node node, bool asWeWrite = false, IEnumerable<int>? levelsOf = null)
    {
        var problems = new List<string>();
        var pages = Pages(node);
        for (int i = 0; i < pages.Count; i++)
        {
            var page = pages[i];
            if (i < pages.Count - 1 && page.Length != BlockSize)
                problems.Add($"page {i} of the heap is {page.Length} bytes long and not the last one");
            if (!asWeWrite) continue;
            int end = page.Items.Count > 0 ? page.Items[^1].End : page.HeaderSize;
            if (page.Items.Count > 0 && page.Items[0].Start != page.HeaderSize)
                problems.Add($"page {i} of the heap starts its items at {page.Items[0].Start}, not {page.HeaderSize}");
            if (page.Map != end + (end & 1))
                problems.Add($"page {i} of the heap has its map at {page.Map}, its items end at {end}");
            if (page.Free != page.Items.Count(item => item.End == item.Start))
                problems.Add($"page {i} of the heap counts {page.Free} free places, it has {page.Items.Count(item => item.End == item.Start)}");
            if (i == pages.Count - 1 && page.Length != page.MapEnd)
                problems.Add($"the last page of the heap is {page.Length} bytes long, its map ends at {page.MapEnd}");
        }
        foreach (int i in levelsOf ?? [])
        {
            int expected = i == pages.Count - 1 ? 0 : Level(BlockSize - pages[i].MapEnd);
            if (pages[i].Level != expected)
                problems.Add($"page {i} of the heap is noted with fill level {pages[i].Level}, it has {BlockSize - pages[i].MapEnd} bytes free (level {expected})");
        }

        return problems;
    }

    /// <summary>
    /// The rows of the table of a node by their IDs, each as the values it has; where a row lies in the table
    /// does not show. The version of a row is left out unless <paramref name="withVersion"/> asks for it.
    /// </summary>
    public static SortedDictionary<uint, string> RowsById(PstFile pst, Nid nid, bool withVersion = true)
    {
        var rows = new SortedDictionary<uint, string>();
        foreach (var row in pst.ReadTableContext(nid).Rows)
        {
            var values = row.Values
                .Where(v => withVersion || v.Tag.Value != TableContextBuilder.TagLtpRowVer)
                .OrderBy(v => v.Tag.Value)
                .Select(v => $"{v.Tag.Value:X8}={Convert.ToHexString(v.GetRawBytes())}");
            Assert.True(rows.TryAdd(row.RowId, string.Join(" ", values)), $"The table of {nid} has two rows {row.RowId:X}.");
        }
        return rows;
    }

    /// <summary>
    /// The subnodes of the table of a node that hold a value, and those its rows name for one. The subnode with
    /// the rows is not among them.
    /// </summary>
    public static (SortedSet<uint> Has, SortedSet<uint> Named) ValueSubnodes(PstFile pst, Nid nid)
    {
        var node = pst.GetNode(nid);
        var heap = HeapOnNode.Read(node);
        uint hnidRows = BinaryPrimitives.ReadUInt32LittleEndian(heap.GetItem(heap.UserRoot).Span.Slice(14));
        var has = new SortedSet<uint>(node.SubnodeIds.Select(id => id.Value).Where(id => id != hnidRows));
        var named = new SortedSet<uint>();
        foreach (var row in TableContext.Read(node).Rows)
            foreach (var value in row.Values)
                if (value.IsInSubnode) named.Add(value.SubnodeNid.Value);
        return (has, named);
    }

    /// <summary>The blocks that hold the heap of the table of a node, and those that hold its rows when they lie in a subnode.</summary>
    public static (HashSet<ulong> Heap, HashSet<ulong> Rows) Blocks(PstFile pst, Nid nid)
    {
        var node = pst.GetNode(nid);
        var heap = HeapOnNode.Read(node);
        uint hnidRows = BinaryPrimitives.ReadUInt32LittleEndian(heap.GetItem(heap.UserRoot).Span.Slice(14));
        var rows = new HashSet<ulong>();
        if (hnidRows != 0 && !Hnid.IsHid(hnidRows) && node.TryGetSubnode(new Nid(hnidRows), out var rowsNode))
            rows = BlocksOf(rowsNode.ReadData());
        return (BlocksOf(node.ReadData()), rows);
    }

    private static HashSet<ulong> BlocksOf(NodeData data) =>
        Enumerable.Range(0, data.BlockCount).Select(i => data.GetBlockEntry(i).Bid.Value).ToHashSet();

    /// <summary>The pages of the heap of a node, as their blocks have them.</summary>
    public static List<HeapPage> Pages(Node node)
    {
        var data = node.ReadData();
        var blocks = new byte[data.BlockCount][];
        for (int i = 0; i < blocks.Length; i++) blocks[i] = data.ReadBlock(i);
        var pages = new List<HeapPage>();
        for (int i = 0; i < blocks.Length; i++)
        {
            var block = blocks[i];
            int headerSize = i == 0 ? 12 : i >= 8 && (i - 8) % 128 == 0 ? 66 : 2;
            int map = BinaryPrimitives.ReadUInt16LittleEndian(block);
            int count = BinaryPrimitives.ReadUInt16LittleEndian(block.AsSpan(map));
            var items = new List<(int, int)>();
            for (int k = 0; k < count; k++)
                items.Add((BinaryPrimitives.ReadUInt16LittleEndian(block.AsSpan(map + 4 + 2 * k)), BinaryPrimitives.ReadUInt16LittleEndian(block.AsSpan(map + 6 + 2 * k))));
            int holder = i < 8 ? 0 : 8 + (i - 8) / 128 * 128;
            int nibble = i < 8 ? i : i - holder;
            int level = (blocks[holder][(i < 8 ? 8 : 2) + nibble / 2] >> (nibble % 2 * 4)) & 0xF;
            pages.Add(new HeapPage(block.Length, headerSize, map, map + 4 + 2 * (count + 1), BinaryPrimitives.ReadUInt16LittleEndian(block.AsSpan(map + 2)), items, level));
        }
        return pages;
    }

    // The fill level of a page with so many free bytes (MS-PST 2.3.1.2).
    private static int Level(int free) =>
        free >= 3584 ? 0 : free >= 2560 ? 1 : free >= 2048 ? 2 : free >= 1792 ? 3 : free >= 1536 ? 4 : free >= 1280 ? 5 :
        free >= 1024 ? 6 : free >= 768 ? 7 : free >= 512 ? 8 : free >= 256 ? 9 : free >= 128 ? 10 : free >= 64 ? 11 :
        free >= 32 ? 12 : free >= 16 ? 13 : free >= 8 ? 14 : 15;
}

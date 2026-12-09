using System;
using System.Buffers.Binary;
using System.Collections.Generic;
using OutlookPst.Foundation;
using OutlookPst.Ndb;

namespace OutlookPst.Ltp;

/// <summary>
/// Changes a table context (MS-PST 2.3.4) of a file that is changed in place, without writing the table anew:
/// rows are added, rows are taken out, and cells of rows get other values. What is written is the blocks of the
/// rows this touches, the pages of the heap that hold the values and the part of the index of the rows it
/// touches, and the lists above them; the rest of the table stays where it is.
/// </summary>
/// <remarks>
/// <para>It does this for a table whose rows lie in a subnode, and gives a row values that fit the heap. <see cref="Open"/>
/// returns null and <see cref="Add"/>, <see cref="Remove"/> and <see cref="Change"/> return false where it cannot;
/// nothing is written before <see cref="Write"/>, so the table can still be written as a whole then.</para>
/// <para>A row that is added goes after the last row. A row that is taken out leaves its place to the last row
/// of the table, which the index then names there: the rows stay one after the other without a gap, and only
/// the two blocks of the two rows are written. This is what Outlook does, as the files it wrote show; [MS-PST]
/// 2.6.2.4.7 has every row after the one taken out move up instead, which writes all of the table after it.
/// The values of the row give up their places in the heap, and a value that lies in a subnode of its own goes
/// with its subnode.</para>
/// <para>The index of the rows (a BTH, MS-PST 2.3.2) takes a record where the ID of the row belongs. An item
/// grows where it is while its page has room; one whose page has none moves to a page that has, and gives up
/// its place. A full item is split in two, which the level above names; at the end of the index, where rows
/// with rising IDs go, the full item stays as it is and a new one beside it takes the record, and room for it
/// to become full is kept in its page: no value is put into that room. An item that loses its last record is
/// given up, and the level above loses the record for it.</para>
/// </remarks>
internal sealed class TableChange
{
    private const int RecordSize = 8;                                                // a row ID and a position, or a key and an item
    private const int MaxRecords = HeapChange.MaxItemSize / RecordSize * RecordSize; // the bytes of a full item
    private const int IndexRoom = 512;  // kept for an item above the lowest level, which grows by a record per full item below
    private const int MaxLevels = 6;
    private const long MaxBytes = 16 << 20; // what is read to be changed and what is added is held until it is written

    private readonly struct Column
    {
        public Column(int offset, int size, int bit, bool inRow, bool usable)
        {
            Offset = offset;
            Size = size;
            Bit = bit;
            InRow = inRow;
            Usable = usable;
        }

        public readonly int Offset, Size, Bit;
        public readonly bool InRow;  // the value lies in the row; else the row names an item of the heap
        public readonly bool Usable; // the cells are as large as the type of the column has them
    }

    // An item of the index on the way to a record, and the record in it.
    private readonly struct Step
    {
        public Step(Hid hid, int index)
        {
            Hid = hid;
            Index = index;
        }

        public readonly Hid Hid;
        public readonly int Index;
    }

    private readonly NdbReader _reader;
    private readonly NodeEntry _node;
    private readonly DataTreeChange _heapData;
    private readonly HeapChange _heap;
    private readonly DataTreeChange _rowData;
    private readonly Nid _rowsNid;
    private readonly Dictionary<uint, Column> _columns = new Dictionary<uint, Column>();
    private readonly List<Column> _valueColumns = new List<Column>();
    private readonly int _rowSize;
    private readonly int _cebOffset;
    private readonly int _rowsPerBlock;
    private readonly int _blocksBefore;
    private readonly int _rowsInLastBlockBefore;
    private readonly Hid _indexHeader;
    private readonly Dictionary<int, byte[]> _blocks = new Dictionary<int, byte[]>(); // the blocks of rows read or made, each with room for all its rows
    private readonly HashSet<int> _changedBlocks = new HashSet<int>();
    private readonly List<Step> _path = new List<Step>();
    private readonly Dictionary<Nid, SlEntry> _subnodes;
    private readonly HashSet<uint> _givenUp = new HashSet<uint>(); // the subnodes with values that the rows named which went or changed
    private int _count;
    private bool _failed;

    private TableChange(NdbReader reader, NodeEntry node)
    {
        _reader = reader;
        _node = node;
        _heapData = new DataTreeChange(reader, node.DataBid);
        _heap = new HeapChange(_heapData);
        if (_heap.ClientSignature != TableContext.ClientSignature)
            throw new NotSupportedException();

        // TCINFO (MS-PST 2.3.4.1): bType, cCols, rgib[4], hidRowIndex, hnidRows, hidIndex, rgTCOLDESC.
        byte[] info = _heap.Get(_heap.UserRoot);
        if (info.Length < 22 || info[0] != TableContext.ClientSignature || info.Length < 22 + info[1] * 8)
            throw new PstFormatException("The file is damaged: a table context has no TCINFO.");
        int columnCount = info[1];
        _cebOffset = BinaryPrimitives.ReadUInt16LittleEndian(info.AsSpan(6));
        _rowSize = BinaryPrimitives.ReadUInt16LittleEndian(info.AsSpan(8));
        int cebSize = (columnCount + 7) / 8;
        if (_rowSize < 8 || _cebOffset + cebSize > _rowSize)
            throw new PstFormatException("The file is damaged: the row layout of a table does not add up.");
        for (int i = 0; i < columnCount; i++)
        {
            var c = info.AsSpan(22 + i * 8);
            uint tag = BinaryPrimitives.ReadUInt32LittleEndian(c);
            int offset = BinaryPrimitives.ReadUInt16LittleEndian(c.Slice(4));
            int size = c[6];
            int bit = c[7];
            if (size is not (1 or 2 or 4 or 8) || offset + size > _cebOffset || bit >= cebSize * 8)
                throw new PstFormatException("The file is damaged: a column of a table lies outside its rows.");
            int fixedSize = PropertyTypes.FixedSize((PropertyType)(tag & 0xFFFF));
            bool inRow = fixedSize is >= 1 and <= 8;
            var column = new Column(offset, size, bit, inRow, size == (inRow ? fixedSize : 4));
            if (!_columns.TryAdd(tag, column)) continue;
            // A row that is taken out gives up the values it names, which only a reference of four bytes can be read as.
            if (!inRow)
            {
                if (!column.Usable) throw new NotSupportedException();
                _valueColumns.Add(column);
            }
        }
        // A row starts with its ID and its version.
        if (!_columns.TryGetValue(TableContextBuilder.TagLtpRowId, out var id) || id.Offset != 0 || id.Size != 4 ||
            !_columns.TryGetValue(TableContextBuilder.TagLtpRowVer, out var version) || version.Offset != 4 || version.Size != 4)
            throw new NotSupportedException();

        // The rows: in a subnode, as many to a block as fit one, the last block as long as its rows.
        uint hnidRows = BinaryPrimitives.ReadUInt32LittleEndian(info.AsSpan(14));
        if (hnidRows == 0 || Hnid.IsHid(hnidRows))
            throw new NotSupportedException();
        _rowsNid = new Nid(hnidRows);
        _subnodes = reader.ReadSubnodeMap(node.SubnodeBid);
        if (!_subnodes.TryGetValue(_rowsNid, out var rows) || rows.BidData.Value == 0)
            throw new PstFormatException("The file is damaged: the rows of a table lie in a subnode it does not have.");
        _rowData = new DataTreeChange(reader, rows.BidData);
        _rowsPerBlock = PstConstants.MaxBlockDataSize / _rowSize;
        _blocksBefore = _rowData.BlockCount;
        int last = _blocksBefore - 1;
        _rowsInLastBlockBefore = _rowData.SizeOf(last) / _rowSize;
        if (_rowsPerBlock == 0 || _rowsInLastBlockBefore == 0 || _rowsInLastBlockBefore > _rowsPerBlock ||
            (last > 0 && _rowData.SizeOf(0) / _rowSize != _rowsPerBlock))
            throw new NotSupportedException();
        long count = (long)last * _rowsPerBlock + _rowsInLastBlockBefore;
        if (count > int.MaxValue / 2)
            throw new NotSupportedException();
        _count = (int)count;

        // The index of the rows (BTHHEADER, MS-PST 2.3.2.1): bType, cbKey, cbEnt, bIdxLevels, hidRoot. Room is
        // kept for the last item of each level, where the rows with rising IDs go.
        _indexHeader = new Hid(BinaryPrimitives.ReadUInt32LittleEndian(info.AsSpan(10)));
        byte[] header = _heap.Get(_indexHeader);
        if (header.Length != 8 || header[0] != BTreeOnHeap.HeaderType)
            throw new PstFormatException("The file is damaged: a table has no index of its rows.");
        if (header[1] != 4 || header[2] != 4 || header[3] > MaxLevels)
            throw new NotSupportedException();
        var hid = new Hid(BinaryPrimitives.ReadUInt32LittleEndian(header.AsSpan(4)));
        for (int level = header[3]; level >= 0; level--)
        {
            byte[] item = Item(hid);
            _heap.KeepRoom(hid, RoomFor(level, item.Length));
            if (level > 0) hid = new Hid(BinaryPrimitives.ReadUInt32LittleEndian(item.AsSpan(item.Length - 4)));
        }
    }

    /// <summary>
    /// Opens the table of a node to change it. Null when it cannot be changed this way: the table has no rows
    /// yet or keeps them in its heap, it is of the kind [MS-PST] does not describe, or it does not read as a table.
    /// </summary>
    public static TableChange? Open(NdbReader reader, NodeEntry node)
    {
        if (reader == null) throw new ArgumentNullException(nameof(reader));
        if (node.DataBid.Value == 0 || node.SubnodeBid.Value == 0) return null;
        try
        {
            return new TableChange(reader, node);
        }
        catch (Exception e) when (e is NotSupportedException or PstFormatException)
        {
            // Writing the table as a whole reads all of it, and says what is wrong with it.
            return null;
        }
    }

    /// <summary>The property tags of the columns.</summary>
    public IEnumerable<uint> Columns => _columns.Keys;

    /// <summary>True when the table has the column.</summary>
    public bool HasColumn(uint tag) => _columns.ContainsKey(tag);

    /// <summary>The number of rows the table has now.</summary>
    public int RowCount => _count;

    /// <summary>The number of rows added.</summary>
    public int RowsAdded { get; private set; }

    /// <summary>The number of rows taken out.</summary>
    public int RowsRemoved { get; private set; }

    /// <summary>The number of rows of which a cell got another value.</summary>
    public int RowsChanged { get; private set; }

    /// <summary>True when a change could not be made: the table has to be written as a whole.</summary>
    public bool Failed => _failed;

    /// <summary>True when there is something to write.</summary>
    public bool Changed => RowsAdded + RowsRemoved + RowsChanged > 0;

    private static int RoomFor(int level, int size) =>
        level == 0 ? MaxRecords - size : Math.Min(MaxRecords - size, IndexRoom);

    /// <summary>True when the table has a row with the ID. False as well when a change before could not be made.</summary>
    public bool HasRow(uint rowId)
    {
        bool found = false;
        Try(() =>
        {
            found = Find(rowId, out _);
            return true;
        });
        return found;
    }

    /// <summary>
    /// Adds a row; <paramref name="cells"/> maps the property tag of a column to its raw value bytes, as for
    /// <see cref="TableContextWriter.AddRow"/>. False when the row cannot be added this way: the table has a row
    /// with the ID, it has no such column or one of another size, a value does not fit the heap, or too much
    /// was changed. What was changed so far is lost then.
    /// </summary>
    public bool Add(uint rowId, IReadOnlyDictionary<uint, byte[]> cells) => Try(() => TryAdd(rowId, cells));

    /// <summary>
    /// Takes a row out. False when it cannot be taken out this way: the table has no row with the ID, it is the
    /// only row, or too much was changed. What was changed so far is lost then.
    /// </summary>
    public bool Remove(uint rowId) => Try(() => TryRemove(rowId));

    /// <summary>
    /// Gives cells of a row other values; <paramref name="cells"/> maps the property tag of a column to its raw
    /// value bytes, or to null for the row to have no value there. A cell that has the value already stays as it
    /// is. False when the row cannot be changed this way: the table has no row with the ID, it has no such
    /// column or one of another size, a value would need a subnode of its own, or too much was changed. What
    /// was changed so far is lost then.
    /// </summary>
    public bool Change(uint rowId, IReadOnlyDictionary<uint, byte[]?> cells) => Try(() => TryChange(rowId, cells));

    private bool Try(Func<bool> change)
    {
        if (_failed) return false;
        try
        {
            if (!change()) _failed = true;
        }
        catch (Exception e) when (e is NotSupportedException or PstFormatException)
        {
            _failed = true;
        }
        return !_failed;
    }

    // What is held until it is written stays within bounds; a table of which that much changes is written as a whole.
    private bool Within() => _heap.BytesAdded + (long)(_heap.PagesRead + _blocks.Count) * PstConstants.MaxBlockDataSize <= MaxBytes;

    private bool TryAdd(uint rowId, IReadOnlyDictionary<uint, byte[]> cells)
    {
        if (Find(rowId, out _)) return false;
        var path = new List<Step>(_path);
        int position = _count;
        var row = Row(position, change: true);
        row.Clear();
        BinaryPrimitives.WriteUInt32LittleEndian(row, rowId);
        BinaryPrimitives.WriteUInt32LittleEndian(row.Slice(4), (uint)position);
        Mark(row, _columns[TableContextBuilder.TagLtpRowId], true);
        Mark(row, _columns[TableContextBuilder.TagLtpRowVer], true);

        foreach (var (tag, data) in cells)
        {
            if (tag == TableContextBuilder.TagLtpRowId) continue;
            if (!_columns.TryGetValue(tag, out var column) || !column.Usable) return false;
            if (tag == TableContextBuilder.TagLtpRowVer)
            {
                if (data != null && data.Length >= 4) data.AsSpan(0, 4).CopyTo(row.Slice(4));
                continue;
            }
            Mark(row, column, true);
            if (data == null || data.Length == 0) continue;
            if (column.InRow)
            {
                data.AsSpan(0, Math.Min(data.Length, column.Size)).CopyTo(row.Slice(column.Offset));
            }
            else
            {
                if (data.Length > HeapChange.MaxItemSize) return false; // it would need a subnode of its own
                BinaryPrimitives.WriteUInt32LittleEndian(row.Slice(column.Offset), _heap.Add(data).Value);
            }
        }

        if (!Insert(path, rowId, (uint)position)) return false;
        _count++;
        RowsAdded++;
        return Within();
    }

    private bool TryRemove(uint rowId)
    {
        // A table without rows names no rows and no items of an index: it is laid out anew.
        if (_count <= 1 || !Find(rowId, out uint value)) return false;
        var path = new List<Step>(_path);
        int position = PositionOf(value, rowId);

        // Its values give up their places in the heap.
        var row = Row(position, change: false);
        foreach (var column in _valueColumns)
        {
            if (!Has(row, column)) continue;
            uint hnid = BinaryPrimitives.ReadUInt32LittleEndian(row.Slice(column.Offset));
            if (hnid == 0) continue;
            if (Hnid.IsHid(hnid)) _heap.Free(new Hid(hnid));
            else GiveUp(hnid);
        }
        Delete(path);

        // The last row takes its place, and the index names it there.
        int last = _count - 1;
        if (position != last)
        {
            var moved = Row(last, change: false);
            uint movedId = BinaryPrimitives.ReadUInt32LittleEndian(moved);
            moved.CopyTo(Row(position, change: true));
            if (!Find(movedId, out uint was) || was != (uint)last)
                throw new PstFormatException("The file is damaged: the index of a table does not name its last row.");
            var leaf = _path[_path.Count - 1];
            var item = (byte[])_heap.Get(leaf.Hid).Clone();
            BinaryPrimitives.WriteUInt32LittleEndian(item.AsSpan(leaf.Index * RecordSize + 4), (uint)position);
            _heap.Set(leaf.Hid, item);
        }
        _count--;
        RowsRemoved++;
        return Within();
    }

    private bool TryChange(uint rowId, IReadOnlyDictionary<uint, byte[]?> cells)
    {
        if (!Find(rowId, out uint value)) return false;
        int position = PositionOf(value, rowId);
        var row = Row(position, change: false);
        bool changed = false;
        Span<byte> cell = stackalloc byte[8];
        foreach (var (tag, data) in cells)
        {
            if (tag == TableContextBuilder.TagLtpRowId || tag == TableContextBuilder.TagLtpRowVer) continue;
            if (!_columns.TryGetValue(tag, out var column) || !column.Usable) return false;
            bool has = Has(row, column);
            var inRow = row.Slice(column.Offset, column.Size);
            if (column.InRow)
            {
                var now = cell.Slice(0, column.Size);
                now.Clear();
                if (data != null) data.AsSpan(0, Math.Min(data.Length, column.Size)).CopyTo(now);
                if (has == (data != null) && inRow.SequenceEqual(now)) continue;
                now.CopyTo(inRow);
            }
            else
            {
                uint old = has ? BinaryPrimitives.ReadUInt32LittleEndian(inRow) : 0;
                bool inHeap = old != 0 && Hnid.IsHid(old);
                var hid = new Hid(old);
                uint named = 0;
                if (data == null || data.Length == 0)
                {
                    if (old == 0 && has == (data != null)) continue;
                    if (inHeap) _heap.Free(hid);
                    else if (old != 0) GiveUp(old);
                }
                else
                {
                    if (data.Length > HeapChange.MaxItemSize) return false; // it would need a subnode of its own
                    byte[]? before = inHeap ? _heap.Get(hid) : null;
                    if (before == null)
                    {
                        // The value it had in a subnode of its own goes; the new one fits the heap.
                        if (old != 0) GiveUp(old);
                        named = _heap.Add(data).Value;
                    }
                    else if (before.AsSpan().SequenceEqual(data))
                    {
                        continue;
                    }
                    else
                    {
                        // The value stays where it is when it fits there, so the row names it as before.
                        named = old;
                        if (before.Length == data.Length) _heap.Set(hid, data);
                        else if (before.Length > data.Length) _heap.Shrink(hid, data);
                        else if (!_heap.TryGrow(hid, data, leaveRoomKept: true))
                        {
                            _heap.Free(hid);
                            named = _heap.Add(data).Value;
                        }
                    }
                }
                // A value that changed where it is leaves the row as it is: its block is not written.
                changed = true;
                if (named == old && has == (data != null)) continue;
                BinaryPrimitives.WriteUInt32LittleEndian(inRow, named);
            }
            Mark(row, column, data != null);
            changed = true;
            _changedBlocks.Add(position / _rowsPerBlock);
        }
        if (changed) RowsChanged++;
        return Within();
    }

    // A value in a subnode of its own that a row named: the subnode goes when the table is written, unless
    // another row names it too then.
    private void GiveUp(uint nid)
    {
        if (nid == _rowsNid.Value || !_subnodes.ContainsKey(new Nid(nid)))
            throw new PstFormatException("The file is damaged: a row of a table names a value in a subnode the table does not have.");
        _givenUp.Add(nid);
    }

    // The cell existence bitmap at the end of a row has a bit for every column (MS-PST 2.3.4.4.1).
    private void Mark(Span<byte> row, Column column, bool has)
    {
        byte bit = (byte)(0x80 >> (column.Bit % 8));
        if (has) row[_cebOffset + column.Bit / 8] |= bit;
        else row[_cebOffset + column.Bit / 8] &= (byte)~bit;
    }

    private bool Has(ReadOnlySpan<byte> row, Column column) => (row[_cebOffset + column.Bit / 8] & (0x80 >> (column.Bit % 8))) != 0;

    // The row at a position, in the block it lies in, which is read the first time a row of it is asked for.
    private Span<byte> Row(int position, bool change)
    {
        int at = position / _rowsPerBlock;
        if (!_blocks.TryGetValue(at, out var block))
        {
            block = new byte[_rowsPerBlock * _rowSize];
            if (at < _blocksBefore)
            {
                byte[] old = _rowData.Read(at);
                int rows = at == _blocksBefore - 1 ? _rowsInLastBlockBefore : _rowsPerBlock;
                if (old.Length < rows * _rowSize)
                    throw new PstFormatException("The file is damaged: a block of the rows of a table is shorter than its rows.");
                old.AsSpan(0, rows * _rowSize).CopyTo(block);
            }
            _blocks[at] = block;
        }
        if (change) _changedBlocks.Add(at);
        return block.AsSpan(position % _rowsPerBlock * _rowSize, _rowSize);
    }

    // The position the index gives for a row, which is where the row lies.
    private int PositionOf(uint value, uint rowId)
    {
        if (value >= (uint)_count || BinaryPrimitives.ReadUInt32LittleEndian(Row((int)value, change: false)) != rowId)
            throw new PstFormatException("The file is damaged: the index of a table names a row where it is not.");
        return (int)value;
    }

    private byte[] Item(Hid hid)
    {
        byte[] item = _heap.Get(hid);
        if (item.Length == 0 || item.Length % RecordSize != 0)
            throw new PstFormatException("The file is damaged: an item of the index of a table does not hold whole records.");
        return item;
    }

    private static uint KeyAt(byte[] item, int index) => BinaryPrimitives.ReadUInt32LittleEndian(item.AsSpan(index * RecordSize));

    private static byte[] Record(uint key, uint value)
    {
        var record = new byte[RecordSize];
        BinaryPrimitives.WriteUInt32LittleEndian(record, key);
        BinaryPrimitives.WriteUInt32LittleEndian(record.AsSpan(4), value);
        return record;
    }

    // The number of records of an item with a key below the one given, or not above it.
    private static int Below(byte[] item, uint key, bool orEqual)
    {
        int low = 0, high = item.Length / RecordSize;
        while (low < high)
        {
            int middle = (low + high) / 2;
            uint at = KeyAt(item, middle);
            if (at < key || (orEqual && at == key)) low = middle + 1;
            else high = middle;
        }
        return low;
    }

    // Looks a row ID up in the index, and leaves in _path the items gone through from the top with the record
    // taken in each: in the lowest item the record of the ID or, without one, the place where it would go.
    private bool Find(uint key, out uint value)
    {
        _path.Clear();
        value = 0;
        byte[] header = _heap.Get(_indexHeader);
        var hid = new Hid(BinaryPrimitives.ReadUInt32LittleEndian(header.AsSpan(4)));
        for (int level = header[3]; level > 0; level--)
        {
            byte[] item = Item(hid);
            int index = Math.Max(0, Below(item, key, orEqual: true) - 1);
            _path.Add(new Step(hid, index));
            hid = new Hid(BinaryPrimitives.ReadUInt32LittleEndian(item.AsSpan(index * RecordSize + 4)));
        }
        byte[] leaf = Item(hid);
        int at = Below(leaf, key, orEqual: false);
        _path.Add(new Step(hid, at));
        if (at * RecordSize == leaf.Length || KeyAt(leaf, at) != key) return false;
        value = BinaryPrimitives.ReadUInt32LittleEndian(leaf.AsSpan(at * RecordSize + 4));
        return true;
    }

    // True when the item at a depth of the path is the last one of its level.
    private bool IsLast(List<Step> path, int depth)
    {
        for (int d = 0; d < depth; d++)
            if ((path[d].Index + 1) * RecordSize != _heap.Get(path[d].Hid).Length) return false;
        return true;
    }

    // Puts a record into the index where the path ends. An item that is full is split, and the level above gets
    // a record for the new item; false when the index would get more levels than are gone through.
    private bool Insert(List<Step> path, uint key, uint value)
    {
        byte[] record = Record(key, value);
        int index = path[path.Count - 1].Index;
        for (int depth = path.Count - 1; ; depth--)
        {
            int level = path.Count - 1 - depth;
            var hid = path[depth].Hid;
            byte[] item = _heap.Get(hid);
            bool last = IsLast(path, depth);
            if (item.Length + RecordSize <= MaxRecords)
            {
                byte[] grown = With(item, index, record);
                if (!_heap.TryGrow(hid, grown, leaveRoomKept: !last))
                {
                    // Its page is full: it moves, and what named it names it where it is now.
                    var moved = _heap.Add(grown, last ? RoomFor(level, grown.Length) : 0);
                    _heap.Free(hid);
                    path[depth] = new Step(moved, path[depth].Index);
                    if (depth == 0) SetRoot(moved, level);
                    else SetChild(path[depth - 1], moved);
                }
                if (index == 0) SetFirstKey(path, depth, grown);
                return true;
            }

            // Full. At the end of the index a new item beside it takes the record, as rows mostly come with
            // rising IDs and the full item would stay half empty otherwise; anywhere else the records are halved.
            byte[] right;
            if (last && index * RecordSize == item.Length)
            {
                right = record;
            }
            else
            {
                byte[] all = With(item, index, record);
                int keep = (all.Length / RecordSize + 1) / 2 * RecordSize;
                item = all.AsSpan(0, keep).ToArray();
                right = all.AsSpan(keep).ToArray();
                _heap.Shrink(hid, item);
                if (index == 0) SetFirstKey(path, depth, item);
            }
            if (last) _heap.KeepRoom(hid, 0);
            var added = _heap.Add(right, last ? RoomFor(level, right.Length) : 0);
            record = Record(KeyAt(right, 0), added.Value);
            if (depth == 0)
            {
                if (path.Count > MaxLevels) return false;
                var root = new byte[2 * RecordSize];
                item.AsSpan(0, 4).CopyTo(root);
                BinaryPrimitives.WriteUInt32LittleEndian(root.AsSpan(4), hid.Value);
                record.CopyTo(root, RecordSize);
                SetRoot(_heap.Add(root, RoomFor(level + 1, root.Length)), level + 1);
                return true;
            }
            index = path[depth - 1].Index + 1;
        }
    }

    // Takes the record out of the index that the path ends at. An item that loses its only record is given up,
    // and the level above loses the record for it.
    private void Delete(List<Step> path)
    {
        for (int depth = path.Count - 1; ; depth--)
        {
            var hid = path[depth].Hid;
            int index = path[depth].Index;
            byte[] item = _heap.Get(hid);
            if (item.Length > RecordSize)
            {
                var shrunk = new byte[item.Length - RecordSize];
                item.AsSpan(0, index * RecordSize).CopyTo(shrunk);
                item.AsSpan((index + 1) * RecordSize).CopyTo(shrunk.AsSpan(index * RecordSize));
                _heap.Shrink(hid, shrunk);
                if (index == 0) SetFirstKey(path, depth, shrunk);
                return;
            }
            if (depth == 0)
                throw new PstFormatException("The file is damaged: the index of a table has fewer records than the table has rows.");
            _heap.Free(hid);
        }
    }

    private static byte[] With(byte[] item, int index, byte[] record)
    {
        var grown = new byte[item.Length + RecordSize];
        item.AsSpan(0, index * RecordSize).CopyTo(grown);
        record.CopyTo(grown, index * RecordSize);
        item.AsSpan(index * RecordSize).CopyTo(grown.AsSpan((index + 1) * RecordSize));
        return grown;
    }

    private void SetRoot(Hid root, int levels)
    {
        var header = (byte[])_heap.Get(_indexHeader).Clone();
        header[3] = (byte)levels;
        BinaryPrimitives.WriteUInt32LittleEndian(header.AsSpan(4), root.Value);
        _heap.Set(_indexHeader, header);
    }

    private void SetChild(Step parent, Hid child)
    {
        var item = (byte[])_heap.Get(parent.Hid).Clone();
        BinaryPrimitives.WriteUInt32LittleEndian(item.AsSpan(parent.Index * RecordSize + 4), child.Value);
        _heap.Set(parent.Hid, item);
    }

    // An item got another first record: the record for it in the level above has that key, and so on upwards
    // while the record is the first one of its item (MS-PST 2.6.2.2.4).
    private void SetFirstKey(List<Step> path, int depth, byte[] item)
    {
        for (int d = depth - 1; d >= 0; d--)
        {
            var parent = (byte[])_heap.Get(path[d].Hid).Clone();
            item.AsSpan(0, 4).CopyTo(parent.AsSpan(path[d].Index * RecordSize));
            _heap.Set(path[d].Hid, parent);
            if (path[d].Index != 0) return;
        }
    }

    /// <summary>
    /// Writes what the changes need, and returns the data and the subnodes of the table as they are now, for
    /// the node to be given. The blocks of the table that stay are referred to once more: the lists of the file
    /// that name them lose their reference when the node gets its new data.
    /// </summary>
    public (Bid Data, Bid Subnodes) Write(NdbUpdater updater)
    {
        if (updater == null) throw new ArgumentNullException(nameof(updater));
        if (_failed) throw new InvalidOperationException("A change could not be made; the table has to be written as a whole.");

        // A subnode with a value goes when no row names it any more. Each such value has a subnode of its own
        // in the files Outlook wrote, but nothing says that it must: the rows are gone through once to make sure.
        int blocks = (_count + _rowsPerBlock - 1) / _rowsPerBlock;
        for (int at = 0; at < blocks && _givenUp.Count > 0; at++)
        {
            ReadOnlySpan<byte> block = _blocks.TryGetValue(at, out var held) ? held : _rowData.Read(at);
            int rows = Math.Min(_rowsPerBlock, _count - at * _rowsPerBlock);
            if (block.Length < rows * _rowSize)
                throw new PstFormatException("The file is damaged: a block of the rows of a table is shorter than its rows.");
            for (int i = 0; i < rows; i++)
            {
                var row = block.Slice(i * _rowSize, _rowSize);
                foreach (var column in _valueColumns)
                    if (Has(row, column)) _givenUp.Remove(BinaryPrimitives.ReadUInt32LittleEndian(row.Slice(column.Offset)));
            }
        }

        // Every block of rows before the last one is a full block; the last one is as long as its rows.
        for (int at = 0; at < blocks; at++)
        {
            int size = at < blocks - 1 ? PstConstants.MaxBlockDataSize : (_count - at * _rowsPerBlock) * _rowSize;
            bool there = at < _blocksBefore;
            if (there && !_changedBlocks.Contains(at) && _rowData.SizeOf(at) == size) continue;
            Row(at * _rowsPerBlock, change: false);
            var block = new byte[size];
            _blocks[at].AsSpan(0, Math.Min(size, _rowsPerBlock * _rowSize)).CopyTo(block);
            if (there) _rowData.Replace(at, block);
            else _rowData.Append(block);
        }
        for (int at = _blocksBefore; at > blocks; at--) _rowData.RemoveLast();

        _heap.Flush();
        Bid data = _heapData.Write(updater);
        if (data == _node.DataBid) updater.AddReference(data);
        Bid subnodes = _node.SubnodeBid;
        if (_rowData.Changed || _givenUp.Count > 0)
            subnodes = SubnodeListChange.ReplaceData(_reader, updater, subnodes, _rowsNid, _rowData.Write(updater), _givenUp);
        else
            updater.AddReference(subnodes);
        return (data, subnodes);
    }
}

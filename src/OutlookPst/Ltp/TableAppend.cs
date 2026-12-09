using System;
using System.Buffers.Binary;
using System.Collections.Generic;
using OutlookPst.Foundation;
using OutlookPst.Ndb;

namespace OutlookPst.Ltp;

/// <summary>
/// Adds rows to a table context (MS-PST 2.3.4) of a file that is changed in place, without writing the table anew:
/// the rows go after the last row of the row matrix, their values into the heap, and their IDs at the end of the
/// index of the rows. What is written is the last block of the rows, the pages of the heap that take the values
/// and hold the end of the index, and the lists above them; the rest of the table stays where it is.
/// </summary>
/// <remarks>
/// <para>It does this for a table whose rows lie in a subnode, for rows with IDs above every ID the table has, and
/// for values that fit the heap. <see cref="Open"/> returns null and <see cref="Add"/> false where that does not
/// hold; nothing is written before <see cref="Write"/>, so the table can still be written as a whole then.</para>
/// <para>The index of the rows grows at its end. The item that holds the last IDs grows where it is while its
/// page has room, and room for it to become full is kept there: no value is put into that room. An item whose
/// page has no room left moves to a page that has, and gives up its place; a full one gets a new item beside it,
/// which the level above names.</para>
/// </remarks>
internal sealed class TableAppend
{
    private const int RecordSize = 8;                                                // a row ID and a position, or a key and an item
    private const int MaxRecords = HeapChange.MaxItemSize / RecordSize * RecordSize; // the bytes of a full item
    private const int IndexRoom = 512;  // kept for an item above the lowest level, which grows by a record per full item below
    private const int MaxLevels = 6;
    private const long MaxBytes = 16 << 20; // what is added is held until it is written

    private readonly struct Column
    {
        public Column(int offset, int size, int bit)
        {
            Offset = offset;
            Size = size;
            Bit = bit;
        }

        public readonly int Offset, Size, Bit;
    }

    private readonly NdbReader _reader;
    private readonly NodeEntry _node;
    private readonly DataTreeChange _heapData;
    private readonly HeapChange _heap;
    private readonly DataTreeChange _rowData;
    private readonly Nid _rowsNid;
    private readonly Dictionary<uint, Column> _columns = new Dictionary<uint, Column>();
    private readonly int _rowSize;
    private readonly int _cebOffset;
    private readonly int _rowsPerBlock;
    private readonly int _rowsInLastBlock;
    private readonly int _rowsBefore;
    private readonly Hid _indexHeader;
    private readonly List<Hid> _path = new List<Hid>(); // the last item of each level of the index, from the lowest
    private readonly List<byte[]> _rows = new List<byte[]>();
    private uint _lastRowId;
    private bool _failed;

    private TableAppend(NdbReader reader, NodeEntry node)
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
            var column = new Column(BinaryPrimitives.ReadUInt16LittleEndian(c.Slice(4)), c[6], c[7]);
            if (column.Size is not (1 or 2 or 4 or 8) || column.Offset + column.Size > _cebOffset || column.Bit >= cebSize * 8)
                throw new PstFormatException("The file is damaged: a column of a table lies outside its rows.");
            _columns.TryAdd(BinaryPrimitives.ReadUInt32LittleEndian(c), column);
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
        if (!reader.ReadSubnodeMap(node.SubnodeBid).TryGetValue(_rowsNid, out var rows) || rows.BidData.Value == 0)
            throw new PstFormatException("The file is damaged: the rows of a table lie in a subnode it does not have.");
        _rowData = new DataTreeChange(reader, rows.BidData);
        _rowsPerBlock = PstConstants.MaxBlockDataSize / _rowSize;
        int last = _rowData.BlockCount - 1;
        _rowsInLastBlock = _rowData.SizeOf(last) / _rowSize;
        if (_rowsPerBlock == 0 || _rowsInLastBlock == 0 || _rowsInLastBlock > _rowsPerBlock ||
            (last > 0 && _rowData.SizeOf(0) / _rowSize != _rowsPerBlock))
            throw new NotSupportedException();
        long count = (long)last * _rowsPerBlock + _rowsInLastBlock;
        if (count > int.MaxValue / 2)
            throw new NotSupportedException();
        _rowsBefore = (int)count;

        // The index of the rows (BTHHEADER, MS-PST 2.3.2.1): bType, cbKey, cbEnt, bIdxLevels, hidRoot.
        _indexHeader = new Hid(BinaryPrimitives.ReadUInt32LittleEndian(info.AsSpan(10)));
        byte[] header = _heap.Get(_indexHeader);
        if (header.Length != 8 || header[0] != BTreeOnHeap.HeaderType)
            throw new PstFormatException("The file is damaged: a table has no index of its rows.");
        if (header[1] != 4 || header[2] != 4 || header[3] > MaxLevels)
            throw new NotSupportedException();
        var hid = new Hid(BinaryPrimitives.ReadUInt32LittleEndian(header.AsSpan(4)));
        for (int level = header[3]; level >= 0; level--)
        {
            byte[] item = _heap.Get(hid);
            if (item.Length == 0 || item.Length % RecordSize != 0)
                throw new PstFormatException("The file is damaged: an item of the index of a table does not hold whole records.");
            _path.Insert(0, hid);
            _heap.KeepRoom(hid, RoomFor(level, item.Length));
            if (level == 0) _lastRowId = BinaryPrimitives.ReadUInt32LittleEndian(item.AsSpan(item.Length - RecordSize));
            else hid = new Hid(BinaryPrimitives.ReadUInt32LittleEndian(item.AsSpan(item.Length - 4)));
        }
    }

    /// <summary>
    /// Opens the table of a node to add rows to it. Null when rows cannot be added this way: the table has none
    /// yet or keeps them in its heap, it is of the kind [MS-PST] does not describe, or it does not read as a table.
    /// </summary>
    public static TableAppend? Open(NdbReader reader, NodeEntry node)
    {
        if (reader == null) throw new ArgumentNullException(nameof(reader));
        if (node.DataBid.Value == 0 || node.SubnodeBid.Value == 0) return null;
        try
        {
            return new TableAppend(reader, node);
        }
        catch (Exception e) when (e is NotSupportedException or PstFormatException)
        {
            // Writing the table as a whole reads all of it, and says what is wrong with it.
            return null;
        }
    }

    /// <summary>True when the table has the column.</summary>
    public bool HasColumn(uint tag) => _columns.ContainsKey(tag);

    /// <summary>The number of rows added.</summary>
    public int RowsAdded => _rows.Count;

    private static int RoomFor(int level, int size) =>
        level == 0 ? MaxRecords - size : Math.Min(MaxRecords - size, IndexRoom);

    /// <summary>
    /// Adds a row; <paramref name="cells"/> maps the property tag of a column to its raw value bytes, as for
    /// <see cref="TableContextWriter.AddRow"/>. False when the row cannot be added this way: its ID is not above
    /// those of the table, the table has no such column or one of another size, a value does not fit the heap,
    /// or too much was added. The rows added so far are lost then.
    /// </summary>
    public bool Add(uint rowId, IReadOnlyDictionary<uint, byte[]> cells)
    {
        if (_failed) return false;
        try
        {
            if (!TryAdd(rowId, cells)) _failed = true;
        }
        catch (Exception e) when (e is NotSupportedException or PstFormatException)
        {
            _failed = true;
        }
        return !_failed;
    }

    private bool TryAdd(uint rowId, IReadOnlyDictionary<uint, byte[]> cells)
    {
        if (rowId <= _lastRowId) return false;
        int position = _rowsBefore + _rows.Count;
        var row = new byte[_rowSize];
        BinaryPrimitives.WriteUInt32LittleEndian(row, rowId);
        BinaryPrimitives.WriteUInt32LittleEndian(row.AsSpan(4), (uint)position);
        Mark(row, _columns[TableContextBuilder.TagLtpRowId]);
        Mark(row, _columns[TableContextBuilder.TagLtpRowVer]);

        foreach (var (tag, data) in cells)
        {
            if (tag == TableContextBuilder.TagLtpRowId) continue;
            if (!_columns.TryGetValue(tag, out var column)) return false;
            if (tag == TableContextBuilder.TagLtpRowVer)
            {
                if (data != null && data.Length >= 4) data.AsSpan(0, 4).CopyTo(row.AsSpan(4));
                continue;
            }
            int fixedSize = PropertyTypes.FixedSize((PropertyType)(tag & 0xFFFF));
            bool inRow = fixedSize is >= 0 and <= 8;
            if (column.Size != (fixedSize is >= 1 and <= 8 ? fixedSize : 4)) return false;
            Mark(row, column);
            if (data == null || data.Length == 0) continue;
            if (inRow)
            {
                data.AsSpan(0, Math.Min(data.Length, column.Size)).CopyTo(row.AsSpan(column.Offset));
            }
            else
            {
                if (data.Length > HeapChange.MaxItemSize) return false; // it would need a subnode of its own
                BinaryPrimitives.WriteUInt32LittleEndian(row.AsSpan(column.Offset), _heap.Add(data).Value);
            }
        }

        if (!Index(rowId, (uint)position)) return false;
        _rows.Add(row);
        _lastRowId = rowId;
        return _heap.BytesAdded + (long)_rows.Count * _rowSize <= MaxBytes;
    }

    // The cell existence bitmap at the end of a row has a bit for every column (MS-PST 2.3.4.4.1).
    private void Mark(byte[] row, Column column) => row[_cebOffset + column.Bit / 8] |= (byte)(0x80 >> (column.Bit % 8));

    // Adds a record at the end of the index: to the last item of the lowest level, and where an item is full, to
    // a new item beside it, which the level above gets a record for.
    private bool Index(uint key, uint value)
    {
        var record = new byte[RecordSize];
        BinaryPrimitives.WriteUInt32LittleEndian(record, key);
        BinaryPrimitives.WriteUInt32LittleEndian(record.AsSpan(4), value);

        for (int level = 0; ; level++)
        {
            var hid = _path[level];
            byte[] item = _heap.Get(hid);
            bool top = level == _path.Count - 1;
            if (item.Length + RecordSize <= MaxRecords)
            {
                var grown = new byte[item.Length + RecordSize];
                item.CopyTo(grown, 0);
                record.CopyTo(grown, item.Length);
                if (_heap.TryGrow(hid, grown)) return true;

                // Its page is full: it moves, and what named it names it where it is now.
                var moved = _heap.Add(grown, RoomFor(level, grown.Length));
                _heap.Free(hid);
                _path[level] = moved;
                if (top) SetRoot(moved, level);
                else SetLastChild(_path[level + 1], moved);
                return true;
            }

            // Full: a new item beside it takes the record, and the level above names the new item by its first key.
            _heap.KeepRoom(hid, 0);
            var added = _heap.Add(record, RoomFor(level, RecordSize));
            _path[level] = added;
            if (top)
            {
                if (_path.Count > MaxLevels) return false;
                var root = new byte[2 * RecordSize];
                item.AsSpan(0, 4).CopyTo(root);
                BinaryPrimitives.WriteUInt32LittleEndian(root.AsSpan(4), hid.Value);
                BinaryPrimitives.WriteUInt32LittleEndian(root.AsSpan(8), key);
                BinaryPrimitives.WriteUInt32LittleEndian(root.AsSpan(12), added.Value);
                var rootHid = _heap.Add(root, RoomFor(level + 1, root.Length));
                _path.Add(rootHid);
                SetRoot(rootHid, level + 1);
                return true;
            }
            // The record is the new item now; the level above gets one of its own.
            record = new byte[RecordSize];
            BinaryPrimitives.WriteUInt32LittleEndian(record, key);
            BinaryPrimitives.WriteUInt32LittleEndian(record.AsSpan(4), added.Value);
        }
    }

    private void SetRoot(Hid root, int levels)
    {
        var header = (byte[])_heap.Get(_indexHeader).Clone();
        header[3] = (byte)levels;
        BinaryPrimitives.WriteUInt32LittleEndian(header.AsSpan(4), root.Value);
        _heap.Set(_indexHeader, header);
    }

    private void SetLastChild(Hid parent, Hid child)
    {
        var item = (byte[])_heap.Get(parent).Clone();
        BinaryPrimitives.WriteUInt32LittleEndian(item.AsSpan(item.Length - 4), child.Value);
        _heap.Set(parent, item);
    }

    /// <summary>
    /// Writes what the rows added need, and returns the data and the subnodes of the table as they are now, for
    /// the node to be given. The blocks of the table that stay are referred to once more: the lists of the file
    /// that name them lose their reference when the node gets its new data.
    /// </summary>
    public (Bid Data, Bid Subnodes) Write(NdbUpdater updater)
    {
        if (updater == null) throw new ArgumentNullException(nameof(updater));
        if (_failed) throw new InvalidOperationException("A row could not be added; the table has to be written as a whole.");

        // The last block of the rows is filled up; every block before the last one is a full block.
        int next = 0;
        int lastBlock = _rowData.BlockCount - 1;
        int fits = Math.Min(_rowsPerBlock - _rowsInLastBlock, _rows.Count);
        bool more = _rows.Count > fits;
        if (fits > 0 || (more && _rowData.SizeOf(lastBlock) != PstConstants.MaxBlockDataSize))
        {
            byte[] old = _rowData.Read(lastBlock);
            int rows = _rowsInLastBlock + fits;
            var block = new byte[more ? PstConstants.MaxBlockDataSize : rows * _rowSize];
            old.AsSpan(0, _rowsInLastBlock * _rowSize).CopyTo(block);
            for (int i = _rowsInLastBlock; i < rows; i++) _rows[next++].CopyTo(block, i * _rowSize);
            _rowData.Replace(lastBlock, block);
        }
        while (next < _rows.Count)
        {
            int rows = Math.Min(_rowsPerBlock, _rows.Count - next);
            var block = new byte[next + rows < _rows.Count ? PstConstants.MaxBlockDataSize : rows * _rowSize];
            for (int i = 0; i < rows; i++) _rows[next++].CopyTo(block, i * _rowSize);
            _rowData.Append(block);
        }

        _heap.Flush();
        Bid data = _heapData.Write(updater);
        if (data == _node.DataBid) updater.AddReference(data);
        Bid rowsBid = _rowData.Write(updater);
        Bid subnodes = SubnodeListChange.ReplaceData(_reader, updater, _node.SubnodeBid, _rowsNid, rowsBid);
        return (data, subnodes);
    }
}

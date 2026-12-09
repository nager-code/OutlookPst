using System;
using System.Collections.Generic;
using OutlookPst.Foundation;

namespace OutlookPst.Ltp;

/// <summary>
/// Writes a Table Context (MS-PST 2.3.4) row by row. A row is laid out when it is added, and the blocks of the
/// heap and of the row matrix are handed on as they fill, so a table of very many rows is never held as a whole:
/// what stays until the end is the ID of every row, for the index of the rows.
/// </summary>
internal sealed class TableContextWriter
{
    private const byte TcType = 0x7C;
    private const byte BthType = 0xB5;
    private const int BlockSize = PstConstants.MaxBlockDataSize;

    /// <summary>Takes the parts of a table as they are done.</summary>
    internal interface ISink
    {
        /// <summary>
        /// A block of the heap, with its place among them. They do not come in their order: the first one comes
        /// when the table is finished, and one that notes the fill levels of the 128 blocks it starts (8, 136, …)
        /// once they are full.
        /// </summary>
        void HeapBlock(int index, byte[] block);

        /// <summary>
        /// The rows of one block of a row matrix that is not in the heap, in their order. Every block but the
        /// <paramref name="last"/> holds as many rows as fit a block and has to be stored as a full block.
        /// </summary>
        void RowBlock(byte[] rows, bool last);

        /// <summary>A cell value too large for the heap, which goes to the subnode <paramref name="nid"/>.</summary>
        void LargeCell(Nid nid, byte[] data);
    }

    private sealed class Column
    {
        public uint Tag;
        public byte CbData;
        public byte IBit;
        public ushort IbData;
        public bool InRow; // the value is in the row; otherwise the row holds where the value is
    }

    private readonly Column[] _columns;
    private readonly ISink _sink;
    private readonly HeapOnNodeBuilder _hn;
    private readonly ushort[] _rgib = new ushort[4];
    private readonly int _rowSize;
    private readonly int _cebSize;
    private readonly int _rowsPerBlock;
    private readonly List<uint> _rowIds = new List<uint>();

    private byte[]? _rowBlock;     // the rows of the block being filled
    private int _rowsInBlock;
    private bool _rowBlocksHandedOn;
    private int _nextSubnodeIndex = 1;
    private bool _finished;

    /// <param name="columns">The columns in the order they were added, the two every table starts with included.</param>
    /// <param name="sink">Takes the blocks.</param>
    public TableContextWriter(IReadOnlyList<(uint Tag, PropertyType Type)> columns, ISink sink)
    {
        _sink = sink ?? throw new ArgumentNullException(nameof(sink));
        _columns = new Column[columns.Count];
        for (int i = 0; i < columns.Count; i++)
        {
            int fixedSize = PropertyTypes.FixedSize(columns[i].Type);
            bool inRow = fixedSize >= 0 && fixedSize <= 8;
            _columns[i] = new Column
            {
                Tag = columns[i].Tag,
                CbData = (byte)(fixedSize >= 1 && fixedSize <= 8 ? fixedSize : 4), // otherwise a 4-byte HNID
                IBit = (byte)i,
                InRow = inRow,
            };
        }
        AssignIbData();
        _rowSize = _rgib[3];
        _cebSize = (_columns.Length + 7) / 8;
        _rowsPerBlock = BlockSize / _rowSize;
        _hn = new HeapOnNodeBuilder(HeapOnNodeBuilder.ClientSigTc, sink.HeapBlock);
    }

    /// <summary>What takes the blocks.</summary>
    public ISink Sink => _sink;

    /// <summary>The number of rows added.</summary>
    public int RowCount => _rowIds.Count;

    /// <summary>The size of a row in bytes.</summary>
    public int RowSize => _rowSize;

    private void AssignIbData()
    {
        // The two required columns are fixed at the start of the 4-byte group; the others follow by width.
        int cursor = 8; // LtpRowId@0, LtpRowVer@4
        _columns[0].IbData = 0;
        _columns[1].IbData = 4;
        foreach (int width in new[] { 8, 4, 2, 1 })
        {
            for (int i = 2; i < _columns.Length; i++)
                if (_columns[i].CbData == width) { _columns[i].IbData = (ushort)cursor; cursor += width; }
            if (width == 4) _rgib[0] = (ushort)cursor;
            else if (width == 2) _rgib[1] = (ushort)cursor;
            else if (width == 1) _rgib[2] = (ushort)cursor;
        }
        _rgib[3] = (ushort)(cursor + (_columns.Length + 7) / 8);
    }

    /// <summary>
    /// Adds a row keyed by <paramref name="rowId"/>. <paramref name="cells"/> maps the property tag of a column
    /// to its raw value bytes; a column without a cell is marked absent. A cell for
    /// <see cref="TableContextBuilder.TagLtpRowVer"/> gives the version of the row; without one its position is used.
    /// </summary>
    public void AddRow(uint rowId, IReadOnlyDictionary<uint, byte[]> cells)
    {
        if (_finished) throw new InvalidOperationException("The table is finished.");
        if (_rowsInBlock == _rowsPerBlock)
        {
            // Another row follows, so the block that is full is not the last one.
            _sink.RowBlock(_rowBlock!, last: false);
            _rowBlocksHandedOn = true;
            _rowBlock = null;
            _rowsInBlock = 0;
        }
        _rowBlock ??= new byte[_rowsPerBlock * _rowSize];

        int rowIndex = _rowIds.Count;
        var row = _rowBlock.AsSpan(_rowsInBlock * _rowSize, _rowSize);
        BitConverter.TryWriteBytes(row, rowId);
        BitConverter.TryWriteBytes(row.Slice(4),
            cells.TryGetValue(TableContextBuilder.TagLtpRowVer, out var version) && version != null && version.Length >= 4
                ? BitConverter.ToUInt32(version, 0)
                : (uint)rowIndex);

        int cebOffset = _rowSize - _cebSize;
        foreach (var column in _columns)
        {
            byte[]? data = null;
            bool present = column.IBit <= 1 || cells.TryGetValue(column.Tag, out data);
            if (!present) continue;
            row[cebOffset + column.IBit / 8] |= (byte)(1 << (7 - column.IBit % 8));
            if (column.IBit <= 1 || data == null || data.Length == 0) continue;

            if (column.InRow)
            {
                data.AsSpan(0, Math.Min(data.Length, column.CbData)).CopyTo(row.Slice(column.IbData)); // the rest stays zero
            }
            else
            {
                uint hnid;
                if (data.Length > HeapOnNodeBuilder.MaxItemSize)
                {
                    var nid = new Nid(NidType.Ltp, (uint)_nextSubnodeIndex++);
                    _sink.LargeCell(nid, data);
                    hnid = nid.Value;
                }
                else
                {
                    hnid = _hn.Add(data).Value;
                }
                BitConverter.TryWriteBytes(row.Slice(column.IbData), hnid);
            }
        }

        _rowIds.Add(rowId);
        _rowsInBlock++;
    }

    /// <summary>
    /// Finishes the table: the index of the rows and the table header go to the heap, and the blocks not handed
    /// on yet are. Returns the subnode the row matrix belongs to, or null when the rows are in the heap (a small
    /// table) or there are none.
    /// </summary>
    public Nid? Finish()
    {
        if (_finished) throw new InvalidOperationException("The table is finished.");
        _finished = true;

        // The row matrix: in the heap when small, otherwise in a subnode of whole rows per block.
        uint hnidRows = 0;
        Nid? rowMatrix = null;
        if (_rowIds.Count > 0)
        {
            byte[] rows = _rowBlock!;
            if (_rowsInBlock < _rowsPerBlock) rows = rows.AsSpan(0, _rowsInBlock * _rowSize).ToArray();
            if (!_rowBlocksHandedOn && rows.Length <= HeapOnNodeBuilder.MaxItemSize)
            {
                hnidRows = _hn.Add(rows).Value;
            }
            else
            {
                var nid = new Nid(NidType.Ltp, (uint)_nextSubnodeIndex++);
                _sink.RowBlock(rows, last: true);
                rowMatrix = nid;
                hnidRows = nid.Value;
            }
            _rowBlock = null;
        }

        // The index of the rows maps the ID of each row to its position, in the order of the IDs.
        var keys = new ulong[_rowIds.Count];
        for (int i = 0; i < keys.Length; i++) keys[i] = ((ulong)_rowIds[i] << 32) | (uint)i;
        Array.Sort(keys);
        var (recordsHid, idxLevels) = BthBuilder.Build(_hn, keys.Length, (index, record) =>
        {
            BitConverter.TryWriteBytes(record, (uint)(keys[index] >> 32));
            BitConverter.TryWriteBytes(record.Slice(4), (uint)keys[index]);
        }, cbKey: 4, cbEnt: 4);
        Hid bthHeaderHid = _hn.Add(BuildBthHeader(4, 4, idxLevels, recordsHid));

        // TCINFO refers to the index and the row matrix; it is the user root of the heap.
        _hn.UserRoot = _hn.Add(BuildTcInfo(bthHeaderHid, hnidRows));
        _hn.Finish();
        return rowMatrix;
    }

    private static byte[] BuildBthHeader(byte cbKey, byte cbEnt, byte bIdxLevels, Hid hidRoot)
    {
        var buffer = new byte[8];
        var w = new SpanWriter(buffer);
        w.WriteByte(BthType);
        w.WriteByte(cbKey);
        w.WriteByte(cbEnt);
        w.WriteByte(bIdxLevels);
        w.WriteUInt32(hidRoot.Value);
        return buffer;
    }

    private byte[] BuildTcInfo(Hid hidRowIndex, uint hnidRows)
    {
        var sorted = (Column[])_columns.Clone();
        Array.Sort(sorted, (a, b) => a.Tag.CompareTo(b.Tag));
        var buffer = new byte[22 + sorted.Length * 8];
        var w = new SpanWriter(buffer);
        w.WriteByte(TcType);
        w.WriteByte((byte)_columns.Length);
        for (int i = 0; i < 4; i++) w.WriteUInt16(_rgib[i]);
        w.WriteUInt32(hidRowIndex.Value);
        w.WriteUInt32(hnidRows);
        w.WriteUInt32(0); // hidIndex (deprecated)
        foreach (var c in sorted)
        {
            w.WriteUInt32(c.Tag);
            w.WriteUInt16(c.IbData);
            w.WriteByte(c.CbData);
            w.WriteByte(c.IBit);
        }
        return buffer;
    }
}

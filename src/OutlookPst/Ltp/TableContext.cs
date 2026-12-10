using System;
using System.Buffers.Binary;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.Threading;
using OutlookPst.Foundation;
using OutlookPst.Ndb;

namespace OutlookPst.Ltp;

/// <summary>A column of a <see cref="TableContext"/> (TCOLDESC, MS-PST 2.3.4.2).</summary>
public readonly struct TableColumn
{
    internal TableColumn(PropertyTag tag, int offset, int size, int bit, Nid valueTable = default)
    {
        Tag = tag;
        Offset = offset;
        Size = size;
        Bit = bit;
        ValueTable = valueTable;
    }

    /// <summary>The property the column holds.</summary>
    public PropertyTag Tag { get; }

    /// <summary>Where the column's cell starts in a row.</summary>
    public int Offset { get; }

    /// <summary>The size of the cell: the value itself up to 8 bytes, otherwise a 4-byte reference to it.</summary>
    public int Size { get; }

    /// <summary>The bit of the cell existence bitmap that says whether a row has a value in the column.</summary>
    public int Bit { get; }

    /// <summary>
    /// In a table of type 0xAC, the subnode whose heap holds the values of the column that do not fit a cell;
    /// otherwise, and for columns of fixed size, 0: such values lie in the heap of the table.
    /// </summary>
    internal Nid ValueTable { get; }

    /// <inheritdoc/>
    public override string ToString() => $"{Tag} at {Offset}, {Size} bytes, bit {Bit}";
}

/// <summary>
/// Reads a table context (TC, MS-PST 2.3.4): the rows of a folder's hierarchy, contents and associated contents
/// tables and of a message's recipient and attachment tables. The rows lie in a row matrix in the heap or, for larger
/// tables, in a subnode, whose blocks are read when a row in them is first asked for.
/// </summary>
/// <remarks>
/// Besides the table contexts of [MS-PST] (type 0x7C), the tables of type 0xAC are read, which Outlook writes for the
/// contents of search folders and for tables with many columns. [MS-PST] does not describe them; their layout follows
/// the documentation of libpff: the column definitions lie in a heap item or subnode of their own, 16 bytes each, and
/// the values of a column that do not fit its cell lie in a heap of their own (type 0xA5) in a subnode.
/// </remarks>
public sealed class TableContext
{
    /// <summary>The client signature of the heap of a table context, and the type of its TCINFO.</summary>
    public const byte ClientSignature = 0x7C;

    /// <summary>The client signature of the heap of a table of type 0xAC, and the type of its header.</summary>
    public const byte WideClientSignature = 0xAC;

    /// <summary>The client signature of the heap that holds the values of a column of a table of type 0xAC.</summary>
    internal const byte ValueTableSignature = 0xA5;

    private const int RowIdSize = 4;
    private const int TcInfoSize = 22;
    private const int ColumnSize = 8;
    private const int WideInfoSize = 40;
    private const int WideColumnSize = 16;

    private readonly HeapOnNode _heap;
    private readonly BTreeOnHeap _rowIndex;
    private readonly Dictionary<uint, int> _columnByTag;
    private readonly int _cebOffset;
    private readonly ReadOnlyMemory<byte> _heapRows;
    private readonly NodeData? _rowData;
    private readonly byte[]?[] _rowBlocks;
    private readonly int _rowsPerBlock;
    private readonly ConcurrentDictionary<uint, (Node Node, HeapOnNode Heap)> _valueTables = new();

    private TableContext(Node node, HeapOnNode heap, BTreeOnHeap rowIndex, TableColumn[] columns, int rowSize,
        int cebOffset, ReadOnlyMemory<byte> heapRows, NodeData? rowData, int rowCount, int rowsPerBlock)
    {
        Node = node;
        _heap = heap;
        _rowIndex = rowIndex;
        Columns = columns;
        RowSize = rowSize;
        _cebOffset = cebOffset;
        _heapRows = heapRows;
        _rowData = rowData;
        RowCount = rowCount;
        _rowsPerBlock = rowsPerBlock;
        _rowBlocks = new byte[rowData?.BlockCount ?? 0][];
        _columnByTag = new Dictionary<uint, int>(columns.Length);
        for (int i = 0; i < columns.Length; i++)
            _columnByTag.TryAdd(columns[i].Tag.Value, i);
    }

    /// <summary>The node the table belongs to.</summary>
    public Node Node { get; }

    /// <summary>The columns, in the order of their tags.</summary>
    public IReadOnlyList<TableColumn> Columns { get; }

    /// <summary>The size of a row in bytes.</summary>
    public int RowSize { get; }

    /// <summary>The number of rows.</summary>
    public int RowCount { get; }

    /// <summary>The rows, in the order of the row matrix.</summary>
    public IEnumerable<TableRow> Rows
    {
        get
        {
            for (int i = 0; i < RowCount; i++)
                yield return GetRow(i);
        }
    }

    /// <summary>Reads the table context of a node.</summary>
    /// <exception cref="PstFormatException">The table is damaged.</exception>
    /// <exception cref="PstValueTooLargeException">
    /// Its heap, or its rows, are larger than <see cref="PstReadOptions.MaxValueLength"/>.
    /// </exception>
    public static TableContext Read(Node node)
    {
        var heap = HeapOnNode.Read(node);
        bool wide = heap.ClientSignature == WideClientSignature;
        if (heap.ClientSignature != ClientSignature && !wide)
            throw new PstFormatException($"The file is damaged: {node} holds no table context (heap type 0x{heap.ClientSignature:X2}).");

        // TCINFO (MS-PST 2.3.4.1): bType, cCols, rgib[4], hidRowIndex, hnidRows, hidIndex, rgTCOLDESC. The header
        // of a table of type 0xAC has the same fields up to hidIndex, then the number of columns (2 bytes) and a
        // reference to their definitions (4 bytes), in 40 bytes.
        var info = heap.GetItem(heap.UserRoot).Span;
        if (info.Length < (wide ? WideInfoSize : TcInfoSize) || info[0] != heap.ClientSignature)
            throw new PstFormatException($"The file is damaged: the table context of {node} has no TCINFO.");
        int columnCount;
        int definitionSize;
        ReadOnlySpan<byte> definitions;
        if (wide)
        {
            columnCount = BinaryPrimitives.ReadUInt16LittleEndian(info.Slice(22));
            definitionSize = WideColumnSize;
            definitions = columnCount == 0 ? default : ReadReference(heap, node, BinaryPrimitives.ReadUInt32LittleEndian(info.Slice(24)), "column definitions");
        }
        else
        {
            columnCount = info[1];
            definitionSize = ColumnSize;
            definitions = info.Slice(TcInfoSize);
        }
        if (definitions.Length < columnCount * definitionSize)
            throw new PstFormatException($"The file is damaged: the column definitions of the table of {node} are too short for {columnCount} columns.");

        int end4 = BinaryPrimitives.ReadUInt16LittleEndian(info.Slice(2));
        int end2 = BinaryPrimitives.ReadUInt16LittleEndian(info.Slice(4));
        int end1 = BinaryPrimitives.ReadUInt16LittleEndian(info.Slice(6));
        int rowSize = BinaryPrimitives.ReadUInt16LittleEndian(info.Slice(8));
        int cebSize = (columnCount + 7) / 8;
        if (end4 > end2 || end2 > end1 || end1 + cebSize > rowSize)
            throw new PstFormatException($"The file is damaged: the row layout of the table of {node} does not add up.");

        var columns = new TableColumn[columnCount];
        for (int i = 0; i < columnCount; i++)
        {
            // TCOLDESC: tag, ibData, cbData, iBit. In a table of type 0xAC: tag, offset, size and bit of 2 bytes
            // each, 2 bytes unused, the NID of the subnode with the column's values.
            var c = definitions.Slice(i * definitionSize);
            var tag = new PropertyTag(BinaryPrimitives.ReadUInt32LittleEndian(c));
            var column = wide
                ? new TableColumn(tag, BinaryPrimitives.ReadUInt16LittleEndian(c.Slice(4)), BinaryPrimitives.ReadUInt16LittleEndian(c.Slice(6)),
                    BinaryPrimitives.ReadUInt16LittleEndian(c.Slice(8)), new Nid(BinaryPrimitives.ReadUInt32LittleEndian(c.Slice(12))))
                : new TableColumn(tag, BinaryPrimitives.ReadUInt16LittleEndian(c.Slice(4)), c[6], c[7]);
            if (column.Size is not (1 or 2 or 4 or 8) || column.Offset + column.Size > end1 || column.Bit >= cebSize * 8)
                throw new PstFormatException($"The file is damaged: column {column.Tag} of the table of {node} lies outside its rows.");
            columns[i] = column;
        }

        var rowIndex = BTreeOnHeap.Read(heap, new Hid(BinaryPrimitives.ReadUInt32LittleEndian(info.Slice(10))));
        if (rowIndex.KeySize != 4 || rowIndex.DataSize is not (2 or 4))
            throw new PstFormatException($"The file is damaged: the row index of the table of {node} has records of {rowIndex.KeySize} + {rowIndex.DataSize} bytes.");

        uint hnidRows = BinaryPrimitives.ReadUInt32LittleEndian(info.Slice(14));
        var heapRows = ReadOnlyMemory<byte>.Empty;
        NodeData? rowData = null;
        int rowCount = 0;
        int rowsPerBlock = 0;
        // Every row starts with its ID (dwRowID, MS-PST 2.3.4.4.1), so a row is at least those 4 bytes.
        if (hnidRows != 0 && rowSize < RowIdSize)
            throw new PstFormatException($"The file is damaged: the table of {node} has rows of {rowSize} bytes, too short for their ID.");
        if (hnidRows != 0 && Hnid.IsHid(hnidRows))
        {
            heapRows = heap.GetItem(new Hid(hnidRows));
            rowCount = heapRows.Length / rowSize;
        }
        else if (hnidRows != 0)
        {
            // A row matrix in a subnode is kept on row boundaries (MS-PST 2.3.4.4.1): every block but the last
            // holds as many whole rows as fit in a block, so a row is found without reading the blocks before it.
            // How many that is depends on the block size the writer had in mind, so it is taken from the first block.
            if (!node.TryGetSubnode(new Nid(hnidRows), out var rowsNode))
                throw new PstFormatException($"The file is damaged: the rows of the table of {node} lie in subnode {hnidRows:X}, which it does not have.");
            rowData = rowsNode.ReadData();
            // The rows are read block by block as they are asked for, and kept: a table is read into memory as a
            // whole, so it is held to the same limit as a value. Its number of rows comes from the sizes of its
            // blocks, which a damaged file can claim without having them.
            long limit = node.Reader.Options.MaxValueLength;
            if (rowData.Length > limit)
                throw new PstValueTooLargeException(rowData.Length, limit);
            int maxRowsPerBlock = node.Reader.Layout.MaxBlockDataSize / rowSize;
            if (maxRowsPerBlock == 0)
                throw new PstFormatException($"The file is damaged: a row of the table of {node} is larger than a block.");
            rowsPerBlock = rowData.BlockCount > 1 ? rowData.GetBlockEntry(0).Size / rowSize : maxRowsPerBlock;
            if (rowsPerBlock == 0)
                throw new PstFormatException($"The file is damaged: the first block of the rows of the table of {node} holds no whole row.");
            long rows = 0;
            for (int i = 0; i < rowData.BlockCount; i++)
            {
                int inBlock = rowData.GetBlockEntry(i).Size / rowSize;
                if (inBlock > rowsPerBlock || (i < rowData.BlockCount - 1 && inBlock != rowsPerBlock))
                    throw new PstFormatException($"The file is damaged: a block of the rows of the table of {node} holds {inBlock} rows, not {rowsPerBlock}.");
                rows += inBlock;
            }
            rowCount = (int)Math.Min(rows, int.MaxValue);
        }

        Array.Sort(columns, static (a, b) => a.Tag.Value.CompareTo(b.Tag.Value));
        return new TableContext(node, heap, rowIndex, columns, rowSize, end1, heapRows, rowData, rowCount, rowsPerBlock);
    }

    /// <summary>Gets the row at a position of the row matrix.</summary>
    public TableRow GetRow(int index)
    {
        if ((uint)index >= (uint)RowCount)
            throw new ArgumentOutOfRangeException(nameof(index), index, $"The table has {RowCount} rows.");
        return new TableRow(this, index, RowBytes(index));
    }

    /// <summary>Finds a row by its row ID (for a contents table, the NID of the message) through the row index.</summary>
    public bool TryFindRow(uint rowId, [NotNullWhen(true)] out TableRow? row)
    {
        row = null;
        if (!_rowIndex.TryFind(rowId, out var data))
            return false;
        int index = _rowIndex.DataSize == 2
            ? BinaryPrimitives.ReadUInt16LittleEndian(data.Span)
            : (int)Math.Min(BinaryPrimitives.ReadUInt32LittleEndian(data.Span), int.MaxValue);
        if (index >= RowCount)
            throw new PstFormatException($"The file is damaged: the row index of the table of {Node} names row {index} of {RowCount}.");
        row = GetRow(index);
        return true;
    }

    internal bool TryGetColumn(uint tag, out TableColumn column)
    {
        if (_columnByTag.TryGetValue(tag, out int i))
        {
            column = Columns[i];
            return true;
        }
        column = default;
        return false;
    }

    internal PropertyValue? ReadCell(ReadOnlyMemory<byte> row, TableColumn column)
    {
        var span = row.Span;
        if ((span[_cebOffset + column.Bit / 8] & (0x80 >> (column.Bit % 8))) == 0)
            return null;

        var tag = column.Tag;
        var cell = row.Slice(column.Offset, column.Size);
        int size = PropertyTypes.FixedSize(tag.Type);
        if (size is >= 0 and <= 8)
        {
            if (size > column.Size)
                throw new PstFormatException($"The file is damaged: the cells of {tag} in the table of {Node} are {column.Size} bytes.");
            return new PropertyValue(tag, cell.Slice(0, size), Node);
        }
        if (column.Size != 4)
            throw new PstFormatException($"The file is damaged: the cells of {tag} in the table of {Node} are {column.Size} bytes, not a reference.");
        uint hnid = BinaryPrimitives.ReadUInt32LittleEndian(cell.Span);
        if (column.ValueTable.Value == 0 || hnid == 0)
            return PropertyContext.Resolve(tag, hnid, _heap, Node);
        var values = _valueTables.GetOrAdd(column.ValueTable.Value, static (nid, table) => table.ReadValueTable(nid), this);
        return PropertyContext.Resolve(tag, hnid, values.Heap, values.Node);
    }

    private (Node Node, HeapOnNode Heap) ReadValueTable(uint nid)
    {
        if (!Node.TryGetSubnode(new Nid(nid), out var node))
            throw new PstFormatException($"The file is damaged: the values of a column of the table of {Node} lie in subnode {nid:X}, which it does not have.");
        var heap = HeapOnNode.Read(node);
        if (heap.ClientSignature != ValueTableSignature)
            throw new PstFormatException($"The file is damaged: the values of a column of the table of {Node} lie in a heap of type 0x{heap.ClientSignature:X2}.");
        return (node, heap);
    }

    // A heap item, or the data of a subnode.
    private static ReadOnlySpan<byte> ReadReference(HeapOnNode heap, Node node, uint hnid, string what)
    {
        if (Hnid.IsHid(hnid))
            return heap.GetItem(new Hid(hnid)).Span;
        if (!node.TryGetSubnode(new Nid(hnid), out var sub))
            throw new PstFormatException($"The file is damaged: the {what} of the table of {node} lie in subnode {hnid:X}, which it does not have.");
        return sub.ReadData().ToArray();
    }

    private ReadOnlyMemory<byte> RowBytes(int index)
    {
        if (_rowData == null)
            return _heapRows.Slice(index * RowSize, RowSize);

        int blockIndex = index / _rowsPerBlock;
        var block = Volatile.Read(ref _rowBlocks[blockIndex]);
        if (block == null)
        {
            block = _rowData.ReadBlock(blockIndex);
            Volatile.Write(ref _rowBlocks[blockIndex], block);
        }
        int start = index % _rowsPerBlock * RowSize;
        if (start + RowSize > block.Length)
            throw new PstFormatException($"The file is damaged: a block of the rows of the table of {Node} is shorter than its entry says.");
        return block.AsMemory(start, RowSize);
    }
}

/// <summary>A row of a <see cref="TableContext"/>.</summary>
public sealed class TableRow
{
    private readonly ReadOnlyMemory<byte> _bytes;

    internal TableRow(TableContext table, int index, ReadOnlyMemory<byte> bytes)
    {
        Table = table;
        Index = index;
        _bytes = bytes;
    }

    /// <summary>The table the row belongs to.</summary>
    public TableContext Table { get; }

    /// <summary>The position of the row in the row matrix.</summary>
    public int Index { get; }

    /// <summary>The row's ID (<c>dwRowID</c>): for a folder's tables, the NID of the folder or message it stands for.</summary>
    public uint RowId => BinaryPrimitives.ReadUInt32LittleEndian(_bytes.Span);

    /// <summary>Gets the value of a column, if the table has the column and the row a value in it.</summary>
    public bool TryGetValue(PropertyTag tag, [NotNullWhen(true)] out PropertyValue? value)
    {
        value = Table.TryGetColumn(tag.Value, out var column) ? Table.ReadCell(_bytes, column) : null;
        return value != null;
    }

    /// <summary>Gets the value of the column with the property ID, whatever its type, if the row has one.</summary>
    public bool TryGetValue(ushort id, [NotNullWhen(true)] out PropertyValue? value)
    {
        foreach (var column in Table.Columns)
        {
            if (column.Tag.Id == id)
            {
                value = Table.ReadCell(_bytes, column);
                return value != null;
            }
        }
        value = null;
        return false;
    }

    /// <summary>The values the row has, in the order of the columns.</summary>
    public IEnumerable<PropertyValue> Values
    {
        get
        {
            foreach (var column in Table.Columns)
            {
                var value = Table.ReadCell(_bytes, column);
                if (value != null)
                    yield return value;
            }
        }
    }
}

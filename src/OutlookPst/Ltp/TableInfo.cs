using System;
using System.Buffers.Binary;
using OutlookPst.Foundation;

namespace OutlookPst.Ltp;

/// <summary>
/// The header of a table context (TCINFO, MS-PST 2.3.4.1), read and checked once for the reader of tables
/// (<see cref="TableContext"/>) and for the change of a table in place (<see cref="TableChange"/>): how a row is laid
/// out, the columns, the index of the rows and where the rows lie.
/// </summary>
/// <remarks>
/// TCINFO holds <c>bType</c>, <c>cCols</c>, <c>rgib[4]</c>, <c>hidRowIndex</c>, <c>hnidRows</c>, <c>hidIndex</c> and
/// the columns (TCOLDESC: tag, <c>ibData</c>, <c>cbData</c>, <c>iBit</c>). The header of a table of type 0xAC has the
/// same fields up to <c>hidIndex</c>, then the number of columns (2 bytes) and a reference to their definitions
/// (4 bytes), in 40 bytes; a definition has the tag, offset, size and bit in 2 bytes each, 2 bytes unused, and the
/// NID of the subnode with the column's values.
/// </remarks>
internal sealed class TableInfo
{
    /// <summary>The bytes of TCINFO before its columns.</summary>
    public const int Size = 22;
    private const int ColumnSize = 8;
    private const int WideSize = 40;
    private const int WideColumnSize = 16;

    /// <summary>Reads the definitions of the columns of a table of type 0xAC from where its header names them.</summary>
    public delegate ReadOnlySpan<byte> DefinitionsReader(uint hnid);

    private TableInfo(int rowSize, int cebOffset, Hid rowIndex, uint hnidRows, TableColumn[] columns)
    {
        RowSize = rowSize;
        CebOffset = cebOffset;
        RowIndex = rowIndex;
        HnidRows = hnidRows;
        Columns = columns;
    }

    /// <summary>The bytes of a row (<c>rgib[TCI_bm]</c>).</summary>
    public int RowSize { get; }

    /// <summary>Where the cells end and the bits that say which cells have a value start (<c>rgib[TCI_1b]</c>).</summary>
    public int CebOffset { get; }

    /// <summary>The header of the index of the rows (<c>hidRowIndex</c>).</summary>
    public Hid RowIndex { get; }

    /// <summary>Where the rows lie (<c>hnidRows</c>): 0 for none, an item of the heap, or a subnode.</summary>
    public uint HnidRows { get; }

    /// <summary>The columns, in the order of the header; each lies within the cells of a row.</summary>
    public TableColumn[] Columns { get; }

    /// <summary>
    /// Reads the header of a table, of type 0x7C or, when <paramref name="wide"/>, 0xAC, whose definitions
    /// <paramref name="definitions"/> reads. <paramref name="table"/> names the table in what is said when the header
    /// does not add up.
    /// </summary>
    public static TableInfo Read(ReadOnlySpan<byte> info, bool wide, object table, DefinitionsReader? definitions = null)
    {
        byte type = wide ? TableContext.WideClientSignature : TableContext.ClientSignature;
        if (info.Length < (wide ? WideSize : Size) || info[0] != type)
            throw new PstFormatException($"The file is damaged: the table context of {table} has no TCINFO.");
        int columnCount;
        int definitionSize;
        ReadOnlySpan<byte> columnBytes;
        if (wide)
        {
            if (definitions == null) throw new ArgumentNullException(nameof(definitions));
            columnCount = BinaryPrimitives.ReadUInt16LittleEndian(info.Slice(22));
            definitionSize = WideColumnSize;
            columnBytes = columnCount == 0 ? default : definitions(BinaryPrimitives.ReadUInt32LittleEndian(info.Slice(24)));
        }
        else
        {
            columnCount = info[1];
            definitionSize = ColumnSize;
            columnBytes = info.Slice(Size);
        }
        if (columnBytes.Length < columnCount * definitionSize)
            throw new PstFormatException($"The file is damaged: the column definitions of the table of {table} are too short for {columnCount} columns.");

        int end4 = BinaryPrimitives.ReadUInt16LittleEndian(info.Slice(2));
        int end2 = BinaryPrimitives.ReadUInt16LittleEndian(info.Slice(4));
        int end1 = BinaryPrimitives.ReadUInt16LittleEndian(info.Slice(6));
        int rowSize = BinaryPrimitives.ReadUInt16LittleEndian(info.Slice(8));
        int cebSize = (columnCount + 7) / 8;
        if (end4 > end2 || end2 > end1 || end1 + cebSize > rowSize)
            throw new PstFormatException($"The file is damaged: the row layout of the table of {table} does not add up.");

        var columns = new TableColumn[columnCount];
        for (int i = 0; i < columnCount; i++)
        {
            var c = columnBytes.Slice(i * definitionSize);
            var tag = new PropertyTag(BinaryPrimitives.ReadUInt32LittleEndian(c));
            var column = wide
                ? new TableColumn(tag, BinaryPrimitives.ReadUInt16LittleEndian(c.Slice(4)), BinaryPrimitives.ReadUInt16LittleEndian(c.Slice(6)),
                    BinaryPrimitives.ReadUInt16LittleEndian(c.Slice(8)), new Nid(BinaryPrimitives.ReadUInt32LittleEndian(c.Slice(12))))
                : new TableColumn(tag, BinaryPrimitives.ReadUInt16LittleEndian(c.Slice(4)), c[6], c[7]);
            if (column.Size is not (1 or 2 or 4 or 8) || column.Offset + column.Size > end1 || column.Bit >= cebSize * 8)
                throw new PstFormatException($"The file is damaged: column {column.Tag} of the table of {table} lies outside its rows.");
            columns[i] = column;
        }

        return new TableInfo(rowSize, end1, new Hid(BinaryPrimitives.ReadUInt32LittleEndian(info.Slice(10))),
            BinaryPrimitives.ReadUInt32LittleEndian(info.Slice(14)), columns);
    }
}

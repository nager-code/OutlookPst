using System;
using System.Collections.Generic;
using System.Linq;
using OutlookPst.Foundation;

namespace OutlookPst.Ltp;

/// <summary>
/// Builds a Table Context (TC). MS-PST 2.3.4. A TC is a TCINFO header + column descriptors + a
/// Row ID BTH + a Row Matrix, all layered on a Heap-on-Node. The row matrix of a small table is a heap
/// allocation (<c>hnidRows</c> = HID); a larger one goes to a subnode, in blocks of whole rows.
/// </summary>
internal sealed class TableContextBuilder
{
    /// <summary>PidTagLtpRowId property tag (Integer32) — the required first column / row key.</summary>
    public const uint TagLtpRowId = 0x67F20003;
    /// <summary>PidTagLtpRowVer property tag (Integer32) — the required second column.</summary>
    public const uint TagLtpRowVer = 0x67F30003;

    private readonly List<(uint Tag, PropertyType Type)> _columns = new List<(uint, PropertyType)>();
    private readonly List<(uint RowId, Dictionary<uint, byte[]> Cells)> _rows = new List<(uint, Dictionary<uint, byte[]>)>();

    /// <summary>Creates a TC with the two mandatory columns (PidTagLtpRowId, PidTagLtpRowVer).</summary>
    public TableContextBuilder()
    {
        _columns.Add((TagLtpRowId, PropertyType.Integer32));
        _columns.Add((TagLtpRowVer, PropertyType.Integer32));
    }

    /// <summary>The most columns a table context can have, the two required ones included (<c>cCols</c> is a byte).</summary>
    public const int MaxColumns = 255;

    /// <summary>True when the table has a column with this property tag.</summary>
    public bool HasColumn(uint tag)
    {
        foreach (var column in _columns)
            if (column.Tag == tag) return true;
        return false;
    }

    /// <summary>The number of columns, the two required ones included.</summary>
    internal int ColumnCount => _columns.Count;

    /// <summary>The property tags of the columns, the two required ones included.</summary>
    internal IEnumerable<PropertyTag> ColumnTags
    {
        get
        {
            foreach (var column in _columns) yield return new PropertyTag(column.Tag);
        }
    }

    /// <summary>Builds a property tag from a property id and type.</summary>
    public static uint Tag(ushort propId, PropertyType type) => ((uint)propId << 16) | (ushort)type;

    /// <summary>Adds a data column. iBit is assigned in addition order (after the two required columns).</summary>
    public TableContextBuilder AddColumn(ushort propId, PropertyType type)
    {
        if (HasColumn(Tag(propId, type)))
            throw new ArgumentException($"The table already has a column 0x{Tag(propId, type):X8}.", nameof(propId));
        if (_columns.Count >= MaxColumns)
            throw new NotSupportedException($"A table context holds at most {MaxColumns} columns.");
        _columns.Add((Tag(propId, type), type));
        return this;
    }

    /// <summary>
    /// Adds a row keyed by <paramref name="rowId"/> (its PidTagLtpRowId). <paramref name="cells"/> maps
    /// each column's property tag to its raw value bytes; omitted columns are marked absent in the CEB.
    /// A cell for <see cref="TagLtpRowVer"/> gives the row's version; without one the row's position is used.
    /// </summary>
    public TableContextBuilder AddRow(uint rowId, IEnumerable<KeyValuePair<uint, byte[]>> cells)
    {
        var row = new Dictionary<uint, byte[]>();
        foreach (var c in cells) row[c.Key] = c.Value ?? Array.Empty<byte>();
        _rows.Add((rowId, row));
        return this;
    }

    /// <summary>
    /// Starts writing the table with the columns it has now: the rows added so far are written, and the rows that
    /// follow are given to the writer one at a time, which hands the blocks of the table on as they fill. For a
    /// table of very many rows, which <see cref="Build"/> would hold as a whole.
    /// </summary>
    internal TableContextWriter Write(TableContextWriter.ISink sink)
    {
        var writer = new TableContextWriter(_columns, sink);
        foreach (var (rowId, cells) in _rows) writer.AddRow(rowId, cells);
        return writer;
    }

    /// <summary>
    /// Builds the TC. Cell values live in the (possibly multi-block) HN, large ones in subnodes; a large row
    /// matrix spills to a row-aligned subnode. The whole table is held in memory.
    /// </summary>
    public LtpContent Build()
    {
        var parts = new Parts();
        var writer = Write(parts);
        Nid? rowMatrix = writer.Finish();

        RowMatrixSpill? spill = null;
        if (rowMatrix is Nid nid)
        {
            int length = 0;
            foreach (var block in parts.RowBlocks) length += block.Length;
            var rows = new byte[length];
            int offset = 0;
            foreach (var block in parts.RowBlocks) { block.CopyTo(rows, offset); offset += block.Length; }
            spill = new RowMatrixSpill(nid, rows, writer.RowSize);
        }
        return new LtpContent(parts.HeapBlocks, parts.Subnodes, spill);
    }

    private sealed class Parts : TableContextWriter.ISink
    {
        public readonly List<byte[]> HeapBlocks = new List<byte[]>();
        public readonly List<byte[]> RowBlocks = new List<byte[]>();
        public readonly List<LtpSubnode> Subnodes = new List<LtpSubnode>();

        // The first block comes last.
        public void HeapBlock(int index, byte[] block)
        {
            if (index == 0) HeapBlocks.Insert(0, block);
            else HeapBlocks.Add(block);
        }

        public void RowBlock(byte[] rows, bool last) => RowBlocks.Add(rows);

        public void LargeCell(Nid nid, byte[] data) => Subnodes.Add(new LtpSubnode(nid, data));
    }
}

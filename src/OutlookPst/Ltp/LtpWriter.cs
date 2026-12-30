using System;
using System.Collections.Generic;
using System.Linq;
using OutlookPst.Foundation;
using OutlookPst.Ndb;

namespace OutlookPst.Ltp;

/// <summary>
/// Writes what the builders of this layer make, property contexts and tables, as the blocks of nodes: the heap, the
/// values too large for it and the rows of a table, with the lists over them.
/// </summary>
internal sealed class LtpWriter(NdbOutput ndb)
{
    private static readonly Bid NoBid = new(0);

    private readonly NdbOutput _ndb = ndb;

    /// <summary>Writes content as a node of its own.</summary>
    public void WriteNode(Nid nid, LtpContent content, Nid parent = default)
    {
        var (data, subnodes) = Write(content);
        _ndb.AddNode(nid, data, subnodes, parent);
    }

    /// <summary>
    /// Writes the blocks of content and returns where its data and its subnodes are. The caller makes it a node, or a
    /// subnode of another. <paramref name="extraSubnodes"/> go with those of its values.
    /// </summary>
    public (Bid Data, Bid Subnodes) Write(LtpContent content, IEnumerable<SlEntry>? extraSubnodes = null)
    {
        Bid dataBid = DataTreeBuilder.BuildFromBlocks(_ndb, content.MainBlocks);

        var entries = new List<SlEntry>();
        foreach (var sn in content.Subnodes)
        {
            // A streamed value (e.g. a large attachment) is read straight to disk block by block;
            // an in-memory value is byte-split as before.
            Bid valueBid = sn.StreamSource != null
                ? DataTreeBuilder.BuildFromStream(_ndb, sn.StreamSource, sn.StreamLength)
                : DataTreeBuilder.Build(_ndb, sn.Data!);
            entries.Add(new SlEntry(sn.Nid, valueBid, NoBid));
        }
        if (content.RowMatrix is RowMatrixSpill rm)
            // A subnode row matrix is row-aligned across data-tree blocks: each non-final block holds
            // floor(8176/rowSize) whole rows padded to 8176, so the reader can index row N by
            // (N / rowsPerBlock, N % rowsPerBlock). Rows must NOT span block boundaries.
            entries.Add(new SlEntry(rm.Nid, DataTreeBuilder.BuildRowMatrix(_ndb, rm.Rows, rm.RowSize), NoBid));
        if (extraSubnodes != null) entries.AddRange(extraSubnodes);

        // One SLBLOCK, or several under a SIBLOCK when a table spills many cells (a folder with
        // thousands of mails) or a message carries very many attachments.
        Bid subBid = entries.Count > 0 ? SubnodeBlockBuilder.Build(_ndb, entries) : NoBid;
        return (dataBid, subBid);
    }

    /// <summary>
    /// Begins a table whose blocks are written as they fill, so that the contents table of a folder with very many
    /// messages is never held as a whole. <see cref="WriteNode(Nid, TableContextWriter, Nid)"/> finishes it.
    /// </summary>
    public TableContextWriter BeginTable(TableContextBuilder columns) => columns.Write(new TableBlocks(_ndb));

    /// <summary>
    /// Finishes a table begun with <see cref="BeginTable"/> and makes it a node: its blocks are in the file already,
    /// what is left are the lists over them.
    /// </summary>
    public void WriteNode(Nid nid, TableContextWriter table, Nid parent = default)
    {
        Nid? rowMatrix = table.Finish();
        var (data, subnodes) = ((TableBlocks)table.Sink).Complete(rowMatrix);
        _ndb.AddNode(nid, data, subnodes, parent);
    }

    /// <summary>
    /// The data bytes <see cref="Write"/> stores for content: its heap blocks, the values in subnodes and the rows of
    /// a table that lie in one.
    /// </summary>
    public static long DataBytes(LtpContent content)
    {
        long bytes = 0;
        foreach (var block in content.MainBlocks) bytes += block.Length;
        foreach (var sn in content.Subnodes) bytes += sn.StreamSource != null ? sn.StreamLength : sn.Data!.Length;
        if (content.RowMatrix is RowMatrixSpill rm) bytes += DataTreeBuilder.RowMatrixDataSize(rm.Rows.Length, rm.RowSize);
        return bytes;
    }

    private sealed class TableBlocks(NdbOutput ndb) : TableContextWriter.ISink
    {
        private readonly NdbOutput _ndb = ndb;
        private readonly SortedList<int, (Bid Bid, int Length)> _heap = [];
        private readonly List<Bid> _rowBids = [];
        private readonly List<int> _rowLengths = [];
        private readonly List<SlEntry> _subnodes = [];

        // The blocks of the heap are written as they come, and listed in their order.
        public void HeapBlock(int index, byte[] block) => _heap.Add(index, (_ndb.AddBlock(block), block.Length));

        // A block of rows holds whole rows only. All but the last are stored as full blocks, as every block of a
        // data tree but the last has to be (see DataTreeBuilder.BuildRowMatrix); what follows the rows is unused.
        public void RowBlock(byte[] rows, bool last)
        {
            if (!last && rows.Length < PstConstants.MaxBlockDataSize) Array.Resize(ref rows, PstConstants.MaxBlockDataSize);
            _rowBids.Add(_ndb.AddBlock(rows));
            _rowLengths.Add(rows.Length);
        }

        public void LargeCell(Nid nid, byte[] data) => _subnodes.Add(new SlEntry(nid, DataTreeBuilder.Build(_ndb, data), NoBid));

        public (Bid data, Bid sub) Complete(Nid? rowMatrix)
        {
            Bid data = DataTreeBuilder.BuildFromWrittenBlocks(_ndb, [.. _heap.Values.Select(b => b.Bid)], [.. _heap.Values.Select(b => b.Length)]);
            if (rowMatrix is Nid nid)
                _subnodes.Add(new SlEntry(nid, DataTreeBuilder.BuildFromWrittenBlocks(_ndb, _rowBids, _rowLengths), NoBid));
            return (data, _subnodes.Count > 0 ? SubnodeBlockBuilder.Build(_ndb, _subnodes) : NoBid);
        }
    }
}

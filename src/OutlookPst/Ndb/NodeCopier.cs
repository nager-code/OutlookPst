using System;
using System.Collections.Generic;
using OutlookPst.Foundation;

namespace OutlookPst.Ndb;

/// <summary>
/// Copies nodes from a file that is read into one that is written, as they are: the data blocks of a node and of
/// its subnodes are read, checked and decoded, and written again under new block IDs, and the lists above them
/// (XBLOCK, XXBLOCK, SLBLOCK, SIBLOCK) are built anew over the new IDs. What the node holds, its heap, its tables
/// and the subnodes of its attachments, is not looked at, so it arrives byte for byte.
/// </summary>
/// <remarks>
/// The source has to be a Unicode PST: its blocks are no larger than those the writer writes. The blocks of an ANSI
/// file can be 4 bytes larger, those of a file with 4 KB pages (an OST) up to 64 KB, so their nodes would have to be
/// laid out anew. A block that several nodes share is copied for each of them.
/// </remarks>
internal sealed class NodeCopier : INodeCarrier
{
    private readonly NdbReader _source;
    private readonly NdbOutput _target;
    // The subnode lists being copied, from the node down to the current one.
    private readonly HashSet<ulong> _open = new HashSet<ulong>();

    // Attachments hold messages that hold attachments: a message's subnodes, and for every message attached to it
    // the subnodes of the attachment and of the message, two lists for each level the writer and the reader go.
    private const int MaxSubnodeDepth = 2 * PstConstants.MaxAttachedMessageDepth + 2;

    /// <summary>Creates a copier from <paramref name="source"/> into <paramref name="target"/>.</summary>
    /// <exception cref="NotSupportedException">The source is not a Unicode file with 512-byte pages.</exception>
    public NodeCopier(NdbReader source, NdbOutput target)
    {
        _source = source ?? throw new ArgumentNullException(nameof(source));
        _target = target ?? throw new ArgumentNullException(nameof(target));
        if (source.Format != PstFormat.Unicode)
            throw new NotSupportedException(
                $"Only nodes of a Unicode PST can be copied as they are; this file is {source.Format}.");
    }

    /// <summary>The number of data bytes copied so far.</summary>
    public long BytesCopied { get; private set; }

    /// <summary>Copies a node with its data and subnodes, under the same NID and parent.</summary>
    public void CopyNode(NodeEntry node) => CopyNode(node, node.ParentNid);

    /// <summary>Copies a node with its data and subnodes, under the same NID and a parent of its own.</summary>
    public void CopyNode(NodeEntry node, Nid parent) =>
        _target.AddNode(node.Nid, CopyData(node.DataBid), CopySubnodes(node.SubnodeBid), parent);

    /// <summary>
    /// Copies the data of a node or subnode: one data block, or the data blocks a list names, with a list of its own.
    /// </summary>
    /// <returns>The block ID to give the copy; 0 for no data.</returns>
    public Bid CopyData(Bid bid)
    {
        if (bid.Value == 0) return bid;
        var data = _source.ReadData(bid);
        var bids = new List<Bid>(data.BlockCount);
        var lengths = new List<int>(data.BlockCount);
        for (int i = 0; i < data.BlockCount; i++)
        {
            byte[] block = data.ReadBlock(i);
            bids.Add(_target.AddBlock(block));
            lengths.Add(block.Length);
            BytesCopied += block.Length;
        }
        // A list with no blocks under it holds nothing; the copy is one empty block.
        if (bids.Count == 0) return _target.AddBlock(Array.Empty<byte>());
        return DataTreeBuilder.BuildFromWrittenBlocks(_target, bids, lengths);
    }

    /// <summary>Copies the subnodes of a node or subnode, with their data and their own subnodes.</summary>
    /// <returns>The block ID of the copied subnode list; 0 when there are no subnodes.</returns>
    public Bid CopySubnodes(Bid bid)
    {
        if (bid.Value == 0) return bid;
        // A subnode list that names itself, or a list above it, would be copied without end.
        if (_open.Count >= MaxSubnodeDepth || !_open.Add(bid.Value))
            throw new PstFormatException($"The file is damaged: the subnodes under block {bid} go round in a loop or nest too deep.");
        try
        {
            var entries = new List<SlEntry>();
            foreach (var entry in _source.ReadSubnodes(bid).Values)
                entries.Add(new SlEntry(entry.Nid, CopyData(entry.BidData), CopySubnodes(entry.BidSub)));
            return entries.Count == 0 ? new Bid(0) : SubnodeBlockBuilder.Build(_target, entries);
        }
        finally
        {
            _open.Remove(bid.Value);
        }
    }
}

/// <summary>
/// How the nodes of the file a store is made from reach the store: copied into a new file (<see cref="NodeCopier"/>),
/// or kept where they are when the file is changed in place (<see cref="NodeKeeper"/>).
/// </summary>
internal interface INodeCarrier
{
    /// <summary>Takes a node over under the same NID and parent.</summary>
    void CopyNode(NodeEntry node);

    /// <summary>Takes a node over under the same NID and another parent.</summary>
    void CopyNode(NodeEntry node, Nid parent);

    /// <summary>Takes the data of a node or subnode over; returns the block ID to refer to it by.</summary>
    Bid CopyData(Bid bid);

    /// <summary>Takes the subnodes of a node or subnode over; returns the block ID to refer to them by.</summary>
    Bid CopySubnodes(Bid bid);
}

/// <summary>Keeps the nodes of a file that is changed in place: nothing is copied, the blocks are referred to again.</summary>
internal sealed class NodeKeeper : INodeCarrier
{
    private readonly NdbUpdater _updater;

    public NodeKeeper(NdbUpdater updater) => _updater = updater;

    public void CopyNode(NodeEntry node) => _updater.KeepNode(node, node.ParentNid);

    public void CopyNode(NodeEntry node, Nid parent) => _updater.KeepNode(node, parent);

    public Bid CopyData(Bid bid)
    {
        _updater.AddReference(bid);
        return bid;
    }

    public Bid CopySubnodes(Bid bid)
    {
        _updater.AddReference(bid);
        return bid;
    }
}

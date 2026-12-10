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
/// <para>A file can name one block from many places, and a copy that followed every name would grow without end: a
/// few kilobytes of subnode lists that each name the next list 340 times make 340 to the power of their depth copies.
/// So a subnode list may be named only once below one node, as in every file Outlook writes; one named again is taken
/// as damage. And the data a copier copies may add up to four times the size of the file it reads, and 64 MB more:
/// real files share few blocks, and a copy of one reads less than the file holds.</para>
/// </remarks>
internal sealed class NodeCopier : INodeCarrier
{
    private readonly NdbReader _source;
    private readonly NdbOutput _target;
    // The subnode lists below the node being copied: each may be named only once.
    private readonly HashSet<ulong> _seen = new HashSet<ulong>();
    private int _depth;
    // What the copier may still write of the blocks it copies, in bytes (see the remarks).
    private long _budget;

    // Attachments hold messages that hold attachments: a message attached in a message is two lists below it, one of
    // its attachment and one its own. A message attached 64 deep, as deep as StoreWriter goes, is 130 lists deep.
    private const int MaxSubnodeDepth = 256;
    private const long BudgetBeyondFile = 64L << 20;
    // A subnode list takes an entry of 24 bytes for each subnode it names.
    private const int SubnodeEntrySize = 24;

    /// <summary>Creates a copier from <paramref name="source"/> into <paramref name="target"/>.</summary>
    /// <exception cref="NotSupportedException">The source is not a Unicode file with 512-byte pages.</exception>
    public NodeCopier(NdbReader source, NdbOutput target)
    {
        _source = source ?? throw new ArgumentNullException(nameof(source));
        _target = target ?? throw new ArgumentNullException(nameof(target));
        if (source.Format != PstFormat.Unicode)
            throw new NotSupportedException(
                $"Only nodes of a Unicode PST can be copied as they are; this file is {source.Format}.");
        _budget = source.FileLength > (long.MaxValue - BudgetBeyondFile) / 4
            ? long.MaxValue
            : source.FileLength * 4 + BudgetBeyondFile;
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
            Spend(data.GetBlockEntry(i).Size);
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
        // The lists of one node are counted from its own: a list another node names as well is copied for each.
        if (_depth == 0) _seen.Clear();
        // A subnode list that names itself or a list above it would be copied without end, and lists that name one
        // list from many places as often as those places multiply.
        if (_depth >= MaxSubnodeDepth)
            throw new PstFormatException($"The file is damaged: the subnodes under block {bid} nest too deep.");
        if (!_seen.Add(bid.Value))
            throw new PstFormatException($"The file is damaged: the subnode list in block {bid} is named more than once below one node.");
        _depth++;
        try
        {
            var subnodes = _source.ReadSubnodes(bid);
            Spend((long)subnodes.Count * SubnodeEntrySize);
            var entries = new List<SlEntry>(subnodes.Count);
            foreach (var entry in subnodes.Values)
                entries.Add(new SlEntry(entry.Nid, CopyData(entry.BidData), CopySubnodes(entry.BidSub)));
            return entries.Count == 0 ? new Bid(0) : SubnodeBlockBuilder.Build(_target, entries);
        }
        finally
        {
            _depth--;
        }
    }

    // Counts what a copy writes against what it may write.
    private void Spend(long bytes)
    {
        if (bytes > _budget)
            throw new PstFormatException(
                "The file is damaged: its nodes name the same data so often that a copy would write more than " +
                "four times the size of the file.");
        _budget -= bytes;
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

using OutlookPst.Foundation;

namespace OutlookPst.Ndb;

/// <summary>A leaf entry of the node B-tree (NBTENTRY, MS-PST 2.2.2.7.7.4): where a node's data and subnodes are.</summary>
public readonly struct NodeEntry(Nid nid, Bid dataBid, Bid subnodeBid, Nid parentNid)
{
    /// <summary>The node's ID.</summary>
    public Nid Nid { get; } = nid;

    /// <summary>The block that holds the node's data, or the root of its data tree.</summary>
    public Bid DataBid { get; } = dataBid;

    /// <summary>The block that holds the node's subnodes, or zero when it has none.</summary>
    public Bid SubnodeBid { get; } = subnodeBid;

    /// <summary>The parent node: for a folder, message or search folder, the folder it is in.</summary>
    public Nid ParentNid { get; } = parentNid;

    /// <inheritdoc/>
    public override string ToString() => $"{Nid} data={DataBid} sub={SubnodeBid} parent=0x{ParentNid.Value:X}";
}

/// <summary>A leaf entry of the block B-tree (BBTENTRY, MS-PST 2.2.2.7.7.3): where a block is and how large.</summary>
public readonly struct BlockEntry(Bid bid, long offset, int storedSize, int size, ushort refCount)
{
    /// <summary>The block's ID.</summary>
    public Bid Bid { get; } = bid;

    /// <summary>The offset of the block in the file.</summary>
    public long Offset { get; } = offset;

    /// <summary>The number of bytes stored in the file, before the trailer.</summary>
    public int StoredSize { get; } = storedSize;

    /// <summary>
    /// The number of bytes of data the block holds; larger than <see cref="StoredSize"/> when the block is
    /// compressed (4 KB pages only).
    /// </summary>
    public int Size { get; } = size;

    /// <summary>How many references to the block the file counts.</summary>
    public ushort RefCount { get; } = refCount;

    /// <summary>True when the block is compressed.</summary>
    public bool IsCompressed => Size != StoredSize;

    /// <inheritdoc/>
    public override string ToString() => $"{Bid} at 0x{Offset:X}, {Size} bytes";
}

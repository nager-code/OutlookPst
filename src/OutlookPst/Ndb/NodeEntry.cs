using OutlookPst.Foundation;

namespace OutlookPst.Ndb;

/// <summary>A leaf entry of the node B-tree (NBTENTRY, MS-PST 2.2.2.7.7.4): where a node's data and subnodes are.</summary>
public readonly struct NodeEntry
{
    /// <summary>Creates an entry.</summary>
    public NodeEntry(Nid nid, Bid dataBid, Bid subnodeBid, Nid parentNid)
    {
        Nid = nid;
        DataBid = dataBid;
        SubnodeBid = subnodeBid;
        ParentNid = parentNid;
    }

    /// <summary>The node's ID.</summary>
    public Nid Nid { get; }

    /// <summary>The block that holds the node's data, or the root of its data tree.</summary>
    public Bid DataBid { get; }

    /// <summary>The block that holds the node's subnodes, or zero when it has none.</summary>
    public Bid SubnodeBid { get; }

    /// <summary>The parent node: for a folder, message or search folder, the folder it is in.</summary>
    public Nid ParentNid { get; }

    /// <inheritdoc/>
    public override string ToString() => $"{Nid} data={DataBid} sub={SubnodeBid} parent=0x{ParentNid.Value:X}";
}

/// <summary>A leaf entry of the block B-tree (BBTENTRY, MS-PST 2.2.2.7.7.3): where a block is and how large.</summary>
public readonly struct BlockEntry
{
    /// <summary>Creates an entry.</summary>
    public BlockEntry(Bid bid, long offset, int storedSize, int size, ushort refCount)
    {
        Bid = bid;
        Offset = offset;
        StoredSize = storedSize;
        Size = size;
        RefCount = refCount;
    }

    /// <summary>The block's ID.</summary>
    public Bid Bid { get; }

    /// <summary>The offset of the block in the file.</summary>
    public long Offset { get; }

    /// <summary>The number of bytes stored in the file, before the trailer.</summary>
    public int StoredSize { get; }

    /// <summary>
    /// The number of bytes of data the block holds; larger than <see cref="StoredSize"/> when the block is
    /// compressed (4 KB pages only).
    /// </summary>
    public int Size { get; }

    /// <summary>How many references to the block the file counts.</summary>
    public ushort RefCount { get; }

    /// <summary>True when the block is compressed.</summary>
    public bool IsCompressed => Size != StoredSize;

    /// <inheritdoc/>
    public override string ToString() => $"{Bid} at 0x{Offset:X}, {Size} bytes";
}

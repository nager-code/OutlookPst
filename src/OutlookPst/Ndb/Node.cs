using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.Threading;
using OutlookPst.Foundation;

namespace OutlookPst.Ndb;

/// <summary>
/// A node of the file (MS-PST 2.2.1.1): an entry of the node B-tree, or a subnode of another node. A node has data,
/// which the LTP layer reads as a heap, property context or table context, and may have subnodes of its own, which
/// hold values too large for its heap, its recipient and attachment tables and its attachments.
/// </summary>
public sealed class Node
{
    private readonly NdbReader _reader;
    private Dictionary<Nid, SlEntry>? _subnodes;

    internal Node(NdbReader reader, Nid nid, Bid dataBid, Bid subnodeBid, Nid parentNid, bool isSubnode)
    {
        _reader = reader;
        Nid = nid;
        DataBid = dataBid;
        SubnodeBid = subnodeBid;
        ParentNid = parentNid;
        IsSubnode = isSubnode;
    }

    /// <summary>The node's ID; for a subnode, its ID among the subnodes of its node.</summary>
    public Nid Nid { get; }

    /// <summary>The block that holds the node's data, or the root of its data tree.</summary>
    public Bid DataBid { get; }

    /// <summary>The block that lists the node's subnodes, or zero when it has none.</summary>
    public Bid SubnodeBid { get; }

    /// <summary>The parent node as the node B-tree gives it; zero for a subnode.</summary>
    public Nid ParentNid { get; }

    /// <summary>True for a subnode of another node.</summary>
    public bool IsSubnode { get; }

    /// <summary>The reader the node belongs to.</summary>
    public NdbReader Reader => _reader;

    /// <summary>Reads where the node's data lies; the data itself is read when asked for.</summary>
    public NodeData ReadData() => _reader.ReadData(DataBid);

    /// <summary>The IDs of the node's subnodes. The list is read once, when first needed.</summary>
    public IReadOnlyCollection<Nid> SubnodeIds => Subnodes.Keys;

    /// <summary>Gets a subnode, if the node has it.</summary>
    public bool TryGetSubnode(Nid nid, [NotNullWhen(true)] out Node? node)
    {
        if (Subnodes.TryGetValue(nid, out var entry))
        {
            node = new Node(_reader, entry.Nid, entry.BidData, entry.BidSub, default, isSubnode: true);
            return true;
        }
        node = null;
        return false;
    }

    /// <summary>Gets a subnode.</summary>
    /// <exception cref="KeyNotFoundException">The node has no such subnode.</exception>
    public Node GetSubnode(Nid nid) =>
        TryGetSubnode(nid, out var node) ? node : throw new KeyNotFoundException($"Node {Nid} has no subnode {nid}.");

    private Dictionary<Nid, SlEntry> Subnodes =>
        _subnodes ?? Interlocked.CompareExchange(ref _subnodes, _reader.ReadSubnodeMap(SubnodeBid), null) ?? _subnodes!;

    /// <inheritdoc/>
    public override string ToString() => IsSubnode ? $"Subnode {Nid}" : $"Node {Nid}";
}

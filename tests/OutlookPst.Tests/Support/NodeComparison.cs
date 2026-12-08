using OutlookPst.Foundation;
using OutlookPst.Ndb;

namespace OutlookPst.Tests.Support;

/// <summary>Compares two files node by node: what each node holds, its data and its subnodes, byte for byte.</summary>
internal static class NodeComparison
{
    /// <summary>The nodes that differ: missing in one of the files, under another parent, or with other content.</summary>
    public static List<string> Differences(PstFile expected, PstFile actual, Func<Nid, bool>? skip = null)
    {
        var a = expected.Nodes.EnumerateNodes().Where(n => skip?.Invoke(n.Nid) != true).ToDictionary(n => n.Nid.Value);
        var b = actual.Nodes.EnumerateNodes().Where(n => skip?.Invoke(n.Nid) != true).ToDictionary(n => n.Nid.Value);
        var differences = new List<string>();
        foreach (var (nid, ea) in a.OrderBy(n => n.Key))
        {
            if (!b.TryGetValue(nid, out var eb))
            {
                differences.Add($"{ea.Nid} is missing");
                continue;
            }
            if (ea.ParentNid != eb.ParentNid)
                differences.Add($"{ea.Nid} has the parent {eb.ParentNid}, not {ea.ParentNid}");
            if (Compare(expected.Nodes, ea.DataBid, ea.SubnodeBid, actual.Nodes, eb.DataBid, eb.SubnodeBid) is { } difference)
                differences.Add($"{ea.Nid}: {difference}");
        }
        foreach (var (nid, eb) in b.OrderBy(n => n.Key))
            if (!a.ContainsKey(nid))
                differences.Add($"{eb.Nid} is new");
        return differences;
    }

    /// <summary>True when the node holds the same in both files.</summary>
    public static bool Same(PstFile expected, PstFile actual, Nid nid) =>
        expected.Nodes.TryFindNode(nid, out var ea) && actual.Nodes.TryFindNode(nid, out var eb)
        && Compare(expected.Nodes, ea.DataBid, ea.SubnodeBid, actual.Nodes, eb.DataBid, eb.SubnodeBid) == null;

    private static string? Compare(NdbReader ra, Bid dataA, Bid subA, NdbReader rb, Bid dataB, Bid subB)
    {
        var da = ra.ReadData(dataA);
        var db = rb.ReadData(dataB);
        if (da.Length != db.Length) return $"{db.Length} bytes of data, not {da.Length}";
        if (da.BlockCount != db.BlockCount) return $"data in {db.BlockCount} blocks, not {da.BlockCount}";
        for (int i = 0; i < da.BlockCount; i++)
            if (!da.ReadBlock(i).AsSpan().SequenceEqual(db.ReadBlock(i)))
                return $"block {i} of the data differs";

        var sa = ra.ReadSubnodes(subA);
        var sb = rb.ReadSubnodes(subB);
        if (sa.Count != sb.Count) return $"{sb.Count} subnodes, not {sa.Count}";
        foreach (var (nid, ea) in sa)
        {
            if (!sb.TryGetValue(nid, out var eb)) return $"subnode {nid} is missing";
            if (Compare(ra, ea.BidData, ea.BidSub, rb, eb.BidData, eb.BidSub) is { } difference)
                return $"subnode {nid}: {difference}";
        }
        return null;
    }
}

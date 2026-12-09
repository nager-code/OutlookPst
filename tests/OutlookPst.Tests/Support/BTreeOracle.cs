using OutlookPst.Foundation;
using OutlookPst.Ndb;

namespace OutlookPst.Tests.Support;

/// <summary>
/// The B-trees of the node database built the plain way, all pages at once, leaves first and then each level
/// above them: what the writer, which writes them page by page and keeps only what the level above needs, is
/// compared with.
/// </summary>
internal static class BTreeOracle
{
    public static (BTreePageNode Root, List<BTreePageNode> AllPages) Nbt(IEnumerable<NbtLeafEntry> entries, Func<Bid> allocPageBid) =>
        Build(entries.OrderBy(e => e.Key).ToList(), PageType.Nbt, NdbFormat.NbtEntrySize, NdbFormat.NbtLeafMax,
            (page, chunk) => { page.NbtLeaves = chunk; page.FirstKey = chunk.Count > 0 ? chunk[0].Key : 0; }, allocPageBid);

    public static (BTreePageNode Root, List<BTreePageNode> AllPages) Bbt(IEnumerable<BbtLeafEntry> entries, Func<Bid> allocPageBid) =>
        Build(entries.OrderBy(e => e.Key).ToList(), PageType.Bbt, NdbFormat.BbtEntrySize, NdbFormat.BbtLeafMax,
            (page, chunk) => { page.BbtLeaves = chunk; page.FirstKey = chunk.Count > 0 ? chunk[0].Key : 0; }, allocPageBid);

    private static (BTreePageNode, List<BTreePageNode>) Build<T>(List<T> sorted, PageType ptype, byte cbEnt, byte leafMax,
        Action<BTreePageNode, List<T>> fill, Func<Bid> allocPageBid)
    {
        var all = new List<BTreePageNode>();
        var level = new List<BTreePageNode>();
        // An empty tree is one empty leaf.
        for (int i = 0; i == 0 || i < sorted.Count; i += leafMax)
        {
            var page = new BTreePageNode { Ptype = ptype, CLevel = 0, Bid = allocPageBid(), CbEnt = cbEnt, CEntMax = leafMax };
            fill(page, sorted.GetRange(i, Math.Min(leafMax, sorted.Count - i)));
            level.Add(page);
            all.Add(page);
        }
        while (level.Count > 1)
        {
            var parents = new List<BTreePageNode>();
            for (int i = 0; i < level.Count; i += NdbFormat.IntermediateMax)
            {
                var chunk = level.GetRange(i, Math.Min(NdbFormat.IntermediateMax, level.Count - i));
                var page = new BTreePageNode
                {
                    Ptype = ptype,
                    CLevel = (byte)(chunk[0].CLevel + 1),
                    Bid = allocPageBid(),
                    CbEnt = NdbFormat.BtEntrySize,
                    CEntMax = NdbFormat.IntermediateMax,
                    Children = chunk.Select(c => (c.FirstKey, c)).ToList(),
                    FirstKey = chunk[0].FirstKey,
                };
                parents.Add(page);
                all.Add(page);
            }
            level = parents;
        }
        return (level[0], all);
    }
}

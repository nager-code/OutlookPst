using System.Buffers.Binary;
using OutlookPst.Foundation;
using OutlookPst.Ndb;

namespace OutlookPst.Tests.Support;

/// <summary>
/// Checks the node database of a Unicode PST as scanpst checks it, from what the file says, not from what a writer
/// meant: no two blocks or pages share space, the allocation maps mark exactly the space in use, the header counts the
/// free space they show, the free maps give each region's longest free run, and each block counts one reference more
/// than the nodes and lists that refer to it (MS-PST 2.6.1.1.7).
/// </summary>
internal static class NdbConsistency
{
    private const long FirstRegion = 0x4400;
    private const long RegionSpan = 0x3E000;
    private const int MapBytes = 496;
    private const int Units = MapBytes * 8;
    private const int Unit = 64;
    private const int Page = 512;
    private const int BlockTrailer = 16;

    public static List<string> Problems(PstFile pst)
    {
        var problems = new List<string>();
        var reader = pst.Nodes;
        var header = reader.Header;
        long eof = (long)header.IbFileEof;
        if (eof < FirstRegion + RegionSpan || (eof - FirstRegion) % RegionSpan != 0)
        {
            problems.Add($"The file ends at 0x{eof:X}, which is not the end of a region");
            return problems;
        }
        int regions = (int)((eof - FirstRegion) / RegionSpan);
        if ((long)header.IbAMapLast != RegionStart(regions - 1))
            problems.Add($"The header names 0x{header.IbAMapLast:X} as the last allocation map, not 0x{RegionStart(regions - 1):X}");
        if (reader.FileLength < eof)
            problems.Add($"The file is {reader.FileLength} bytes long, its header says {eof}");

        // The space every structure takes, from the structures themselves.
        var used = new byte[regions][];
        for (int r = 0; r < regions; r++) used[r] = new byte[MapBytes];
        var owner = new Dictionary<long, string>();
        void Take(long offset, long size, string what)
        {
            if (offset < FirstRegion || offset + size > eof || offset % Unit != 0)
            {
                problems.Add($"{what} lies at 0x{offset:X}, outside the regions or off the 64-byte grid");
                return;
            }
            for (long at = offset; at < offset + size; at += Unit)
            {
                int region = (int)((at - FirstRegion) / RegionSpan);
                int unit = (int)((at - RegionStart(region)) / Unit);
                ref byte cell = ref used[region][unit >> 3];
                byte bit = (byte)(0x80 >> (unit & 7));
                if ((cell & bit) != 0)
                {
                    problems.Add($"{what} at 0x{offset:X} overlaps {owner.GetValueOrDefault(at, "another structure")}");
                    return;
                }
                cell |= bit;
                owner[at] = what;
            }
        }

        for (int r = 0; r < regions; r++)
            foreach (var (offset, type) in MapPages(r))
                Take(offset, Page, $"the {type} page of region {r}");
        foreach (var page in reader.EnumeratePages(header.BrefNbt, PageType.Nbt)) Take((long)page.Ib, Page, $"NBT page {page.Bid}");
        foreach (var page in reader.EnumeratePages(header.BrefBbt, PageType.Bbt)) Take((long)page.Ib, Page, $"BBT page {page.Bid}");
        var blocks = new Dictionary<ulong, BlockEntry>();
        foreach (var block in reader.EnumerateBlocks())
        {
            if (!blocks.TryAdd(Key(block.Bid), block)) problems.Add($"The block B-tree lists {block.Bid} twice");
            Take(block.Offset, (block.StoredSize + BlockTrailer + Unit - 1) / Unit * Unit, $"block {block.Bid}");
        }

        // The allocation maps, when the header says they are valid.
        if (header.AMapValid == 0x02)
        {
            long free = 0;
            for (int r = 0; r < regions; r++)
            {
                var page = new byte[Page];
                reader.ReadRaw(RegionStart(r), page);
                if (page[MapBytes] != (byte)PageType.AMap || page[MapBytes + 1] != (byte)PageType.AMap)
                {
                    problems.Add($"Region {r} has no allocation map");
                    continue;
                }
                if (BinaryPrimitives.ReadUInt32LittleEndian(page.AsSpan(MapBytes + 4)) != Crc.Compute(page.AsSpan(0, MapBytes)))
                    problems.Add($"The allocation map of region {r} fails its CRC");
                if (BinaryPrimitives.ReadUInt64LittleEndian(page.AsSpan(MapBytes + 8)) != (ulong)RegionStart(r))
                    problems.Add($"The allocation map of region {r} has another ID than its offset");
                var map = page.AsSpan(0, MapBytes);
                int marked = 0, needed = 0;
                for (int unit = 0; unit < Units; unit++)
                {
                    bool isMarked = Used(map, unit), isUsed = Used(used[r], unit);
                    if (isMarked && !isUsed) marked++;
                    if (!isMarked && isUsed) needed++;
                    if (!isMarked) free += Unit;
                }
                if (marked > 0) problems.Add($"The allocation map of region {r} marks {marked} units as used that nothing uses");
                if (needed > 0) problems.Add($"The allocation map of region {r} marks {needed} units as free that are used");
                if (r >= 128 && FMapOffset(r) is { } fmap)
                {
                    var fpage = new byte[Page];
                    reader.ReadRaw(fmap.Offset, fpage);
                    int longest = Math.Min(LongestFreeRun(map), 255);
                    if (fpage[fmap.Index] != longest)
                        problems.Add($"The free map gives region {r} a longest free run of {fpage[fmap.Index]}, its allocation map {longest}");
                }
            }
            if ((long)header.CbAMapFree != free)
                problems.Add($"The header counts {header.CbAMapFree} free bytes, the allocation maps {free}");
        }

        // References: from the nodes, and from the blocks that list blocks.
        var references = new Dictionary<ulong, int>();
        void Refer(Bid bid, string from)
        {
            if (bid.Value == 0) return;
            ulong key = Key(bid);
            if (!blocks.ContainsKey(key)) problems.Add($"{from} refers to {bid}, which the block B-tree does not list");
            references[key] = references.GetValueOrDefault(key) + 1;
        }
        foreach (var node in reader.EnumerateNodes())
        {
            Refer(node.DataBid, $"node {node.Nid}");
            Refer(node.SubnodeBid, $"node {node.Nid}");
        }
        foreach (var block in blocks.Values)
        {
            if ((block.Bid.Value & 0x02) == 0) continue;
            byte[] data = reader.ReadBlock(block);
            int count = BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(2));
            string from = $"block {block.Bid}";
            switch (data[0], data[1])
            {
                case (0x01, 1 or 2):
                    for (int i = 0; i < count; i++) Refer(new Bid(BinaryPrimitives.ReadUInt64LittleEndian(data.AsSpan(8 + i * 8))), from);
                    break;
                case (0x02, 0):
                    for (int i = 0; i < count; i++)
                    {
                        Refer(new Bid(BinaryPrimitives.ReadUInt64LittleEndian(data.AsSpan(8 + i * 24 + 8))), from);
                        Refer(new Bid(BinaryPrimitives.ReadUInt64LittleEndian(data.AsSpan(8 + i * 24 + 16))), from);
                    }
                    break;
                case (0x02, 1):
                    for (int i = 0; i < count; i++) Refer(new Bid(BinaryPrimitives.ReadUInt64LittleEndian(data.AsSpan(8 + i * 16 + 8))), from);
                    break;
                default:
                    problems.Add($"{from} is an internal block of unknown type {data[0]}/{data[1]}");
                    break;
            }
        }
        foreach (var (key, block) in blocks)
        {
            int count = references.GetValueOrDefault(key);
            if (count == 0) problems.Add($"Nothing refers to block {block.Bid}");
            else if (block.RefCount < count + 1) problems.Add($"Block {block.Bid} counts {block.RefCount} references, it has {count}");
            else if (block.RefCount > count + 1) problems.Add($"Block {block.Bid} counts {block.RefCount} references, it has only {count}");
        }
        return problems;
    }

    private static ulong Key(Bid bid) => bid.Value & ~1UL;

    private static long RegionStart(int region) => FirstRegion + region * RegionSpan;

    private static IEnumerable<(long Offset, PageType Type)> MapPages(int region)
    {
        long offset = RegionStart(region);
        yield return (offset, PageType.AMap);
        offset += Page;
        if (region % 8 == 0)
        {
            yield return (offset, PageType.PMap);
            offset += Page;
        }
        if (region >= 128 && (region - 128) % 496 == 0)
        {
            yield return (offset, PageType.FMap);
            offset += Page;
        }
        if (region >= 8192 && (region - 8192) % 31744 == 0)
            yield return (offset, PageType.FPMap);
    }

    private static (long Offset, int Index)? FMapOffset(int region)
    {
        int first = 128 + (region - 128) / 496 * 496;
        foreach (var (offset, type) in MapPages(first))
            if (type == PageType.FMap) return (offset, region - first);
        return null;
    }

    private static bool Used(ReadOnlySpan<byte> map, int unit) => (map[unit >> 3] & (0x80 >> (unit & 7))) != 0;

    private static int LongestFreeRun(ReadOnlySpan<byte> map)
    {
        int longest = 0, run = 0;
        for (int unit = 0; unit < Units; unit++)
        {
            run = Used(map, unit) ? 0 : run + 1;
            longest = Math.Max(longest, run);
        }
        return longest;
    }
}

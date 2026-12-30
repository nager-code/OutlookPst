using System;
using System.Buffers.Binary;
using System.Numerics;
using OutlookPst.Foundation;
using OutlookPst.Ndb;

namespace OutlookPst.Inspection;

/// <summary>
/// Compares the allocation maps of a Unicode PST with the space its pages and blocks take: the other stages mark what
/// they find (<see cref="Mark"/>) before the maps are looked at.
/// </summary>
internal sealed class SpaceStage(InspectionContext context) : InspectionStage(context)
{
    // The layout of a Unicode PST with 512-byte pages (MS-PST 2.2.2.7.2): an allocation map every 496 * 8 units of
    // 64 bytes, the first at 0x4400.
    private const long FirstRegion = PstConstants.FirstAMapOffset;
    private const int MapBytes = PstConstants.AMapDataBytes;
    private const int Unit = PstConstants.BlockAlignment;
    private const int Page = PstConstants.PageSize;
    private const long RegionSpan = PstConstants.AMapSpan;

    private byte[]? _used;      // one bit per 64-byte unit from FirstRegion on, in the order of the allocation maps
    private long _spaceEnd;     // where the space the maps cover ends

    /// <summary>Takes the space of the maps themselves.</summary>
    public void Prepare()
    {
        if (!Options.CheckSpace) return;
        if (Layout.Format != PstFormat.Unicode)
        {
            Add("space-not-checked", PstFindingSeverity.Information, PstFindingArea.Space,
                $"The allocation maps are compared with the space in use only in Unicode PST files with 512-byte pages; this file has another format.");
            return;
        }

        long end = Math.Min(ToLong(Reader.Header.IbFileEof), FileLength);
        if (end <= FirstRegion) return;
        _spaceEnd = end;
        long units = (end - FirstRegion + Unit - 1) / Unit;
        _used = new byte[(units + 7) / 8];

        // The maps themselves: an allocation map at the start of each region, a page map with every eighth, and the
        // two kinds of free maps where the format puts them.
        int regions = (int)((end - FirstRegion + RegionSpan - 1) / RegionSpan);
        for (int r = 0; r < regions; r++)
        {
            long offset = FirstRegion + r * RegionSpan;
            Mark(offset, Page, null);
            offset += Page;
            if (r % 8 == 0)
            {
                Mark(offset, Page, null);
                offset += Page;
            }
            if (r >= 128 && (r - 128) % 496 == 0)
            {
                Mark(offset, Page, null);
                offset += Page;
            }
            if (r >= 8192 && (r - 8192) % 31744 == 0) Mark(offset, Page, null);
        }
    }

    /// <summary>Takes the space of a page or block; says so when another one has it already.</summary>
    public void Mark(long offset, long size, string? what)
    {
        if (_used == null || offset < FirstRegion || offset % Unit != 0) return;
        bool overlap = false;
        long first = (offset - FirstRegion) / Unit, last = Math.Min((offset + size - 1 - FirstRegion) / Unit, (long)_used.Length * 8 - 1);
        for (long unit = first; unit <= last; unit++)
        {
            ref byte cell = ref _used[unit >> 3];
            byte bit = (byte)(0x80 >> (int)(unit & 7));
            if ((cell & bit) != 0) overlap = true;
            cell |= bit;
        }

        if (overlap && what != null)
            Add("space-overlap", PstFindingSeverity.Error, PstFindingArea.Space,
                $"{what} lies where another page or block lies.", offset);
    }

    /// <summary>Compares the maps with what was marked.</summary>
    public void Compare()
    {
        if (_used == null) return;
        long usedUnits = 0;
        foreach (byte cell in _used) usedUnits += BitOperations.PopCount(cell);
        Storage.UsedBytes = usedUnits * Unit;

        // Maps the header calls not valid are rebuilt by Outlook when it opens the file: what they say does not count.
        if (Reader.Header.AMapValid == 0) return;

        int regions = (int)((_spaceEnd - FirstRegion + RegionSpan - 1) / RegionSpan);
        var sum = default(RegionSpace);
        var page = new byte[Page];
        var region = Options.ScanFreeSpace ? new byte[RegionSpan] : null;
        for (int r = 0; r < regions; r++)
        {
            Cancel();
            long start = FirstRegion + r * RegionSpan;
            if (start + Page > FileLength) break;
            Reader.ReadRaw(start, page);
            if (!CheckMap(r, start, page)) continue;

            var space = CompareRegion(_used, r, start, page, region);
            if (space.FreeInUse > 0)
                Add("space-free-in-use", PstFindingSeverity.Error, PstFindingArea.Space,
                    $"The allocation map of region {r} shows {space.FreeInUse:N0} bytes as free that pages or blocks take.", start);
            sum = sum.With(space);
        }

        Storage.FreeBytes = sum.Free;
        Storage.AllocatedBytesWithoutOwner = sum.WithoutOwner;
        if (region != null) Storage.FreeBytesHoldingData = sum.FreeHoldingData;
        // Empty space that is set aside can hide nothing: writers leave some where they align what follows.
        if (sum.WithoutOwner > 0)
            Add("space-without-owner", region != null && sum.WithoutOwnerHoldingData == 0 ? PstFindingSeverity.Information : PstFindingSeverity.Notice, PstFindingArea.Space,
                $"The allocation maps mark {sum.WithoutOwner:N0} bytes as in use that no page and no block takes{(region != null ? Invariant($"; {sum.WithoutOwnerHoldingData:N0} of them hold data.") : ".")}");
        if (ToLong(Reader.Header.CbAMapFree) != sum.Free)
            Add("free-count", PstFindingSeverity.Notice, PstFindingArea.Space,
                $"The header counts {Reader.Header.CbAMapFree:N0} free bytes, the allocation maps show {sum.Free:N0}.");
        if (sum.FreeHoldingData > 0)
            Add("free-space-holds-data", PstFindingSeverity.Information, PstFindingArea.Space,
                $"{sum.FreeHoldingData:N0} of the {sum.Free:N0} free bytes still hold earlier data.");
    }

    // False when there is no map where the one of a region belongs. One with a wrong checksum is compared all the same.
    private bool CheckMap(int r, long start, byte[] page)
    {
        if (page[MapBytes] != (byte)PageType.AMap || page[MapBytes + 1] != (byte)PageType.AMap)
        {
            Add("map-missing", PstFindingSeverity.Error, PstFindingArea.Space,
                $"There is no allocation map where the one of region {r} belongs.", start);
            return false;
        }

        if (BinaryPrimitives.ReadUInt32LittleEndian(page.AsSpan(MapBytes + 4)) != Crc.Compute(page.AsSpan(0, MapBytes)))
            Add("map-checksum", PstFindingSeverity.Error, PstFindingArea.Space,
                $"The allocation map of region {r} does not match its checksum.", start);
        return true;
    }

    // Compares the map of a region with what is in use there. What is free, or set aside for nothing, is looked at when
    // there is a buffer for the region: it is read only when there is such space.
    private RegionSpace CompareRegion(byte[] inUse, int r, long start, byte[] map, byte[]? region)
    {
        long totalUnits = (_spaceEnd - FirstRegion + Unit - 1) / Unit;
        long firstUnit = (long)r * MapBytes * 8;
        int units = (int)Math.Min(MapBytes * 8, totalUnits - firstUnit);
        int regionLength = (int)Math.Min(RegionSpan, _spaceEnd - start);
        bool read = false;
        var space = default(RegionSpace);
        for (int unit = 0; unit < units; unit++)
        {
            byte bit = (byte)(0x80 >> (unit & 7));
            bool marked = (map[unit >> 3] & bit) != 0;
            bool used = (inUse[(firstUnit + unit) >> 3] & bit) != 0;
            if (used)
            {
                if (!marked) space.FreeInUse += Unit;
                continue;
            }

            if (marked) space.WithoutOwner += Unit;
            else space.Free += Unit;
            if (region == null || (long)unit * Unit + Unit > regionLength) continue;
            if (!read)
            {
                Reader.ReadRaw(start, region.AsSpan(0, regionLength));
                read = true;
            }
            if (region.AsSpan(unit * Unit, Unit).IndexOfAnyExcept((byte)0) < 0) continue;
            if (marked) space.WithoutOwnerHoldingData += Unit;
            else space.FreeHoldingData += Unit;
        }
        return space;
    }

    // What the map of a region says against what is in use, in bytes.
    private record struct RegionSpace(long Free, long FreeHoldingData, long FreeInUse, long WithoutOwner, long WithoutOwnerHoldingData)
    {
        public readonly RegionSpace With(RegionSpace other) => new(Free + other.Free, FreeHoldingData + other.FreeHoldingData,
            FreeInUse + other.FreeInUse, WithoutOwner + other.WithoutOwner, WithoutOwnerHoldingData + other.WithoutOwnerHoldingData);
    }
}

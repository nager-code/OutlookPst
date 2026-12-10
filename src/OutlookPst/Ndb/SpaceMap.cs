using System;
using System.Buffers.Binary;
using System.Collections.Generic;
using System.Numerics;
using OutlookPst.Foundation;

namespace OutlookPst.Ndb;

/// <summary>
/// The allocation maps of a file that is changed in place (MS-PST 2.2.2.7.2): one bit for each 64-byte unit of the
/// file, set where the unit is in use. Space is taken only from what was free when the change began and from regions
/// added at the end of the file, so the file as it was stays whole until its header is written. Space given up is
/// marked free only after that (<see cref="WriteReleased"/>).
/// </summary>
/// <remarks>
/// <para>The maps are read when a region is first needed. When the header says they are not valid (<c>fAMapValid</c>
/// 0, as after a crash, or as the Enron files have it), they are rebuilt from the node and block B-trees first, as
/// MS-PST 2.6.1.3.7 describes.</para>
/// <para>A map the header calls valid is checked only by its CRC, which a program that writes wrong maps gives them
/// all the same. Space such a map calls free may hold a block the file uses, and a change would write over it. So the
/// maps are held against what the B-trees use, and that counts as used whatever a map says
/// (<see cref="FoundWrongMaps"/>).</para>
/// </remarks>
internal sealed class SpaceMap
{
    private const int UnitsPerRegion = PstConstants.AMapDataBytes * 8; // 3968
    private const int Unit = PstConstants.BlockAlignment;               // 64
    private const int PageUnits = PstConstants.PageSize / Unit;         // 8
    private const int MaxBlockUnits = PstConstants.MaxBlockSize / Unit; // 128

    private sealed class Region
    {
        public Region(byte[] map, bool isNew)
        {
            Map = map;
            IsNew = isNew;
            FreeAtStart = isNew ? 0 : FreeUnits(map);
        }

        public readonly byte[] Map;
        public readonly bool IsNew;
        // Free units when the change began; a new region was not counted in the file's free space then.
        public readonly int FreeAtStart;
        public bool Changed;
    }

    private readonly NdbReader _reader;
    private readonly Dictionary<int, Region> _regions = new Dictionary<int, Region>();
    private readonly int _initialRegions;
    private int _regionCount;
    private long _initialFree;
    // What the B-trees use, region by region, when the file's own maps are read: they are checked against it.
    private readonly byte[][]? _usedByTrees;
    private readonly int[] _blockCursor = new int[MaxBlockUnits + 1];
    private int _pageCursor;
    private readonly List<(long Offset, int Size)> _released = new List<(long, int)>();

    public SpaceMap(NdbReader reader)
    {
        _reader = reader;
        var header = reader.Header;
        long eof = (long)Math.Min(header.IbFileEof, long.MaxValue);
        if (eof < PstConstants.FirstAMapOffset + PstConstants.AMapSpan || (eof - PstConstants.FirstAMapOffset) % PstConstants.AMapSpan != 0)
            throw new PstFormatException($"The file is damaged: it says it ends at 0x{eof:X}, which is not the end of an allocation map region.");
        _initialRegions = _regionCount = (int)((eof - PstConstants.FirstAMapOffset) / PstConstants.AMapSpan);
        if (_initialRegions > PstConstants.MaxAMapRegions)
            throw new NotSupportedException("The file is larger than the largest Outlook data file this library changes in place.");

        if (header.AMapValid == 0)
        {
            Rebuild();
            Rebuilt = true;
            long free = 0;
            foreach (var region in _regions.Values) free += (long)region.FreeAtStart * Unit;
            _initialFree = free;
        }
        else
        {
            _initialFree = (long)Math.Min(header.CbAMapFree, long.MaxValue);
            // Made now, before anything is written: a file whose B-trees cannot be walked is refused here, as it is
            // when its maps are rebuilt.
            _usedByTrees = MapsOfTrees();
        }
    }

    /// <summary>True when the maps were not valid and were made anew from the B-trees.</summary>
    public bool Rebuilt { get; }

    /// <summary>
    /// True when a map of the file called space free that the B-trees use. That space was taken as used, and the maps
    /// written for this change are right; the maps of the regions it did not touch may be as wrong, so the change
    /// leaves the header saying the maps are not valid, and Outlook or the next change makes them anew.
    /// </summary>
    public bool FoundWrongMaps { get; private set; }

    /// <summary>The end of the file: the end of the last region.</summary>
    public long FileEnd => RegionStart(_regionCount);

    /// <summary>The end of the file when the change began.</summary>
    public long InitialFileEnd => RegionStart(_initialRegions);

    /// <summary>The offset of the last allocation map page.</summary>
    public long LastAMapOffset => RegionStart(_regionCount - 1);

    /// <summary>The free bytes of the file as the maps have them now (<c>cbAMapFree</c>).</summary>
    public long FreeBytes
    {
        get
        {
            long free = _initialFree;
            foreach (var region in _regions.Values)
                free += ((long)FreeUnits(region.Map) - region.FreeAtStart) * Unit;
            return free;
        }
    }

    /// <summary>True when space was taken or given up since the change began.</summary>
    public bool HasChanges
    {
        get
        {
            if (_regionCount != _initialRegions || _released.Count > 0) return true;
            foreach (var region in _regions.Values)
                if (region.Changed) return true;
            return false;
        }
    }

    private static long RegionStart(int region) => PstConstants.FirstAMapOffset + region * PstConstants.AMapSpan;

    // ---------------------------------------------------------------------------------------------------------------
    // Taking and giving up space

    /// <summary>
    /// Takes <paramref name="size"/> bytes (a multiple of 64, at most 8 KB) for a block, or 512 bytes on a 512-byte
    /// boundary for a page, from space that was free when the change began; the file grows when there is none.
    /// </summary>
    public long Allocate(int size, bool page)
    {
        if (size <= 0 || size % Unit != 0 || size > PstConstants.MaxBlockSize)
            throw new ArgumentOutOfRangeException(nameof(size), "Space is taken in multiples of 64 bytes, at most 8 KB.");
        int units = size / Unit;
        int align = page ? PageUnits : 1;
        int start = page ? _pageCursor : _blockCursor[units];
        for (int r = start; ; r++)
        {
            if (r == _regionCount) AddRegion();
            var region = Load(r);
            int bit = FindRun(region.Map, units, align);
            if (bit >= 0)
            {
                long offset = RegionStart(r) + (long)bit * Unit;
                SetBits(region.Map, bit, units, true);
                region.Changed = true;
                return offset;
            }
            // Runs only get shorter while a change is made, so no later request of this size or larger fits here.
            if (page)
            {
                _pageCursor = r + 1;
            }
            else
            {
                for (int k = units; k <= MaxBlockUnits; k++)
                    if (_blockCursor[k] < r + 1) _blockCursor[k] = r + 1;
            }
        }
    }

    /// <summary>Gives back space taken during this change and not used after all; it was free before, so it is free again now.</summary>
    public void ReleaseNow(long offset, int size)
    {
        var (region, bit, units) = Locate(offset, size);
        SetBits(Load(region).Map, bit, units, false);
        Load(region).Changed = true;
        // Give the space a chance to be taken again.
        _pageCursor = Math.Min(_pageCursor, region);
        for (int k = 1; k <= MaxBlockUnits; k++)
            _blockCursor[k] = Math.Min(_blockCursor[k], region);
    }

    /// <summary>Gives up space the file as it was uses; it is marked free once the new header is written.</summary>
    public void Release(long offset, int size)
    {
        // Space beyond the end the file had is space this change took: giving it up would free what it just wrote.
        if (offset > InitialFileEnd - size)
            throw new PstFormatException($"The file is damaged: {size} bytes at 0x{offset:X} it gives up lie beyond its end.");
        Locate(offset, size);
        _released.Add((offset, size));
    }

    private (int Region, int Bit, int Units) Locate(long offset, int size)
    {
        if (offset < PstConstants.FirstAMapOffset || size <= 0 || offset % Unit != 0 || offset > FileEnd - size)
            throw new PstFormatException($"The file is damaged: {size} bytes at 0x{offset:X} lie outside the space the allocation maps cover.");
        int region = (int)((offset - PstConstants.FirstAMapOffset) / PstConstants.AMapSpan);
        int bit = (int)((offset - RegionStart(region)) / Unit);
        int units = (size + Unit - 1) / Unit;
        if (bit + units > UnitsPerRegion)
            throw new PstFormatException($"The file is damaged: {size} bytes at 0x{offset:X} reach into the next allocation map region.");
        return (region, bit, units);
    }

    // ---------------------------------------------------------------------------------------------------------------
    // Writing the maps

    /// <summary>
    /// Writes the maps of the regions space was taken in, and the map pages of the regions added: before the header,
    /// these only mark more space as used, which the file as it was does not mind.
    /// </summary>
    public void WriteTaken(UpdateTarget target)
    {
        var changed = new List<int>();
        foreach (var (index, region) in _regions)
        {
            if (!region.Changed && !region.IsNew) continue;
            changed.Add(index);
            if (region.IsNew)
                foreach (var (offset, type) in MapPages(index))
                    if (type != PageType.AMap && type != PageType.FMap)
                        target.Write(offset, type == PageType.PMap
                            ? AllocationMapBuilder.BuildPMapPage((ulong)offset)
                            : AllocationMapBuilder.BuildFPMapPage((ulong)offset));
            target.Write(RegionStart(index), AllocationMapBuilder.BuildAMapPage((ulong)RegionStart(index), region.Map));
            region.Changed = false;
        }
        WriteFreeMaps(target, changed);
    }

    /// <summary>Marks the space given up as free, once the header names the file as it is now, and writes those maps.</summary>
    /// <returns>
    /// False when the map of a region space was given up in cannot be read: that space stays marked as used, and the
    /// maps have to stay marked as not valid, so that the next change makes them anew from the B-trees.
    /// </returns>
    public bool WriteReleased(UpdateTarget target)
    {
        var changed = new HashSet<int>();
        bool whole = true;
        foreach (var (offset, size) in _released)
        {
            var (index, bit, units) = Locate(offset, size);
            Region region;
            try
            {
                region = Load(index);
            }
            catch (PstFormatException)
            {
                whole = false;
                continue;
            }
            SetBits(region.Map, bit, units, false);
            changed.Add(index);
        }
        _released.Clear();
        foreach (int index in changed)
        {
            var region = _regions[index];
            target.Write(RegionStart(index), AllocationMapBuilder.BuildAMapPage((ulong)RegionStart(index), region.Map));
            region.Changed = false;
        }
        WriteFreeMaps(target, changed);
        return whole;
    }

    // The FMap pages give, for each region from region 128 on, its longest run of free units (capped at 255; MS-PST
    // 2.2.2.7.4, and so Outlook writes them). Outlook no longer uses them, but scanpst compares them with the maps.
    private void WriteFreeMaps(UpdateTarget target, IEnumerable<int> regions)
    {
        var pages = new Dictionary<int, byte[]>();
        foreach (int index in regions)
        {
            if (index < PstConstants.FirstFMapRegion) continue;
            int first = PstConstants.FirstFMapRegion + (index - PstConstants.FirstFMapRegion) / PstConstants.AMapsPerFMap * PstConstants.AMapsPerFMap;
            if (!pages.TryGetValue(first, out var map))
            {
                map = new byte[PstConstants.AMapDataBytes];
                if (first < _initialRegions)
                {
                    // What the page says of the other regions it covers is kept; a page that is no FMap says nothing,
                    // and those regions count as full until a change touches them.
                    var page = new byte[PstConstants.PageSize];
                    _reader.ReadRaw(FMapOffset(first), page);
                    int type = NdbFormat.PageTrailerOffset;
                    if (page[type] == (byte)PageType.FMap && page[type + 1] == (byte)PageType.FMap)
                        page.AsSpan(0, map.Length).CopyTo(map);
                }
                pages[first] = map;
            }
            map[index - first] = (byte)Math.Min(LongestFreeRun(Load(index).Map), 255);
        }
        // An FMap page of a new region covers regions that do not exist yet; those count as full, as the writer has them.
        foreach (var (first, map) in pages)
            target.Write(FMapOffset(first), AllocationMapBuilder.BuildFMapPage((ulong)FMapOffset(first), map));
    }

    private static long FMapOffset(int region)
    {
        foreach (var (offset, type) in MapPages(region))
            if (type == PageType.FMap) return offset;
        throw new InvalidOperationException($"Region {region} has no FMap page.");
    }

    // ---------------------------------------------------------------------------------------------------------------
    // Regions

    // The map pages a region starts with, in this order: its AMap; on every eighth region the PMap; from region 128 on
    // every 496 regions an FMap; from region 8192 on every 31744 regions an FPMap (as NdbWriter lays them out).
    private static IEnumerable<(long Offset, PageType Type)> MapPages(int region)
    {
        long offset = RegionStart(region);
        yield return (offset, PageType.AMap);
        offset += PstConstants.PageSize;
        if (region % PstConstants.AMapsPerPMap == 0)
        {
            yield return (offset, PageType.PMap);
            offset += PstConstants.PageSize;
        }
        if (region >= PstConstants.FirstFMapRegion && (region - PstConstants.FirstFMapRegion) % PstConstants.AMapsPerFMap == 0)
        {
            yield return (offset, PageType.FMap);
            offset += PstConstants.PageSize;
        }
        if (region >= PstConstants.FirstFPMapRegion && (region - PstConstants.FirstFPMapRegion) % PstConstants.AMapsPerFPMap == 0)
            yield return (offset, PageType.FPMap);
    }

    private static byte[] EmptyMap(int region)
    {
        var map = new byte[PstConstants.AMapDataBytes];
        int pages = 0;
        foreach (var _ in MapPages(region)) pages++;
        SetBits(map, 0, pages * PageUnits, true);
        return map;
    }

    private void AddRegion()
    {
        if (_regionCount >= PstConstants.MaxAMapRegions)
            throw new NotSupportedException(
                $"The file would grow past {PstConstants.MaxSingleFileBytes:N0} bytes, the largest Outlook data file this library writes.");
        _regions[_regionCount] = new Region(EmptyMap(_regionCount), isNew: true);
        _regionCount++;
    }

    private Region Load(int index)
    {
        if (_regions.TryGetValue(index, out var region)) return region;
        long offset = RegionStart(index);
        var page = new byte[PstConstants.PageSize];
        _reader.ReadRaw(offset, page);
        int t = NdbFormat.PageTrailerOffset;
        if (page[t] != (byte)PageType.AMap || page[t + 1] != (byte)PageType.AMap
            || BinaryPrimitives.ReadUInt64LittleEndian(page.AsSpan(t + 8)) != (ulong)offset
            || BinaryPrimitives.ReadUInt32LittleEndian(page.AsSpan(t + 4)) != Crc.Compute(page.AsSpan(0, t)))
            throw new PstFormatException($"The file is damaged: the allocation map at 0x{offset:X} is not valid.", offset);
        var map = page.AsSpan(0, PstConstants.AMapDataBytes).ToArray();
        // The map pages of the region are in use, whatever the map says.
        int pages = 0;
        foreach (var _ in MapPages(index)) pages++;
        SetBits(map, 0, pages * PageUnits, true);
        // So is what the B-trees use. A map corrected here is written with the space this change takes.
        bool wrong = false;
        if (_usedByTrees != null)
        {
            int freeInFile = FreeUnits(map);
            var used = _usedByTrees[index];
            for (int i = 0; i < map.Length; i++)
            {
                if ((used[i] & ~map[i]) == 0) continue;
                map[i] |= used[i];
                wrong = true;
            }
            if (wrong)
            {
                FoundWrongMaps = true;
                _initialFree -= (long)(freeInFile - FreeUnits(map)) * Unit;
            }
        }
        region = new Region(map, isNew: false) { Changed = wrong };
        _regions[index] = region;
        return region;
    }

    // Makes every map anew from what the B-trees use.
    private void Rebuild()
    {
        var maps = MapsOfTrees();
        for (int r = 0; r < _initialRegions; r++)
            _regions[r] = new Region(maps[r], isNew: false) { Changed = true };
    }

    // The maps as the B-trees have them: their pages, the blocks of the block B-tree, and the map pages.
    private byte[][] MapsOfTrees()
    {
        var maps = new byte[_initialRegions][];
        // The map pages of each region lie at its start; a change writes them anew where they are.
        var mapUnits = new int[_initialRegions];
        for (int r = 0; r < _initialRegions; r++)
        {
            maps[r] = EmptyMap(r);
            foreach (var _ in MapPages(r)) mapUnits[r] += PageUnits;
        }

        void Use(long offset, int size, string what)
        {
            if (offset < PstConstants.FirstAMapOffset || offset % Unit != 0 || size < 0 || offset > InitialFileEnd - size)
                throw new PstFormatException($"The file is damaged: {what} at 0x{offset:X} lies outside the file.", offset);
            int region = (int)((offset - PstConstants.FirstAMapOffset) / PstConstants.AMapSpan);
            int bit = (int)((offset - RegionStart(region)) / Unit);
            int units = (size + Unit - 1) / Unit;
            if (bit + units > UnitsPerRegion)
                throw new PstFormatException($"The file is damaged: {what} at 0x{offset:X} reaches into the next allocation map region.", offset);
            // A block or page there would be written over by the maps, or given up where they lie.
            if (bit < mapUnits[region])
                throw new PstFormatException($"The file is damaged: {what} at 0x{offset:X} lies on the allocation map pages of its region.", offset);
            SetBits(maps[region], bit, units, true);
        }

        var header = _reader.Header;
        foreach (var page in _reader.EnumeratePages(header.BrefNbt, PageType.Nbt)) Use((long)page.Ib, PstConstants.PageSize, "a page");
        foreach (var page in _reader.EnumeratePages(header.BrefBbt, PageType.Bbt)) Use((long)page.Ib, PstConstants.PageSize, "a page");
        foreach (var block in _reader.EnumerateBlocks()) Use(block.Offset, NdbFormat.TotalBlockSize(block.StoredSize), "a block");
        return maps;
    }

    // ---------------------------------------------------------------------------------------------------------------
    // Bits: unit i of a region is bit (7 - i % 8) of byte i / 8

    private static int FreeUnits(byte[] map)
    {
        int used = 0;
        for (int i = 0; i < map.Length; i++) used += BitOperations.PopCount(map[i]);
        return UnitsPerRegion - used;
    }

    private static int LongestFreeRun(byte[] map)
    {
        int longest = 0, run = 0;
        for (int bit = 0; bit < UnitsPerRegion; bit++)
        {
            run = IsUsed(map, bit) ? 0 : run + 1;
            longest = Math.Max(longest, run);
        }
        return longest;
    }

    private static bool IsUsed(byte[] map, int bit) => (map[bit >> 3] & (0x80 >> (bit & 7))) != 0;

    private static void SetBits(byte[] map, int bit, int count, bool used)
    {
        for (int i = bit; i < bit + count; i++)
        {
            if (used) map[i >> 3] |= (byte)(0x80 >> (i & 7));
            else map[i >> 3] &= (byte)~(0x80 >> (i & 7));
        }
    }

    // The first run of free units of the length asked for, starting on a multiple of align; -1 when there is none.
    private static int FindRun(byte[] map, int units, int align)
    {
        int run = 0, start = 0;
        for (int bit = 0; bit < UnitsPerRegion; bit++)
        {
            if (run == 0 && (bit & 7) == 0)
            {
                while (bit < UnitsPerRegion && map[bit >> 3] == 0xFF) bit += 8;
                if (bit >= UnitsPerRegion) break;
            }
            if (IsUsed(map, bit))
            {
                run = 0;
                continue;
            }
            if (run == 0)
            {
                if (bit % align != 0) continue;
                start = bit;
            }
            if (++run == units) return start;
        }
        return -1;
    }
}

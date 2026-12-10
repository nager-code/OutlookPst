using System;
using System.Collections.Generic;
using OutlookPst.Foundation;

namespace OutlookPst.Ndb;

/// <summary>
/// The NDB-layer writer. Blocks are <em>streamed</em> to the output as they are added — only the
/// small per-block BBT leaf entries and per-node NBT leaf entries are retained in memory, so peak
/// memory is bounded by the node/block count rather than the mailbox size. AMap pages are written at
/// their fixed cadence (placeholder first, patched once the region's extent is known). <see cref="Finalize"/>
/// packs and streams the NBT/BBT pages, patches the final AMap, and writes the header. Append-only.
/// </summary>
internal sealed class NdbWriter : NdbOutput
{
    private const ulong FirstBlockBidRaw = 4; // advances by 4
    private const ulong FirstPageBid = 4;     // page counter advances by 1

    private readonly PstOutputStream _output;
    private readonly List<BbtLeafEntry> _bbtEntries = new List<BbtLeafEntry>();
    private readonly List<NbtLeafEntry> _nodes = new List<NbtLeafEntry>();
    private readonly Dictionary<uint, uint> _maxNidIndexByType = new Dictionary<uint, uint>();
    private readonly uint[] _nidFloor = PstHeader.CreateDefaultRgnid();

    private ulong _nextBlockBidRaw = FirstBlockBidRaw;
    private ulong _nextPageBid = FirstPageBid;

    // AMap streaming state. The gaps are the padding in front of pages aligned to 512 bytes: inside the extent
    // an AMap marks as used, but used by nothing, so it leaves them free.
    private readonly List<(long Start, long End)> _gaps = new List<(long Start, long End)>();
    private long _regionStart;
    private long _curAMapOffset;
    private long _cbAMapFree;
    private long _lastAMapIb;
    private int _regionIndex;
    private bool _finalized;

    // The regions the items may fill, and those the file may fill now: more once it is being completed.
    private readonly int _itemRegions;
    private int _regionLimit;

    // FMap patching state: each FMap page's file offset + the AMap region it starts covering, and the
    // per-region free-slot count (min(freeBytes/64, 255)) recorded as each AMap closes. FMap bytes are
    // filled in at Finalize because an FMap is written before the regions it covers exist.
    private readonly List<(long offset, int coverStart)> _fmaps = new List<(long, int)>();
    private readonly List<int> _regionFreeSlots = new List<int>();

    /// <summary>Begins a streaming write: reserves the header and the first region's map pages.</summary>
    public NdbWriter(PstOutputStream output) : this(output, PstConstants.MaxAMapRegions) { }

    // With a limit of its own, which lets the tests reach it without writing gigabytes.
    internal NdbWriter(PstOutputStream output, int itemRegions)
    {
        _output = output ?? throw new ArgumentNullException(nameof(output));
        if (itemRegions < 1 || itemRegions > PstConstants.MaxAMapRegions) throw new ArgumentOutOfRangeException(nameof(itemRegions));
        _itemRegions = _regionLimit = itemRegions;
        _output.ReserveHeader(PstConstants.HeaderSize);
        PadTo(PstConstants.FirstAMapOffset);          // 0x4400
        _regionIndex = 0;
        _regionStart = PstConstants.FirstAMapOffset;
        StartRegion();
    }

    // Writes the map pages that lead a region: the AMap placeholder (patched later); on every eighth
    // region the PMap page that must immediately follow that AMap (MS-PST 2.2.2.7.3); and, from region
    // 128 onward every 496 regions, the FMap page that follows the PMap (2.2.2.7.4). FMap regions are
    // always PMap regions (128 and 496 are multiples of 8), so the order is AMap, PMap, FMap.
    private void StartRegion()
    {
        if (_regionIndex >= _regionLimit)
            throw new PstFileFullException(_regionLimit > _itemRegions
                ? $"Completing this PST would take more than the {_regionLimit:N0} allocation map regions " +
                  $"({_regionLimit * PstConstants.AMapSpan:N0} bytes) a single file may have."
                : $"This PST reached the {_itemRegions:N0} allocation map regions ({_itemRegions * PstConstants.AMapSpan:N0} bytes) " +
                  "the items of a single file may fill. An export to a file path starts a new part before an item that " +
                  "does not fit, so it gets here only with an item larger than a part may be; an export to an output " +
                  "stream of the caller (Create(PstOutputStream)) cannot start a new part.");

        _curAMapOffset = _regionStart;
        _lastAMapIb = _regionStart;
        WriteAMapPlaceholder();                       // patched at region close / Finalize
        if (_regionIndex % PstConstants.AMapsPerPMap == 0)
            _output.Append(AllocationMapBuilder.BuildPMapPage((ulong)_output.Position));
        if (_regionIndex >= PstConstants.FirstFMapRegion &&
            (_regionIndex - PstConstants.FirstFMapRegion) % PstConstants.AMapsPerFMap == 0)
        {
            long fmapOff = _output.Position;
            _fmaps.Add((fmapOff, _regionIndex));                    // patched with real free counts at Finalize
            _output.Append(AllocationMapBuilder.BuildFMapPage((ulong)fmapOff, null)); // placeholder (zeros)
        }
        if (_regionIndex >= PstConstants.FirstFPMapRegion &&
            (_regionIndex - PstConstants.FirstFPMapRegion) % PstConstants.AMapsPerFPMap == 0)
            _output.Append(AllocationMapBuilder.BuildFPMapPage((ulong)_output.Position));
    }

    // The state of the writer at one moment: enough to return to it (see RollbackTo).
    private sealed class Mark
    {
        internal readonly long Position, RegionStart, CurAMapOffset, CbAMapFree, LastAMapIb;
        internal readonly int BlockCount, NodeCount, RegionIndex, FMapCount, FreeSlotCount;
        internal readonly ulong NextBlockBidRaw;

        internal Mark(long position, long regionStart, long curAMapOffset, long cbAMapFree, long lastAMapIb,
            int blockCount, int nodeCount, int regionIndex, int fmapCount, int freeSlotCount, ulong nextBlockBidRaw)
        {
            Position = position; RegionStart = regionStart; CurAMapOffset = curAMapOffset; CbAMapFree = cbAMapFree;
            LastAMapIb = lastAMapIb; BlockCount = blockCount; NodeCount = nodeCount; RegionIndex = regionIndex;
            FMapCount = fmapCount; FreeSlotCount = freeSlotCount; NextBlockBidRaw = nextBlockBidRaw;
        }
    }

    /// <inheritdoc/>
    public override NdbMark CreateMark() => new NdbMark(new Mark(_output.Position, _regionStart, _curAMapOffset, _cbAMapFree, _lastAMapIb,
        _bbtEntries.Count, _nodes.Count, _regionIndex, _fmaps.Count, _regionFreeSlots.Count, _nextBlockBidRaw));

    /// <summary>
    /// Undoes everything written since <paramref name="marked"/>: the blocks and nodes are forgotten and
    /// the output is cut back, so an item that failed halfway leaves nothing behind. A map page of a
    /// region that was closed in between is written again when that region closes the next time.
    /// </summary>
    public override void RollbackTo(NdbMark marked)
    {
        if (marked.State is not Mark mark) throw new ArgumentException("The mark is not one of this writer.", nameof(marked));
        if (_finalized) throw new InvalidOperationException("Cannot roll back a finalized file.");
        _bbtEntries.RemoveRange(mark.BlockCount, _bbtEntries.Count - mark.BlockCount);
        _nodes.RemoveRange(mark.NodeCount, _nodes.Count - mark.NodeCount);
        _fmaps.RemoveRange(mark.FMapCount, _fmaps.Count - mark.FMapCount);
        _regionFreeSlots.RemoveRange(mark.FreeSlotCount, _regionFreeSlots.Count - mark.FreeSlotCount);
        _nextBlockBidRaw = mark.NextBlockBidRaw;
        _regionStart = mark.RegionStart;
        _gaps.RemoveAll(gap => gap.Start >= mark.Position);
        _curAMapOffset = mark.CurAMapOffset;
        _cbAMapFree = mark.CbAMapFree;
        _lastAMapIb = mark.LastAMapIb;
        _regionIndex = mark.RegionIndex;
        _output.TruncateTo(mark.Position);
    }

    /// <summary>Streams a block (assigning its BID) and returns the BID.</summary>
    public override Bid AddBlock(byte[] data, bool isInternal = false) => AddBlock(data, isInternal, NdbFormat.DefaultRefCount);

    /// <summary>Streams a block with a reference count of its own (assigning its BID) and returns the BID.</summary>
    public Bid AddBlock(byte[] data, bool isInternal, ushort refCount)
    {
        Bid bid = AllocateBlockBid(isInternal);
        var block = new Block(bid, data, refCount);
        block.Ib = ReserveSpace(block.TotalSize, PstConstants.BlockAlignment); // 64-byte-aligned block
        _output.Append(BlockSerializer.Serialize(block));
        _bbtEntries.Add(new BbtLeafEntry(bid, (ulong)block.Ib, (ushort)data.Length, refCount));
        return bid;
    }

    /// <summary>Records an NBT node and tracks the per-type max nidIndex for the header rgnid counters.</summary>
    public override void AddNode(Nid nid, Bid bidData, Bid bidSub, Nid nidParent)
    {
        _nodes.Add(new NbtLeafEntry(nid, bidData, bidSub, nidParent));
        uint type = (uint)nid.Type;
        if (!_maxNidIndexByType.TryGetValue(type, out uint cur) || nid.Index > cur)
            _maxNidIndexByType[type] = nid.Index;
    }

    /// <summary>
    /// Makes the header's next-NID counters (<c>rgnid</c>) at least <paramref name="rgnid"/>, as when the nodes come
    /// from another file: IDs that file handed out before stay unused, even those of nodes it has deleted since.
    /// </summary>
    public void ReserveNids(IReadOnlyList<uint> rgnid)
    {
        if (rgnid == null) throw new ArgumentNullException(nameof(rgnid));
        for (int type = 0; type < Math.Min(32, rgnid.Count); type++)
            _nidFloor[type] = Math.Max(_nidFloor[type], rgnid[type]);
    }

    /// <summary>
    /// Lets what completes the file (the folders, their tables, the B-trees) go past the regions the items may
    /// fill, into the reserve kept for it (<see cref="PstConstants.CompletionReserveRegions"/>).
    /// </summary>
    internal void BeginCompletion() => _regionLimit = _itemRegions + _itemRegions / PstConstants.CompletionReserveDivisor;

    /// <summary>
    /// At most how many bytes the file grows by from here when blocks of <paramref name="dataBytes"/> bytes in all,
    /// at most <paramref name="blocks"/> of them, and <paramref name="nodes"/> nodes are added and it is finalized:
    /// the blocks with their trailers and alignment, the pages of the two B-trees over all blocks and nodes, and
    /// the map pages of the regions this fills, with what a region leaves unused at its end, and the end of the
    /// last region, which the file is filled up to.
    /// </summary>
    internal long BytesToFinish(long dataBytes, long blocks, long nodes)
    {
        long bytes = dataBytes + blocks * (PstConstants.BlockTrailerSize + PstConstants.BlockAlignment - 1)
            + (BTreePages(_bbtEntries.Count + blocks, NdbFormat.BbtLeafMax)
               + BTreePages(_nodes.Count + nodes, NdbFormat.NbtLeafMax) + 2) * PstConstants.PageSize;
        // A region starts with up to four map pages (AMap, PMap, FMap, FPMap), and a block that does not fit in
        // what is left of a region goes to the next one.
        const long unused = 4 * PstConstants.PageSize + PstConstants.MaxBlockSize;
        long regions = bytes / (PstConstants.AMapSpan - unused) + 1;
        return bytes + regions * unused + PstConstants.AMapSpan;
    }

    // The pages of a B-tree over that many entries, packed as WriteBbt and WriteNbt pack them.
    private static long BTreePages(long entries, int leafMax)
    {
        long level = Math.Max(1, (entries + leafMax - 1) / leafMax);
        long pages = level;
        while (level > 1)
        {
            level = (level + NdbFormat.IntermediateMax - 1) / NdbFormat.IntermediateMax;
            pages += level;
        }
        return pages;
    }

    /// <summary>Packs the NBT/BBT, streams their pages, patches the final AMap, and writes the header.</summary>
    public PstHeader Finalize()
    {
        if (_finalized) throw new InvalidOperationException("Finalize has already been called.");
        BeginCompletion();
        _finalized = true;

        // The pages of the two trees are written as they are built: a file of millions of blocks has hundreds
        // of thousands of them.
        BTreePageNode bbtRoot = BTreeBuilder.WriteBbt(_bbtEntries, AllocPageBid, StreamPage);
        BTreePageNode nbtRoot = BTreeBuilder.WriteNbt(_nodes, AllocPageBid, StreamPage);

        PatchAMap(_curAMapOffset, _output.Position);   // final region (records its free count too)
        PatchFMaps();                                  // now every region's free count is known
        long fileEof = _regionStart + PstConstants.AMapSpan;
        PadTo(fileEof);

        var header = new PstHeader
        {
            BidNextB = _nextBlockBidRaw,
            BidNextP = _nextPageBid,
            IbFileEof = (ulong)fileEof,
            IbAMapLast = (ulong)_lastAMapIb,
            CbAMapFree = (ulong)_cbAMapFree,
            BrefNbt = new Bref(nbtRoot.Bid, (ulong)nbtRoot.Ib),
            BrefBbt = new Bref(bbtRoot.Bid, (ulong)bbtRoot.Ib),
            Rgnid = BuildRgnid(),
        };
        // What the header names reaches the disk before the header does: a file cut short by a power loss must not
        // have a header that names B-trees it does not hold.
        _output.FlushToDisk();
        _output.PatchAt(0, HeaderWriter.Serialize(header));
        _output.Flush();
        return header;
    }

    private Bid AllocateBlockBid(bool isInternal)
    {
        ulong raw = _nextBlockBidRaw;
        _nextBlockBidRaw += 4;
        return new Bid(isInternal ? raw | Bid.InternalMask : raw);
    }

    private Bid AllocPageBid() => new Bid(_nextPageBid++);

    private void StreamPage(BTreePageNode page)
    {
        // Pages (BTPAGE/AMap) must be 512-byte aligned; Outlook rejects a page on a non-page boundary
        // ("Page has misaligned or zero ib"). Blocks are only 64-byte aligned, so a run of blocks
        // leaves the cursor off a page boundary — align up before writing the page.
        page.Ib = ReserveSpace(PstConstants.PageSize, PstConstants.PageSize);
        _output.Append(BTreePageSerializer.Serialize(page));
    }

    // Ensures there is room for an item of <paramref name="size"/> bytes, aligned up to
    // <paramref name="alignment"/>, before the next AMap boundary — inserting (and patching the
    // previous) AMap page as needed. Any alignment padding falls inside the region's allocated
    // extent, so the contiguous AMap mark-up still covers it. Returns the offset to write at.
    private long ReserveSpace(int size, int alignment)
    {
        long regionEnd = _regionStart + PstConstants.AMapSpan;
        long aligned = AlignUp(_output.Position, alignment);
        if (aligned + size > regionEnd)
        {
            PatchAMap(_curAMapOffset, _output.Position);   // close the current region
            PadTo(regionEnd);
            _regionStart = regionEnd;
            _regionIndex++;
            StartRegion();
            aligned = AlignUp(_output.Position, alignment);
        }
        if (aligned > _output.Position) _gaps.Add((_output.Position, aligned));
        PadTo(aligned);
        return aligned;
    }

    private static long AlignUp(long value, int alignment) =>
        (value + alignment - 1) / alignment * alignment;

    private void WriteAMapPlaceholder() => _output.Append(new byte[PstConstants.PageSize]);

    private void PatchAMap(long offset, long allocatedEnd)
    {
        var gaps = _gaps.FindAll(gap => gap.Start >= offset && gap.End <= allocatedEnd);
        _output.PatchAt(offset, AllocationMapBuilder.BuildAMapPage((ulong)offset, allocatedEnd, gaps));
        long free = AllocationMapBuilder.FreeBytes((ulong)offset, allocatedEnd);
        long gapBytes = 0;
        foreach (var (start, end) in gaps) gapBytes += end - start;
        _cbAMapFree += free + gapBytes;
        // Record this region's longest free run (capped to a byte) for the covering FMap page: the free units at
        // the end of the region; a gap is shorter than a page.
        _regionFreeSlots.Add((int)Math.Min(free / PstConstants.BlockAlignment, 255));
    }

    // Fills each FMap page's 496 bytes with the covered AMaps' free-slot counts (recorded as regions
    // closed) and patches the page in place. Called at Finalize once every region's free count is known.
    private void PatchFMaps()
    {
        foreach (var (offset, coverStart) in _fmaps)
        {
            var map = new byte[PstConstants.AMapDataBytes]; // 496 bytes, one per covered AMap
            for (int i = 0; i < map.Length; i++)
            {
                int region = coverStart + i;
                map[i] = region < _regionFreeSlots.Count ? (byte)_regionFreeSlots[region] : (byte)0;
            }
            _output.PatchAt(offset, AllocationMapBuilder.BuildFMapPage((ulong)offset, map));
        }
    }

    private void PadTo(long target)
    {
        long count = target - _output.Position;
        if (count < 0) throw new InvalidOperationException("Layout overran a boundary.");
        if (count > 0) _output.Append(new byte[count]);
    }

    private uint[] BuildRgnid()
    {
        var rgnid = (uint[])_nidFloor.Clone();
        foreach (var kv in _maxNidIndexByType)
            if (kv.Key < 32 && kv.Value + 1 > rgnid[kv.Key])
                rgnid[kv.Key] = kv.Value + 1;
        return rgnid;
    }
}

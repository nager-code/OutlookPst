using System;
using System.Buffers;
using System.Buffers.Binary;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.IO;
using System.IO.Compression;
using OutlookPst.Foundation;

namespace OutlookPst.Ndb;

/// <summary>
/// Reads the node database of a file (MS-PST 2.2): the node and block B-trees, blocks, data trees and subnode
/// trees. Look-ups go down the B-trees page by page, so nothing is loaded up front and memory does not grow with the
/// file; recently read pages are kept in a small cache.
/// </summary>
/// <remarks>
/// <para>Every structure is checked before it is used: offsets and sizes against the file and the format, the
/// trailer of every page and block against the entry that led to it, and checksums unless
/// <see cref="PstReadOptions.VerifyChecksums"/> is off. B-trees are followed only downwards one level per step,
/// lists of blocks for the two levels and subnode trees for the one level the format has, and a page reached twice
/// while a tree is walked ends the walk. A check that fails raises a <see cref="PstFormatException"/>.</para>
/// <para>An instance may be used from several threads at once.</para>
/// </remarks>
public sealed class NdbReader
{
    // The deepest a node or block B-tree may be. Real files have three or four levels; the limit keeps a damaged
    // root from sending a look-up down a long chain of pages.
    internal const int MaxTreeDepth = 32;
    private const int PageCacheCapacity = 512;
    private const byte DataListType = 0x01;
    private const byte SubnodeListType = 0x02;

    private readonly PstSource _source;
    private readonly LruCache<long, byte[]> _pages = new LruCache<long, byte[]>(PageCacheCapacity);

    internal NdbReader(PstSource source, PstReadOptions options)
    {
        _source = source;
        Options = options;
        var buffer = new byte[HeaderReader.ReadSize];
        int read = source.ReadAtMost(0, buffer);
        Header = HeaderReader.Read(buffer.AsSpan(0, read), options.VerifyChecksums);
        Layout = FormatLayout.For(Header.Format);
    }

    /// <summary>The header of the file.</summary>
    internal PstHeader Header { get; }

    /// <summary>The variant of the format.</summary>
    public PstFormat Format => Header.Format;

    /// <summary>How data blocks are encoded.</summary>
    public BlockEncoding Encoding => Header.Encoding;

    /// <summary>The length of the file in bytes.</summary>
    public long FileLength => _source.Length;

    internal FormatLayout Layout { get; }

    internal PstReadOptions Options { get; }

    // ---------------------------------------------------------------------------------------------------------------
    // Nodes

    /// <summary>Looks a node up in the node B-tree.</summary>
    public bool TryFindNode(Nid nid, out NodeEntry entry)
    {
        if (TrySearch(Header.BrefNbt, PageType.Nbt, nid.Value, out var page, out int offset))
        {
            entry = ParseNodeEntry(page.AsSpan(offset));
            return true;
        }
        entry = default;
        return false;
    }

    /// <summary>Gets a node by its ID.</summary>
    /// <exception cref="KeyNotFoundException">The file has no such node.</exception>
    public Node GetNode(Nid nid) =>
        TryGetNode(nid, out var node) ? node : throw new KeyNotFoundException($"The file has no node {nid}.");

    /// <summary>Gets a node by its ID, if the file has it.</summary>
    public bool TryGetNode(Nid nid, [NotNullWhen(true)] out Node? node)
    {
        node = TryFindNode(nid, out var entry) ? OpenNode(entry) : null;
        return node != null;
    }

    /// <summary>Opens a node from its entry in the node B-tree, as <see cref="EnumerateNodes"/> returns them.</summary>
    public Node OpenNode(NodeEntry entry) =>
        new Node(this, entry.Nid, entry.DataBid, entry.SubnodeBid, entry.ParentNid, isSubnode: false);

    /// <summary>Walks the node B-tree and returns every node in the order of the IDs.</summary>
    public IEnumerable<NodeEntry> EnumerateNodes()
    {
        foreach (var (page, offset) in EnumerateLeaves(Header.BrefNbt, PageType.Nbt))
            yield return ParseNodeEntry(page.AsSpan(offset));
    }

    // ---------------------------------------------------------------------------------------------------------------
    // Blocks

    /// <summary>Looks a block up in the block B-tree.</summary>
    public bool TryFindBlock(Bid bid, out BlockEntry entry)
    {
        if (TrySearch(Header.BrefBbt, PageType.Bbt, bid.Value & ~Bid.ReservedMask, out var page, out int offset))
        {
            entry = ParseBlockEntry(page.AsSpan(offset));
            return true;
        }
        entry = default;
        return false;
    }

    /// <summary>Walks the block B-tree and returns every block in the order of the IDs.</summary>
    public IEnumerable<BlockEntry> EnumerateBlocks()
    {
        foreach (var (page, offset) in EnumerateLeaves(Header.BrefBbt, PageType.Bbt))
            yield return ParseBlockEntry(page.AsSpan(offset));
    }

    /// <summary>Reads the data of one block: checked, decompressed and decoded.</summary>
    public byte[] ReadBlock(Bid bid) => ReadBlock(FindBlock(bid));

    /// <summary>Reads the data of one block: checked, decompressed and decoded.</summary>
    public byte[] ReadBlock(BlockEntry entry)
    {
        if (entry.StoredSize > Layout.MaxBlockDataSize || entry.Size > Layout.MaxBlockDataSize ||
            (entry.IsCompressed && !Layout.HasCompressedBlocks))
            throw new PstFormatException($"The file is damaged: block {entry.Bid} claims {entry.Size} bytes", entry.Offset);

        int span = (int)Layout.BlockSpan(entry.StoredSize);
        byte[] buffer = ArrayPool<byte>.Shared.Rent(span);
        try
        {
            _source.ReadExactly(entry.Offset, buffer.AsSpan(0, span));
            CheckBlockTrailer(entry, buffer.AsSpan(span - Layout.BlockTrailerSize, Layout.BlockTrailerSize),
                buffer.AsSpan(0, entry.StoredSize));

            byte[] data = entry.IsCompressed
                ? Inflate(buffer, entry)
                : buffer.AsSpan(0, entry.StoredSize).ToArray();
            if (!entry.Bid.IsInternal)
                BlockCodec.Decode(data, Header.Encoding, entry.Bid.Value);
            return data;
        }
        finally
        {
            ArrayPool<byte>.Shared.Return(buffer);
        }
    }

    /// <summary>
    /// Reads where the data of a node or subnode lies: one data block, or the data blocks an XBLOCK or XXBLOCK lists
    /// (MS-PST 2.2.2.8.3.2). The lists are read and checked now; the data blocks when the data is read.
    /// </summary>
    public NodeData ReadData(Bid bid)
    {
        if (bid.Value == 0)
            return new NodeData(this, Array.Empty<BlockEntry>(), 0);

        var top = FindBlock(bid);
        if (!top.Bid.IsInternal)
            return new NodeData(this, new[] { top }, top.Size);

        var lists = ReadDataLists(top);
        long total = 0;
        int count = 0;
        foreach (var list in lists)
        {
            total += list.Total;
            count += list.Blocks.Length;
        }
        var leaves = new BlockEntry[count];
        count = 0;
        foreach (var list in lists)
        {
            list.Blocks.CopyTo(leaves, count);
            count += list.Blocks.Length;
        }
        return new NodeData(this, leaves, total);
    }

    /// <summary>An XBLOCK: the data blocks it names, by their IDs as it names them and as the block B-tree has them, and the bytes it says they hold.</summary>
    internal sealed record DataList(BlockEntry List, long Total, ulong[] Ids, BlockEntry[] Blocks);

    /// <summary>
    /// Reads the XBLOCKs under an XBLOCK or XXBLOCK (MS-PST 2.2.2.8.3.2), for <see cref="ReadData"/> and for the change
    /// of data in place (<see cref="DataTreeChange"/>), and finds the data blocks they name in the block B-tree. It
    /// checks that an XXBLOCK names XBLOCKs only and an XBLOCK data blocks only, that each list holds the bytes it
    /// says and the XXBLOCK the bytes of its lists, and that no block has two places in the data.
    /// </summary>
    internal List<DataList> ReadDataLists(BlockEntry top)
    {
        var (level, total, ids) = ReadDataList(top);
        // A block has one place in the data of a node. A list that names one block again and again would make
        // 4 GB of data out of a file of a few kilobytes, and a list of lists that names one list again and again
        // would have that list read, and its blocks looked up, as often; no file Outlook wrote does either. So a
        // block or list named again is refused where it is named, before anything is looked up for it: what a
        // tree costs to read is then bounded by the blocks the file has.
        var seen = new HashSet<ulong>();
        var lists = new List<DataList>(level == 1 ? 1 : ids.Length);
        if (level == 1)
        {
            lists.Add(new DataList(top, total, ids, FindDataBlocks(ids, top, top, seen)));
        }
        else
        {
            var listIds = new HashSet<ulong>();
            long named = 0;
            foreach (ulong id in ids)
            {
                if (!listIds.Add(id & ~Bid.ReservedMask))
                    throw new PstFormatException($"The file is damaged: the list of lists {top.Bid} names list {new Bid(id)} more than once", top.Offset);
                var child = FindBlock(new Bid(id));
                var (childLevel, childTotal, childIds) = child.Bid.IsInternal
                    ? ReadDataList(child)
                    : throw new PstFormatException($"The file is damaged: the list of lists {top.Bid} names a data block", top.Offset);
                if (childLevel != 1)
                    throw new PstFormatException($"The file is damaged: the list of lists {top.Bid} names a list of lists", top.Offset);
                named += childTotal;
                if (named > total)
                    throw new PstFormatException($"The file is damaged: the lists under {top.Bid} name more data than it", top.Offset);
                lists.Add(new DataList(child, childTotal, childIds, FindDataBlocks(childIds, child, top, seen)));
            }
            if (named != total)
                throw new PstFormatException($"The file is damaged: the lists under {top.Bid} name less data than it", top.Offset);
        }

        foreach (var list in lists)
        {
            long sum = 0;
            foreach (var leaf in list.Blocks) sum += leaf.Size;
            if (sum != list.Total)
                throw new PstFormatException($"The file is damaged: the data blocks under {list.List.Bid} hold {sum} bytes, not {list.Total}", list.List.Offset);
        }
        return lists;
    }

    /// <summary>
    /// Reads the subnodes a node's subnode block lists (MS-PST 2.2.2.8.3.3): an SLBLOCK, or an SIBLOCK over SLBLOCKs.
    /// </summary>
    internal IReadOnlyDictionary<Nid, SlEntry> ReadSubnodes(Bid bid) => ReadSubnodeMap(bid);

    internal Dictionary<Nid, SlEntry> ReadSubnodeMap(Bid bid)
    {
        var result = new Dictionary<Nid, SlEntry>();
        if (bid.Value != 0)
            ReadSubnodeBlock(FindBlock(bid), result, allowIntermediate: true);
        return result;
    }

    internal BlockEntry FindBlock(Bid bid) =>
        TryFindBlock(bid, out var entry)
            ? entry
            : throw new PstFormatException($"The file is damaged: block {bid} is not in the block B-tree.");

    // ---------------------------------------------------------------------------------------------------------------
    // For changing the file in place

    /// <summary>Reads a page of a B-tree, checked as a look-up checks it. The array is shared: it must not change.</summary>
    internal (byte[] Page, int Count, int EntrySize, int Level) ReadTreePage(Bref bref, PageType type, int expectedLevel)
    {
        var page = ReadPage(bref, type);
        var info = ParsePage(page, bref, type, expectedLevel);
        return (page, info.Count, info.EntrySize, info.Level);
    }

    /// <summary>The key of an entry of a B-tree page, as look-ups compare it.</summary>
    internal ulong KeyOf(byte[] page, int offset, PageType type) => ReadKey(page, offset, type);

    /// <summary>The page an entry of an intermediate B-tree page refers to.</summary>
    internal Bref ChildOf(byte[] page, int offset) => Layout.ReadBref(page.AsSpan(offset + Layout.BidSize));

    /// <summary>Every page of a B-tree, from the root down; a page reached twice is damage.</summary>
    internal IEnumerable<Bref> EnumeratePages(Bref root, PageType type)
    {
        var visited = new HashSet<ulong>();
        var pending = new Stack<(Bref Bref, int Level)>();
        pending.Push((root, -1));
        while (pending.Count > 0)
        {
            var (bref, expectedLevel) = pending.Pop();
            if (!visited.Add(bref.Ib))
                throw new PstFormatException("The file is damaged: a B-tree page is reached twice", (long)Math.Min(bref.Ib, long.MaxValue));
            var page = ReadPage(bref, type);
            var info = ParsePage(page, bref, type, expectedLevel);
            yield return bref;
            if (info.Level == 0) continue;
            for (int i = info.Count - 1; i >= 0; i--)
                pending.Push((Layout.ReadBref(page.AsSpan(i * info.EntrySize + Layout.BidSize)), info.Level - 1));
        }
    }

    /// <summary>
    /// The largest key of a B-tree: the last entry of the rightmost page of each level. Null for an empty tree.
    /// </summary>
    internal ulong? LastKey(Bref root, PageType type)
    {
        var bref = root;
        int expectedLevel = -1;
        for (int depth = 0; depth <= MaxTreeDepth; depth++)
        {
            var page = ReadPage(bref, type);
            var info = ParsePage(page, bref, type, expectedLevel);
            if (info.Count == 0)
                return null;
            int last = (info.Count - 1) * info.EntrySize;
            if (info.Level == 0)
                return ReadKey(page, last, type);
            bref = Layout.ReadBref(page.AsSpan(last + Layout.BidSize));
            expectedLevel = info.Level - 1;
        }
        throw new PstFormatException($"The file is damaged: a {type} B-tree is deeper than {MaxTreeDepth} levels.");
    }

    /// <summary>Reads bytes of the file that no structure describes, such as an allocation map page.</summary>
    internal void ReadRaw(long offset, Span<byte> buffer) => _source.ReadExactly(offset, buffer);

    // ---------------------------------------------------------------------------------------------------------------
    // B-trees

    private bool TrySearch(Bref root, PageType type, ulong key, out byte[] page, out int entryOffset)
    {
        var bref = root;
        int expectedLevel = -1;
        for (int depth = 0; depth <= MaxTreeDepth; depth++)
        {
            page = ReadPage(bref, type);
            var info = ParsePage(page, bref, type, expectedLevel);
            if (info.Level == 0)
            {
                entryOffset = FindLeaf(page, info, type, key);
                return entryOffset >= 0;
            }

            int child = FindChild(page, info, type, key);
            if (child < 0)
                break;
            bref = Layout.ReadBref(page.AsSpan(child * info.EntrySize + Layout.BidSize));
            expectedLevel = info.Level - 1;
        }
        page = Array.Empty<byte>();
        entryOffset = -1;
        return false;
    }

    // The last entry of an intermediate page whose key is not above the one looked for: its page holds the key.
    private int FindChild(byte[] page, PageInfo info, PageType type, ulong key)
    {
        int lo = 0, hi = info.Count - 1, found = -1;
        while (lo <= hi)
        {
            int mid = (lo + hi) >>> 1;
            if (ReadKey(page, mid * info.EntrySize, type) <= key)
            {
                found = mid;
                lo = mid + 1;
            }
            else
            {
                hi = mid - 1;
            }
        }
        return found;
    }

    private int FindLeaf(byte[] page, PageInfo info, PageType type, ulong key)
    {
        int lo = 0, hi = info.Count - 1;
        while (lo <= hi)
        {
            int mid = (lo + hi) >>> 1;
            ulong k = ReadKey(page, mid * info.EntrySize, type);
            if (k == key)
                return mid * info.EntrySize;
            if (k < key)
                lo = mid + 1;
            else
                hi = mid - 1;
        }
        return -1;
    }

    // Keys of the node B-tree are NIDs (the Unicode entries widen them to 8 bytes); those of the block B-tree are
    // BIDs, whose lowest bit readers ignore (MS-PST 2.2.2.2).
    private ulong ReadKey(byte[] page, int offset, PageType type)
    {
        ulong raw = Layout.ReadId(page.AsSpan(offset));
        return type == PageType.Nbt ? (uint)raw : raw & ~Bid.ReservedMask;
    }

    private IEnumerable<(byte[] Page, int Offset)> EnumerateLeaves(Bref root, PageType type)
    {
        var visited = new HashSet<ulong>();
        var pending = new Stack<(Bref Bref, int Level)>();
        pending.Push((root, -1));
        while (pending.Count > 0)
        {
            var (bref, expectedLevel) = pending.Pop();
            if (!visited.Add(bref.Ib))
                throw new PstFormatException("The file is damaged: a B-tree page is reached twice", (long)Math.Min(bref.Ib, long.MaxValue));

            var page = ReadPage(bref, type);
            var info = ParsePage(page, bref, type, expectedLevel);
            if (info.Level == 0)
            {
                for (int i = 0; i < info.Count; i++)
                    yield return (page, i * info.EntrySize);
            }
            else
            {
                // Pushed in reverse, so the children come off the stack in the order of their keys.
                for (int i = info.Count - 1; i >= 0; i--)
                    pending.Push((Layout.ReadBref(page.AsSpan(i * info.EntrySize + Layout.BidSize)), info.Level - 1));
            }
        }
    }

    private byte[] ReadPage(Bref bref, PageType type)
    {
        if (bref.Ib > long.MaxValue)
            throw new PstFormatException($"The file is damaged: a B-tree page lies at 0x{bref.Ib:X}, beyond any file");
        long ib = (long)bref.Ib;
        if (_pages.TryGet(ib, out var cached))
        {
            CheckPageTrailer(cached, bref, type, verifyChecksum: false);
            return cached;
        }

        var page = new byte[Layout.PageSize];
        _source.ReadExactly(ib, page);
        CheckPageTrailer(page, bref, type, Options.VerifyChecksums);
        _pages.Add(ib, page);
        return page;
    }

    // PAGETRAILER (MS-PST 2.2.2.7.1): ptype, ptypeRepeat, wSig, then dwCRC and bid (Unicode) or bid and dwCRC (ANSI);
    // 4 KB pages add 8 bytes of unknown use.
    private void CheckPageTrailer(byte[] page, Bref bref, PageType type, bool verifyChecksum)
    {
        long ib = (long)bref.Ib;
        int t = Layout.PageSize - Layout.PageTrailerSize;
        if (page[t] != (byte)type || page[t + 1] != (byte)type)
            throw new PstFormatException($"The file is damaged: the page at the place of a {type} page is of type 0x{page[t]:X2}", ib);

        ushort signature = BinaryPrimitives.ReadUInt16LittleEndian(page.AsSpan(t + 2));
        uint crc;
        ulong bid;
        if (Layout.Format == PstFormat.Ansi)
        {
            bid = BinaryPrimitives.ReadUInt32LittleEndian(page.AsSpan(t + 4));
            crc = BinaryPrimitives.ReadUInt32LittleEndian(page.AsSpan(t + 8));
        }
        else
        {
            crc = BinaryPrimitives.ReadUInt32LittleEndian(page.AsSpan(t + 4));
            bid = BinaryPrimitives.ReadUInt64LittleEndian(page.AsSpan(t + 8));
        }

        if (bid != bref.Bid.Value)
            throw new PstFormatException($"The file is damaged: the page is {new Bid(bid)}, not {bref.Bid}", ib);
        if (!verifyChecksum)
            return;
        if (signature != Signature.Compute(bref.Ib, bid))
            throw new PstFormatException("The file is damaged: the signature of a B-tree page does not match", ib);

        // [MS-PST] says the checksum covers the page before the trailer (500 bytes in ANSI files); libpff documents 496
        // bytes for ANSI files too. Both are accepted until real ANSI files settle it.
        bool match = Crc.Compute(page.AsSpan(0, t)) == crc ||
                     (Layout.Format == PstFormat.Ansi && Crc.Compute(page.AsSpan(0, Layout.BtEntriesSize)) == crc);
        if (!match)
            throw new PstFormatException("The file is damaged: the checksum of a B-tree page does not match", ib);
    }

    private PageInfo ParsePage(byte[] page, Bref bref, PageType type, int expectedLevel)
    {
        var meta = page.AsSpan(Layout.BtEntriesSize);
        int count, entrySize, level;
        if (Layout.WideEntryCounts)
        {
            count = BinaryPrimitives.ReadUInt16LittleEndian(meta);
            entrySize = meta[4];
            level = meta[5];
        }
        else
        {
            count = meta[0];
            entrySize = meta[2];
            level = meta[3];
        }

        int leafSize = type == PageType.Nbt ? Layout.NbtEntrySize : Layout.BbtEntrySize;
        int minSize = level > 0 ? Layout.BtEntrySize : leafSize;
        if (entrySize < minSize || (long)count * entrySize > Layout.BtEntriesSize || level > MaxTreeDepth ||
            (expectedLevel >= 0 && level != expectedLevel))
            throw new PstFormatException($"The file is damaged: a {type} page has {count} entries of {entrySize} bytes on level {level}",
                (long)bref.Ib);
        return new PageInfo(count, entrySize, level);
    }

    internal NodeEntry ParseNodeEntry(ReadOnlySpan<byte> e)
    {
        // NBTENTRY: nid, bidData, bidSub, nidParent. The Unicode form widens the NID to 8 bytes and pads the end.
        int w = Layout.BidSize;
        return new NodeEntry(
            new Nid((uint)Layout.ReadId(e)),
            new Bid(Layout.ReadId(e.Slice(w))),
            new Bid(Layout.ReadId(e.Slice(2 * w))),
            new Nid(BinaryPrimitives.ReadUInt32LittleEndian(e.Slice(3 * w))));
    }

    internal BlockEntry ParseBlockEntry(ReadOnlySpan<byte> e)
    {
        // BBTENTRY: BREF, cb, cRef. With 4 KB pages the stored size is followed by the size of the data inflated.
        var bref = Layout.ReadBref(e);
        if (bref.Ib > long.MaxValue)
            throw new PstFormatException($"The file is damaged: block {bref.Bid} lies at 0x{bref.Ib:X}, beyond any file");
        var rest = e.Slice(Layout.BrefSize);
        int stored = BinaryPrimitives.ReadUInt16LittleEndian(rest);
        int size = stored;
        int refCountOffset = 2;
        if (Layout.HasCompressedBlocks)
        {
            size = BinaryPrimitives.ReadUInt16LittleEndian(rest.Slice(2));
            refCountOffset = 4;
        }
        return new BlockEntry(bref.Bid, (long)bref.Ib, stored, size,
            BinaryPrimitives.ReadUInt16LittleEndian(rest.Slice(refCountOffset)));
    }

    // BLOCKTRAILER (MS-PST 2.2.2.8.1): cb, wSig, then dwCRC and bid (Unicode) or bid and dwCRC (ANSI); 4 KB pages
    // add 8 bytes that include the inflated size.
    private void CheckBlockTrailer(BlockEntry entry, ReadOnlySpan<byte> trailer, ReadOnlySpan<byte> stored)
    {
        var (cb, signature, crc, bid) = ReadBlockTrailer(trailer);
        if (cb != entry.StoredSize)
            throw new PstFormatException($"The file is damaged: block {entry.Bid} holds {cb} bytes, its entry says {entry.StoredSize}", entry.Offset);
        if ((bid & ~Bid.ReservedMask) != (entry.Bid.Value & ~Bid.ReservedMask))
            throw new PstFormatException($"The file is damaged: the block at the place of {entry.Bid} is {new Bid(bid)}", entry.Offset);
        if (!Options.VerifyChecksums)
            return;
        if (signature != Signature.Compute((ulong)entry.Offset, bid))
            throw new PstFormatException($"The file is damaged: the signature of block {entry.Bid} does not match", entry.Offset);
        if (Crc.Compute(stored) != crc)
            throw new PstFormatException($"The file is damaged: the checksum of block {entry.Bid} does not match", entry.Offset);
    }

    private (int Cb, ushort Signature, uint Crc, ulong Bid) ReadBlockTrailer(ReadOnlySpan<byte> trailer)
    {
        int cb = BinaryPrimitives.ReadUInt16LittleEndian(trailer);
        ushort signature = BinaryPrimitives.ReadUInt16LittleEndian(trailer.Slice(2));
        return Layout.Format == PstFormat.Ansi
            ? (cb, signature, BinaryPrimitives.ReadUInt32LittleEndian(trailer.Slice(8)), BinaryPrimitives.ReadUInt32LittleEndian(trailer.Slice(4)))
            : (cb, signature, BinaryPrimitives.ReadUInt32LittleEndian(trailer.Slice(4)), BinaryPrimitives.ReadUInt64LittleEndian(trailer.Slice(8)));
    }

    /// <summary>
    /// True when the block <paramref name="entry"/> names lies where the entry says: the trailer at that place names
    /// the block with its size and, when checksums are checked, has the signature of that place. Only then may the
    /// space be given up when the block goes: in a damaged file an entry may name the place of another block, which
    /// is still used. The data of the block is not checked; a block whose data is damaged still takes its place.
    /// </summary>
    internal bool IsBlockAt(BlockEntry entry)
    {
        if (entry.StoredSize > Layout.MaxBlockDataSize) return false;
        long span = Layout.BlockSpan(entry.StoredSize);
        if (entry.Offset < 0 || entry.Offset > _source.Length - span) return false;
        Span<byte> trailer = stackalloc byte[Layout.BlockTrailerSize];
        _source.ReadExactly(entry.Offset + span - trailer.Length, trailer);
        var (cb, signature, _, bid) = ReadBlockTrailer(trailer);
        return cb == entry.StoredSize
            && (bid & ~Bid.ReservedMask) == (entry.Bid.Value & ~Bid.ReservedMask)
            && (!Options.VerifyChecksums || signature == Signature.Compute((ulong)entry.Offset, bid));
    }

    // Blocks of files with 4 KB pages may be compressed with zlib (RFC 1950 around RFC 1951).
    private static byte[] Inflate(byte[] buffer, BlockEntry entry)
    {
        var data = new byte[entry.Size];
        try
        {
            using var input = new MemoryStream(buffer, 0, entry.StoredSize, writable: false);
            using var zlib = new ZLibStream(input, CompressionMode.Decompress);
            zlib.ReadExactly(data);
            if (zlib.ReadByte() >= 0)
                throw new PstFormatException($"The file is damaged: block {entry.Bid} inflates to more than {entry.Size} bytes", entry.Offset);
        }
        // zlib reports data it cannot read in more than one way: a stream that asks for a preset dictionary, for
        // one, is not "invalid data" to it but an error code, which .NET passes on as an IOException of its own
        // (ZLibException). The stream read here is memory, so an IOException can only come from the inflating.
        catch (Exception ex) when (ex is InvalidDataException || (ex is IOException && ex is not PstFormatException))
        {
            throw new PstFormatException($"The file is damaged: block {entry.Bid} does not inflate to {entry.Size} bytes", ex);
        }
        return data;
    }

    // XBLOCK and XXBLOCK (MS-PST 2.2.2.8.3.2.1, 2.2.2.8.3.2.2): btype 1, cLevel, cEnt, lcbTotal, block IDs.
    internal (int Level, long Total, ulong[] Ids) ReadDataList(BlockEntry entry)
    {
        var data = ReadBlock(entry);
        int w = Layout.BidSize;
        if (data.Length < 8 || data[0] != DataListType)
            throw new PstFormatException($"The file is damaged: block {entry.Bid} is not a list of data blocks", entry.Offset);
        int level = data[1];
        int count = BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(2));
        long total = BinaryPrimitives.ReadUInt32LittleEndian(data.AsSpan(4));
        if (level is < 1 or > 2 || count == 0 || 8 + (long)count * w > data.Length)
            throw new PstFormatException($"The file is damaged: the list of data blocks {entry.Bid} has {count} entries on level {level}", entry.Offset);

        var ids = new ulong[count];
        for (int i = 0; i < count; i++)
            ids[i] = Layout.ReadId(data.AsSpan(8 + i * w));
        return (level, total, ids);
    }

    private BlockEntry[] FindDataBlocks(ulong[] ids, BlockEntry list, BlockEntry top, HashSet<ulong> seen)
    {
        var blocks = new BlockEntry[ids.Length];
        for (int i = 0; i < ids.Length; i++)
        {
            if (!seen.Add(ids[i] & ~Bid.ReservedMask))
                throw new PstFormatException($"The file is damaged: the data under {top.Bid} names block {new Bid(ids[i])} more than once", top.Offset);
            blocks[i] = FindBlock(new Bid(ids[i]));
            if (blocks[i].Bid.IsInternal)
                throw new PstFormatException($"The file is damaged: the list of data blocks {list.Bid} names another list", list.Offset);
        }
        return blocks;
    }

    // SLBLOCK and SIBLOCK (MS-PST 2.2.2.8.3.3): btype 2, cLevel, cEnt, padding (Unicode), entries.
    private void ReadSubnodeBlock(BlockEntry entry, Dictionary<Nid, SlEntry> into, bool allowIntermediate)
    {
        if (!entry.Bid.IsInternal)
            throw new PstFormatException($"The file is damaged: block {entry.Bid} is named as a list of subnodes but holds data", entry.Offset);

        var data = ReadBlock(entry);
        int header = Layout.SubnodeHeaderSize;
        int w = Layout.BidSize;
        if (data.Length < header || data[0] != SubnodeListType)
            throw new PstFormatException($"The file is damaged: block {entry.Bid} is not a list of subnodes", entry.Offset);
        int level = data[1];
        int count = BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(2));
        int size = level == 0 ? Layout.SlEntrySize : Layout.SiEntrySize;
        if (level > 1 || (level == 1 && !allowIntermediate) || header + (long)count * size > data.Length)
            throw new PstFormatException($"The file is damaged: the list of subnodes {entry.Bid} has {count} entries on level {level}", entry.Offset);

        for (int i = 0; i < count; i++)
        {
            var e = data.AsSpan(header + i * size);
            var nid = new Nid((uint)Layout.ReadId(e));
            if (level == 0)
            {
                var sl = new SlEntry(nid, new Bid(Layout.ReadId(e.Slice(w))), new Bid(Layout.ReadId(e.Slice(2 * w))));
                if (!into.TryAdd(nid, sl))
                    throw new PstFormatException($"The file is damaged: subnode {nid} is listed twice", entry.Offset);
            }
            else
            {
                ReadSubnodeBlock(FindBlock(new Bid(Layout.ReadId(e.Slice(w)))), into, allowIntermediate: false);
            }
        }
    }

    private readonly record struct PageInfo(int Count, int EntrySize, int Level);
}

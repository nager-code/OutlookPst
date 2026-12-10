using System.Buffers.Binary;
using System.IO.Compression;
using OutlookPst;
using OutlookPst.Foundation;
using OutlookPst.Ltp;
using OutlookPst.Ndb;

namespace OutlookPst.Tests.Support;


/// <summary>Writes the node database of a file: blocks, phantom BBT entries, nodes, both B-trees and the header.</summary>
internal sealed class Synth
{
    public Synth(PstFormat format) { Format = format; L = FormatLayout.For(format); }

    public PstFormat Format { get; }
    internal FormatLayout L { get; }
    public BlockEncoding Encoding { get; set; } = BlockEncoding.None;

    // Real blocks: decoded data (data blocks) or raw bytes (internal blocks); Compress for 4K zlib blocks.
    public readonly SortedDictionary<ulong, (byte[] Data, bool Compress)> Blocks = new();
    // Entries of the BBT for which no block is written: where they point and the sizes they claim.
    public readonly SortedDictionary<ulong, (long Ib, int Stored, int Size)> Phantoms = new();
    public readonly SortedDictionary<uint, NodeEntry> Nodes = new();
    public uint[] Rgnid = Enumerable.Repeat(0x10000u, 32).ToArray();
    private ulong _nextIndex = 0x40000;

    public ulong NewBid(bool isInternal) => new Bid(_nextIndex++, isInternal).Value;

    /// <summary>Every block and node of a Unicode file the library wrote.</summary>
    public static Synth From(string path, PstFormat format)
    {
        var s = new Synth(format);
        using var pst = PstFile.Open(path);
        foreach (var b in pst.Nodes.EnumerateBlocks())
        {
            var data = pst.Nodes.ReadBlock(b);
            if (b.Bid.IsInternal && format == PstFormat.Ansi) data = ToAnsiInternal(data);
            s.Blocks[b.Bid.Value] = (data, false);
        }
        foreach (var n in pst.Nodes.EnumerateNodes()) s.Nodes[n.Nid.Value] = n;
        s.Rgnid = pst.Nodes.Header.Rgnid.ToArray();
        return s;
    }

    private static byte[] ToAnsiInternal(byte[] data)
    {
        using var ms = new MemoryStream();
        if (data[0] == 0x01)
        {
            ms.Write(data, 0, 8);
            for (int o = 8; o + 8 <= data.Length; o += 8) ms.Write(BitConverter.GetBytes(checked((uint)BinaryPrimitives.ReadUInt64LittleEndian(data.AsSpan(o)))));
        }
        else
        {
            int count = BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(2));
            int fields = data[1] == 0 ? 3 : 2;
            ms.Write(data, 0, 4);
            for (int i = 0; i < count * fields; i++)
                ms.Write(BitConverter.GetBytes((uint)BinaryPrimitives.ReadUInt64LittleEndian(data.AsSpan(8 + 8 * i))));
        }
        return ms.ToArray();
    }

    public void SetNode(uint nid, ulong data, ulong sub, uint parent) =>
        Nodes[nid] = new NodeEntry(new Nid(nid), new Bid(data), new Bid(sub), new Nid(parent));

    private void WriteId(Stream s, ulong id) => s.Write(L.BidSize == 4 ? BitConverter.GetBytes(checked((uint)id)) : BitConverter.GetBytes(id));

    /// <summary>An XBLOCK (level 1) or XXBLOCK (level 2) over the given IDs.</summary>
    public ulong AddList(int level, IReadOnlyList<ulong> ids, long total)
    {
        using var ms = new MemoryStream();
        ms.WriteByte(1); ms.WriteByte((byte)level);
        ms.Write(BitConverter.GetBytes(checked((ushort)ids.Count)));
        ms.Write(BitConverter.GetBytes(checked((uint)total)));
        foreach (var id in ids) WriteId(ms, id);
        if (ms.Length > L.MaxBlockDataSize) throw new InvalidOperationException("list too long");
        ulong bid = NewBid(true);
        Blocks[bid] = (ms.ToArray(), false);
        return bid;
    }

    private int IdsPerList => (L.MaxBlockDataSize - 8) / L.BidSize;

    /// <summary>A data tree over the given leaves (each with its size): one block, an XBLOCK or an XXBLOCK.</summary>
    public ulong AddTree(IReadOnlyList<(ulong Bid, int Size)> leaves)
    {
        if (leaves.Count == 1) return leaves[0].Bid;
        int per = IdsPerList;
        var lists = new List<(ulong Bid, long Total)>();
        for (int i = 0; i < leaves.Count; i += per)
        {
            var chunk = leaves.Skip(i).Take(per).ToList();
            long total = chunk.Sum(c => (long)c.Size);
            lists.Add((AddList(1, chunk.Select(c => c.Bid).ToList(), total), total));
        }
        if (lists.Count == 1) return lists[0].Bid;
        if (lists.Count > per) throw new InvalidOperationException("too much data for an XXBLOCK");
        return AddList(2, lists.Select(l => l.Bid).ToList(), lists.Sum(l => l.Total));
    }

    /// <summary>Real data blocks for the bytes, and the tree over them.</summary>
    public ulong AddData(byte[] data, int? blockSize = null, bool compress = false)
    {
        int size = blockSize ?? L.MaxBlockDataSize;
        var leaves = new List<(ulong, int)>();
        for (int i = 0; i < data.Length || i == 0; i += size)
        {
            var part = data.AsSpan(i, Math.Min(size, data.Length - i)).ToArray();
            ulong bid = NewBid(false);
            Blocks[bid] = (part, compress);
            leaves.Add((bid, part.Length));
            if (data.Length == 0) break;
        }
        return AddTree(leaves);
    }

    /// <summary>One heap page per block, as a node's heap is kept.</summary>
    public ulong AddPages(IReadOnlyList<byte[]> pages)
    {
        var leaves = new List<(ulong, int)>();
        foreach (var p in pages)
        {
            ulong bid = NewBid(false);
            Blocks[bid] = (p, false);
            leaves.Add((bid, p.Length));
        }
        return AddTree(leaves);
    }

    /// <summary>Phantom leaves that claim <paramref name="size"/> bytes each, at the place of a real block.</summary>
    public ulong AddPhantomTree(int leaves, int size)
    {
        var list = new List<(ulong, int)>();
        for (int i = 0; i < leaves; i++)
        {
            ulong bid = NewBid(false);
            Phantoms[bid] = (-1, size, size);
            list.Add((bid, size));
        }
        return AddTree(list);
    }

    /// <summary>An SLBLOCK (or an SIBLOCK over SLBLOCKs) listing subnodes.</summary>
    public ulong AddSubnodes(IReadOnlyList<(uint Nid, ulong Data, ulong Sub)> entries)
    {
        int header = L.SubnodeHeaderSize;
        int per = (L.MaxBlockDataSize - header) / L.SlEntrySize;
        var sls = new List<(uint FirstNid, ulong Bid)>();
        var sorted = entries.OrderBy(e => e.Nid).ToList();
        for (int i = 0; i < sorted.Count || i == 0; i += per)
        {
            var chunk = sorted.Skip(i).Take(per).ToList();
            using var ms = new MemoryStream();
            ms.WriteByte(2); ms.WriteByte(0); ms.Write(BitConverter.GetBytes((ushort)chunk.Count));
            if (header == 8) ms.Write(new byte[4]);
            foreach (var e in chunk) { WriteId(ms, e.Nid); WriteId(ms, e.Data); WriteId(ms, e.Sub); }
            ulong bid = NewBid(true);
            Blocks[bid] = (ms.ToArray(), false);
            sls.Add((chunk.Count > 0 ? chunk[0].Nid : 0, bid));
            if (sorted.Count == 0) break;
        }
        if (sls.Count == 1) return sls[0].Bid;
        using var si = new MemoryStream();
        si.WriteByte(2); si.WriteByte(1); si.Write(BitConverter.GetBytes((ushort)sls.Count));
        if (header == 8) si.Write(new byte[4]);
        foreach (var (nid, b) in sls) { WriteId(si, nid); WriteId(si, b); }
        ulong sib = NewBid(true);
        Blocks[sib] = (si.ToArray(), false);
        return sib;
    }

    /// <summary>A property context or table built by the library, with its spilled values, as node data + subnodes.</summary>
    public (ulong Data, ulong Sub) AddLtp(LtpContent content, IEnumerable<(uint Nid, ulong Data, ulong Sub)>? more = null)
    {
        ulong data = AddPages(content.MainBlocks);
        var subs = new List<(uint, ulong, ulong)>();
        foreach (var s in content.Subnodes) subs.Add((s.Nid.Value, AddData(s.Data!), 0UL));
        if (more != null) subs.AddRange(more);
        return (data, subs.Count == 0 ? 0 : AddSubnodes(subs));
    }

    public byte[] Write()
    {
        using var output = new MemoryStream();
        long position = 0x4800;
        var bbt = new List<(ulong Key, byte[] Entry)>();
        long anyBlock = -1;
        foreach (var (bid, (data, compress)) in Blocks)
        {
            byte[] stored = data.ToArray();
            int size = stored.Length;
            if (!new Bid(bid).IsInternal) BlockCodec.Encode(stored, Encoding, bid);
            if (compress)
            {
                if (Format != PstFormat.Unicode4K) throw new InvalidOperationException("only 4K files compress");
                using var z = new MemoryStream();
                using (var zl = new ZLibStream(z, CompressionLevel.SmallestSize, leaveOpen: true)) zl.Write(stored);
                stored = z.ToArray();
            }
            long span = L.BlockSpan(stored.Length);
            var image = new byte[span];
            stored.CopyTo(image, 0);
            var t = image.AsSpan((int)span - L.BlockTrailerSize);
            BinaryPrimitives.WriteUInt16LittleEndian(t, (ushort)stored.Length);
            BinaryPrimitives.WriteUInt16LittleEndian(t[2..], Signature.Compute((ulong)position, bid));
            uint crc = Crc.Compute(stored);
            if (Format == PstFormat.Ansi) { BinaryPrimitives.WriteUInt32LittleEndian(t[4..], (uint)bid); BinaryPrimitives.WriteUInt32LittleEndian(t[8..], crc); }
            else { BinaryPrimitives.WriteUInt32LittleEndian(t[4..], crc); BinaryPrimitives.WriteUInt64LittleEndian(t[8..], bid); }
            output.Position = position;
            output.Write(image);
            bbt.Add((bid, BlockEntry(bid, position, stored.Length, size)));
            if (anyBlock < 0) anyBlock = position;
            position += span;
        }
        foreach (var (bid, (ib, stored, size)) in Phantoms)
            bbt.Add((bid, BlockEntry(bid, ib < 0 ? anyBlock : ib, stored, size)));

        position = (position + L.PageSize - 1) / L.PageSize * L.PageSize;
        ulong pageBid = 0x8000000;
        var nbt = WriteTree(output, ref position, ref pageBid, PageType.Nbt, Nodes.Values.Select(n => ((ulong)n.Nid.Value, NodeEntry(n))).ToList());
        var bbtRoot = WriteTree(output, ref position, ref pageBid, PageType.Bbt, bbt.OrderBy(b => b.Key).ToList());
        output.Position = 0;
        output.Write(Header(position, nbt, bbtRoot, pageBid));
        output.SetLength(position);
        return output.ToArray();
    }

    private byte[] BlockEntry(ulong bid, long ib, int stored, int size)
    {
        var e = new byte[L.BbtEntrySize];
        int w = L.BidSize;
        PutId(e, 0, bid); PutId(e, w, (ulong)ib);
        BinaryPrimitives.WriteUInt16LittleEndian(e.AsSpan(2 * w), (ushort)stored);
        if (L.HasCompressedBlocks) { BinaryPrimitives.WriteUInt16LittleEndian(e.AsSpan(2 * w + 2), (ushort)size); BinaryPrimitives.WriteUInt16LittleEndian(e.AsSpan(2 * w + 4), 2); }
        else BinaryPrimitives.WriteUInt16LittleEndian(e.AsSpan(2 * w + 2), 2);
        return e;
    }

    private byte[] NodeEntry(NodeEntry n)
    {
        var e = new byte[L.NbtEntrySize];
        int w = L.BidSize;
        PutId(e, 0, n.Nid.Value); PutId(e, w, n.DataBid.Value); PutId(e, 2 * w, n.SubnodeBid.Value);
        BinaryPrimitives.WriteUInt32LittleEndian(e.AsSpan(3 * w), n.ParentNid.Value);
        return e;
    }

    private void PutId(byte[] b, int at, ulong v)
    {
        if (L.BidSize == 4) BinaryPrimitives.WriteUInt32LittleEndian(b.AsSpan(at), checked((uint)v));
        else BinaryPrimitives.WriteUInt64LittleEndian(b.AsSpan(at), v);
    }

    private (ulong Bid, long Ib) WriteTree(Stream output, ref long position, ref ulong pageBid, PageType type, List<(ulong Key, byte[] Entry)> entries)
    {
        int level = 0;
        var current = entries;
        while (true)
        {
            int entrySize = level == 0 ? (type == PageType.Nbt ? L.NbtEntrySize : L.BbtEntrySize) : L.BtEntrySize;
            int perPage = L.BtEntriesSize / entrySize;
            var parents = new List<(ulong, byte[])>();
            for (int start = 0; start == 0 || start < current.Count; start += perPage)
            {
                var chunk = current.Skip(start).Take(perPage).ToList();
                var page = new byte[L.PageSize];
                for (int i = 0; i < chunk.Count; i++) chunk[i].Entry.CopyTo(page, i * entrySize);
                int m = L.BtEntriesSize;
                if (L.WideEntryCounts)
                {
                    BinaryPrimitives.WriteUInt16LittleEndian(page.AsSpan(m), (ushort)chunk.Count);
                    BinaryPrimitives.WriteUInt16LittleEndian(page.AsSpan(m + 2), (ushort)perPage);
                    page[m + 4] = (byte)entrySize; page[m + 5] = (byte)level;
                }
                else { page[m] = (byte)chunk.Count; page[m + 1] = (byte)perPage; page[m + 2] = (byte)entrySize; page[m + 3] = (byte)level; }
                ulong bid = pageBid; pageBid += 4;
                int t = L.PageSize - L.PageTrailerSize;
                page[t] = (byte)type; page[t + 1] = (byte)type;
                BinaryPrimitives.WriteUInt16LittleEndian(page.AsSpan(t + 2), Signature.Compute((ulong)position, bid));
                if (Format == PstFormat.Ansi)
                {
                    BinaryPrimitives.WriteUInt32LittleEndian(page.AsSpan(t + 4), (uint)bid);
                    BinaryPrimitives.WriteUInt32LittleEndian(page.AsSpan(t + 8), Crc.Compute(page.AsSpan(0, t)));
                }
                else
                {
                    BinaryPrimitives.WriteUInt32LittleEndian(page.AsSpan(t + 4), Crc.Compute(page.AsSpan(0, t)));
                    BinaryPrimitives.WriteUInt64LittleEndian(page.AsSpan(t + 8), bid);
                }
                output.Position = position;
                output.Write(page);
                var parent = new byte[L.BtEntrySize];
                PutId(parent, 0, chunk.Count > 0 ? chunk[0].Key : 0); PutId(parent, L.BidSize, bid); PutId(parent, 2 * L.BidSize, (ulong)position);
                parents.Add((chunk.Count > 0 ? chunk[0].Key : 0, parent));
                position += L.PageSize;
            }
            if (parents.Count == 1) return (pageBid - 4, position - L.PageSize);
            current = parents;
            level++;
        }
    }

    private byte[] Header(long eof, (ulong Bid, long Ib) nbt, (ulong Bid, long Ib) bbt, ulong nextPageBid)
    {
        bool ansi = Format == PstFormat.Ansi;
        var h = new byte[ansi ? 512 : 564];
        BinaryPrimitives.WriteUInt32LittleEndian(h, PstConstants.Magic);
        BinaryPrimitives.WriteUInt16LittleEndian(h.AsSpan(8), PstConstants.MagicClient);
        BinaryPrimitives.WriteUInt16LittleEndian(h.AsSpan(10), (ushort)(ansi ? 14 : Format == PstFormat.Unicode4K ? 36 : 23));
        BinaryPrimitives.WriteUInt16LittleEndian(h.AsSpan(12), PstConstants.VersionClient);
        h[14] = 1; h[15] = 1;
        int w = ansi ? 4 : 8, rgnid = ansi ? 36 : 44, root = ansi ? 164 : 180;
        ulong nextB = _nextIndex << 2;
        if (ansi)
        {
            BinaryPrimitives.WriteUInt32LittleEndian(h.AsSpan(24), (uint)nextB);
            BinaryPrimitives.WriteUInt32LittleEndian(h.AsSpan(28), (uint)nextPageBid);
        }
        else
        {
            BinaryPrimitives.WriteUInt64LittleEndian(h.AsSpan(32), nextPageBid);
            BinaryPrimitives.WriteUInt64LittleEndian(h.AsSpan(516), nextB);
        }
        for (int i = 0; i < 32; i++) BinaryPrimitives.WriteUInt32LittleEndian(h.AsSpan(rgnid + 4 * i), Rgnid[i]);
        int r = root + 4;
        PutId(h, r, (ulong)eof);
        PutId(h, r + 4 * w, nbt.Bid); PutId(h, r + 5 * w, (ulong)nbt.Ib);
        PutId(h, r + 6 * w, bbt.Bid); PutId(h, r + 7 * w, (ulong)bbt.Ib);
        int sentinel = ansi ? 460 : 512;
        h[sentinel] = 0x80; h[sentinel + 1] = (byte)Encoding;
        BinaryPrimitives.WriteUInt32LittleEndian(h.AsSpan(4), Crc.Compute(h.AsSpan(8, 471)));
        if (!ansi) BinaryPrimitives.WriteUInt32LittleEndian(h.AsSpan(524), Crc.Compute(h.AsSpan(8, 516)));
        return h;
    }
}

using System.Buffers.Binary;
using OutlookPst.Foundation;
using OutlookPst.Ltp;
using OutlookPst.Ndb;

namespace OutlookPst.Tests.Support;

/// <summary>
/// Writes the node database of a file anew in the ANSI or the Unicode format and with any block encoding: every block
/// with its ID, every node with its IDs, new node and block B-trees and a new header. The heaps, tables and properties
/// inside the blocks stay as they are, so the new file must read exactly like the old one. This gives the tests ANSI
/// files and encoded files, which OutlookPst does not write, made from files whose content is known.
/// </summary>
/// <remarks>
/// Only what a reader needs is written: there are no allocation maps, and the header says so (<c>fAMapValid</c> 0).
/// Data blocks must fit the target format, which rules out files with 4 KB pages as the source. For an ANSI file the row
/// indexes of tables are written with row indexes of 2 bytes, as the format has them.
/// </remarks>
internal static class NdbRewriter
{
    public static void Rewrite(string source, string target, PstFormat format, BlockEncoding encoding)
    {
        if (format == PstFormat.Unicode4K)
            throw new NotSupportedException("Only ANSI and Unicode files are written.");
        bool ansi = format == PstFormat.Ansi;
        int idSize = ansi ? 4 : 8;
        int trailerSize = ansi ? 12 : 16;

        using var pst = PstFile.Open(source);
        if (pst.Format == PstFormat.Unicode4K)
            throw new NotSupportedException("Files with 4 KB pages have blocks too large for the other formats.");
        var tables = ansi ? AnsiTables(pst) : new TableChanges();
        using var output = File.Create(target);
        long position = 1024; // the header, then the blocks
        var blocks = new List<(ulong Bid, long Ib, int Size, ushort RefCount)>();

        foreach (var entry in pst.Nodes.EnumerateBlocks())
        {
            ulong bid = entry.Bid.Value;
            byte[] data = tables.Blocks.TryGetValue(bid, out var changed) ? changed : pst.Nodes.ReadBlock(entry);
            if (entry.Bid.IsInternal)
            {
                data = ConvertInternal(data, idSize);
                if (tables.Totals.TryGetValue(bid, out uint total))
                    BinaryPrimitives.WriteUInt32LittleEndian(data.AsSpan(4), total);
            }
            else
            {
                BlockCodec.Encode(data, encoding, bid);
            }

            long span = (data.Length + trailerSize + 63) / 64 * 64;
            var image = new byte[span];
            data.CopyTo(image, 0);
            var trailer = image.AsSpan((int)span - trailerSize);
            BinaryPrimitives.WriteUInt16LittleEndian(trailer, (ushort)data.Length);
            BinaryPrimitives.WriteUInt16LittleEndian(trailer[2..], Signature.Compute((ulong)position, bid));
            uint crc = Crc.Compute(data);
            if (ansi)
            {
                BinaryPrimitives.WriteUInt32LittleEndian(trailer[4..], checked((uint)bid));
                BinaryPrimitives.WriteUInt32LittleEndian(trailer[8..], crc);
            }
            else
            {
                BinaryPrimitives.WriteUInt32LittleEndian(trailer[4..], crc);
                BinaryPrimitives.WriteUInt64LittleEndian(trailer[8..], bid);
            }
            output.Position = position;
            output.Write(image);
            blocks.Add((bid, position, data.Length, entry.RefCount));
            position += span;
        }

        position = (position + 511) / 512 * 512;
        ulong pageBid = 0x100000;
        var nodes = pst.Nodes.EnumerateNodes().ToList();
        var nbt = WriteTree(output, ref position, ref pageBid, ansi, PageType.Nbt,
            nodes.Select(n => (Key: (ulong)n.Nid.Value, Entry: NodeEntryBytes(n, ansi))).ToList());
        var bbt = WriteTree(output, ref position, ref pageBid, ansi, PageType.Bbt,
            blocks.Select(b => (Key: b.Bid, Entry: BlockEntryBytes(b, ansi))).ToList());

        output.Position = 0;
        output.Write(Header(pst.Header, ansi, encoding, position, nbt, bbt, pageBid));
        output.SetLength(position);
    }

    // XBLOCK and XXBLOCK keep their 8-byte header; SLBLOCK and SIBLOCK lose their padding in ANSI files. All IDs
    // take the width of the target.
    private static byte[] ConvertInternal(byte[] data, int idSize)
    {
        using var result = new MemoryStream();
        if (data[0] == 0x01)
        {
            result.Write(data, 0, 8);
            for (int offset = 8; offset < data.Length; offset += 8)
                WriteId(result, BinaryPrimitives.ReadUInt64LittleEndian(data.AsSpan(offset)), idSize);
        }
        else
        {
            int count = BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(2));
            int fields = data[1] == 0 ? 3 : 2;
            result.Write(data, 0, 4);
            if (idSize == 8)
                result.Write(new byte[4]);
            for (int i = 0; i < count; i++)
            {
                for (int f = 0; f < fields; f++)
                {
                    ulong id = BinaryPrimitives.ReadUInt64LittleEndian(data.AsSpan(8 + (i * fields + f) * 8));
                    // The first field is a NID: 32 bits, whatever Outlook left in the upper half of its 8 bytes.
                    WriteId(result, f == 0 ? (uint)id : id, idSize);
                }
            }
        }
        return result.ToArray();
    }

    private static void WriteId(Stream stream, ulong id, int size)
    {
        Span<byte> bytes = stackalloc byte[8];
        BinaryPrimitives.WriteUInt64LittleEndian(bytes, id);
        if (size == 4 && id > uint.MaxValue)
            throw new NotSupportedException($"ID 0x{id:X} does not fit an ANSI file.");
        stream.Write(bytes[..size]);
    }

    private static byte[] NodeEntryBytes(NodeEntry n, bool ansi)
    {
        var e = new byte[ansi ? 16 : 32];
        if (ansi)
        {
            BinaryPrimitives.WriteUInt32LittleEndian(e, n.Nid.Value);
            BinaryPrimitives.WriteUInt32LittleEndian(e.AsSpan(4), checked((uint)n.DataBid.Value));
            BinaryPrimitives.WriteUInt32LittleEndian(e.AsSpan(8), checked((uint)n.SubnodeBid.Value));
            BinaryPrimitives.WriteUInt32LittleEndian(e.AsSpan(12), n.ParentNid.Value);
        }
        else
        {
            BinaryPrimitives.WriteUInt64LittleEndian(e, n.Nid.Value);
            BinaryPrimitives.WriteUInt64LittleEndian(e.AsSpan(8), n.DataBid.Value);
            BinaryPrimitives.WriteUInt64LittleEndian(e.AsSpan(16), n.SubnodeBid.Value);
            BinaryPrimitives.WriteUInt32LittleEndian(e.AsSpan(24), n.ParentNid.Value);
        }
        return e;
    }

    private static byte[] BlockEntryBytes((ulong Bid, long Ib, int Size, ushort RefCount) b, bool ansi)
    {
        var e = new byte[ansi ? 12 : 24];
        int w = ansi ? 4 : 8;
        WriteWidth(e, 0, b.Bid, w);
        WriteWidth(e, w, (ulong)b.Ib, w);
        BinaryPrimitives.WriteUInt16LittleEndian(e.AsSpan(2 * w), (ushort)b.Size);
        BinaryPrimitives.WriteUInt16LittleEndian(e.AsSpan(2 * w + 2), b.RefCount);
        return e;
    }

    // Leaves first, then index levels over them, until one page is left: the root.
    private static (ulong Bid, long Ib) WriteTree(Stream output, ref long position, ref ulong pageBid, bool ansi,
        PageType type, List<(ulong Key, byte[] Entry)> entries)
    {
        int entriesSize = ansi ? 496 : 488;
        int w = ansi ? 4 : 8;
        int level = 0;
        var current = entries.OrderBy(e => e.Key).ToList();
        while (true)
        {
            int entrySize = current.Count > 0 ? current[0].Entry.Length : (type == PageType.Nbt ? (ansi ? 16 : 32) : (ansi ? 12 : 24));
            int perPage = entriesSize / entrySize;
            var parents = new List<(ulong Key, byte[] Entry)>();
            for (int start = 0; start == 0 || start < current.Count; start += perPage)
            {
                var chunk = current.Skip(start).Take(perPage).ToList();
                var page = new byte[512];
                for (int i = 0; i < chunk.Count; i++)
                    chunk[i].Entry.CopyTo(page, i * entrySize);
                page[entriesSize] = (byte)chunk.Count;
                page[entriesSize + 1] = (byte)perPage;
                page[entriesSize + 2] = (byte)entrySize;
                page[entriesSize + 3] = (byte)level;

                ulong bid = pageBid;
                pageBid += 4;
                int t = ansi ? 500 : 496;
                page[t] = (byte)type;
                page[t + 1] = (byte)type;
                BinaryPrimitives.WriteUInt16LittleEndian(page.AsSpan(t + 2), Signature.Compute((ulong)position, bid));
                if (ansi)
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

                // BTENTRY of the index level above: the first key of the page and a BREF to it.
                var parent = new byte[3 * w];
                WriteWidth(parent, 0, chunk.Count > 0 ? chunk[0].Key : 0, w);
                WriteWidth(parent, w, bid, w);
                WriteWidth(parent, 2 * w, (ulong)position, w);
                parents.Add((chunk.Count > 0 ? chunk[0].Key : 0, parent));
                position += 512;
            }
            if (parents.Count == 1)
                return (pageBid - 4, position - 512);
            current = parents;
            level++;
        }
    }

    private static byte[] Header(PstHeader source, bool ansi, BlockEncoding encoding, long eof,
        (ulong Bid, long Ib) nbt, (ulong Bid, long Ib) bbt, ulong nextPageBid)
    {
        var h = new byte[ansi ? 512 : 564];
        BinaryPrimitives.WriteUInt32LittleEndian(h, PstConstants.Magic);
        BinaryPrimitives.WriteUInt16LittleEndian(h.AsSpan(8), PstConstants.MagicClient);
        BinaryPrimitives.WriteUInt16LittleEndian(h.AsSpan(10), (ushort)(ansi ? 14 : 23));
        BinaryPrimitives.WriteUInt16LittleEndian(h.AsSpan(12), PstConstants.VersionClient);
        h[14] = 1;
        h[15] = 1;
        int w = ansi ? 4 : 8;
        int rgnid = ansi ? 36 : 44;
        int root = ansi ? 164 : 180;
        if (ansi)
        {
            BinaryPrimitives.WriteUInt32LittleEndian(h.AsSpan(24), checked((uint)source.BidNextB));
            BinaryPrimitives.WriteUInt32LittleEndian(h.AsSpan(28), checked((uint)nextPageBid));
            BinaryPrimitives.WriteUInt32LittleEndian(h.AsSpan(32), source.DwUnique);
        }
        else
        {
            BinaryPrimitives.WriteUInt64LittleEndian(h.AsSpan(32), nextPageBid);
            BinaryPrimitives.WriteUInt32LittleEndian(h.AsSpan(40), source.DwUnique);
            BinaryPrimitives.WriteUInt64LittleEndian(h.AsSpan(516), source.BidNextB);
        }
        for (int i = 0; i < 32; i++)
            BinaryPrimitives.WriteUInt32LittleEndian(h.AsSpan(rgnid + 4 * i), source.Rgnid[i]);

        int r = root + 4;
        WriteWidth(h, r, (ulong)eof, w);                 // ibFileEof
        WriteWidth(h, r + 4 * w, nbt.Bid, w);            // BREFNBT, after ibAMapLast, cbAMapFree, cbPMapFree
        WriteWidth(h, r + 5 * w, (ulong)nbt.Ib, w);
        WriteWidth(h, r + 6 * w, bbt.Bid, w);            // BREFBBT
        WriteWidth(h, r + 7 * w, (ulong)bbt.Ib, w);
        // fAMapValid stays 0: there are no allocation maps.

        int sentinel = ansi ? 460 : 512;
        h[sentinel] = 0x80;
        h[sentinel + 1] = (byte)encoding;
        BinaryPrimitives.WriteUInt32LittleEndian(h.AsSpan(4), Crc.Compute(h.AsSpan(8, 471)));
        if (!ansi)
            BinaryPrimitives.WriteUInt32LittleEndian(h.AsSpan(524), Crc.Compute(h.AsSpan(8, 516)));
        return h;
    }

    private static void WriteWidth(byte[] buffer, int offset, ulong value, int width)
    {
        if (width == 4)
            BinaryPrimitives.WriteUInt32LittleEndian(buffer.AsSpan(offset), checked((uint)value));
        else
            BinaryPrimitives.WriteUInt64LittleEndian(buffer.AsSpan(offset), value);
    }

    private sealed class TableChanges
    {
        /// <summary>The new bytes of the heap blocks that change, by BID.</summary>
        public Dictionary<ulong, byte[]> Blocks { get; } = [];

        /// <summary>The new totals (lcbTotal) of the XBLOCKs over them, by BID.</summary>
        public Dictionary<ulong, uint> Totals { get; } = [];
    }

    // In an ANSI file a record of the row index of a table maps a row ID to a row index of 2 bytes, not 4 (MS-PST
    // 2.3.4.3.1). The leaves of every row index shrink, and with them their heap blocks and the data trees over them.
    private static TableChanges AnsiTables(PstFile pst)
    {
        var changes = new TableChanges();
        var seen = new HashSet<ulong>();
        void Visit(Node node, int depth)
        {
            if (node.DataBid.Value != 0 && seen.Add(node.DataBid.Value))
                ConvertTable(node, changes);
            if (node.SubnodeBid.Value != 0 && depth < 8)
            {
                foreach (var nid in node.SubnodeIds)
                    Visit(node.GetSubnode(nid), depth + 1);
            }
        }
        foreach (var entry in pst.Nodes.EnumerateNodes())
            Visit(pst.Nodes.OpenNode(entry), 0);
        return changes;
    }

    private static void ConvertTable(Node node, TableChanges changes)
    {
        var data = node.ReadData();
        if (data.BlockCount == 0)
            return;
        var first = data.ReadBlock(0);
        if (first.Length < 12 || first[2] != HeapOnNode.Signature || first[3] != TableContext.ClientSignature)
            return;

        var heap = HeapOnNode.Read(node);
        var info = heap.GetItem(heap.UserRoot).ToArray();
        var indexHeader = BinaryPrimitives.ReadUInt32LittleEndian(info.AsSpan(10));
        var index = BTreeOnHeap.Read(heap, new Hid(indexHeader));
        if (index.DataSize != 4)
            return;

        // The rows of a table are split into blocks by the rows a block holds, which is 8180 bytes in ANSI files
        // and 8176 in Unicode files. Where that gives another number of rows, the rows would have to move.
        int rowSize = BinaryPrimitives.ReadUInt16LittleEndian(info.AsSpan(8));
        uint hnidRows = BinaryPrimitives.ReadUInt32LittleEndian(info.AsSpan(14));
        if (hnidRows != 0 && (hnidRows & 0x1F) != 0 && rowSize > 0 && 8176 / rowSize != 8180 / rowSize &&
            node.GetSubnode(new Nid(hnidRows)).ReadData().BlockCount > 1)
        {
            throw new NotSupportedException($"The rows of the table of {node} ({rowSize} bytes each) would have to be split anew.");
        }

        var leaves = new List<uint>();
        void Collect(uint hid, int level)
        {
            if (hid == 0)
                return;
            if (level == 0)
            {
                leaves.Add(hid);
                return;
            }
            var item = heap.GetItem(new Hid(hid)).Span;
            for (int i = 0; i + 8 <= item.Length; i += 8)
                Collect(BinaryPrimitives.ReadUInt32LittleEndian(item[(i + 4)..]), level - 1);
        }
        Collect(index.Root.Value, index.IndexLevels);

        var blocks = Enumerable.Range(0, data.BlockCount).Select(data.ReadBlock).ToArray();
        var touched = new HashSet<int>();
        void Replace(uint hid, Func<byte[], byte[]> change)
        {
            int block = (int)(hid >> 16);
            blocks[block] = ReplaceItem(blocks[block], (int)((hid >> 5) & 0x7FF), change);
            touched.Add(block);
        }

        Replace(indexHeader, header =>
        {
            header[2] = 2; // cbEnt
            return header;
        });
        foreach (uint leaf in leaves)
        {
            Replace(leaf, records =>
            {
                var result = new byte[records.Length / 8 * 6];
                for (int r = 0; r < records.Length / 8; r++)
                {
                    records.AsSpan(r * 8, 4).CopyTo(result.AsSpan(r * 6));
                    uint rowIndex = BinaryPrimitives.ReadUInt32LittleEndian(records.AsSpan(r * 8 + 4));
                    BinaryPrimitives.WriteUInt16LittleEndian(result.AsSpan(r * 6 + 4), checked((ushort)rowIndex));
                }
                return result;
            });
        }

        foreach (int block in touched)
            changes.Blocks[data.GetBlockEntry(block).Bid.Value] = blocks[block];
        if (node.DataBid.IsInternal)
        {
            if (node.Reader.ReadBlock(node.DataBid)[1] != 1)
                throw new NotSupportedException($"The heap of {node} is too large to convert.");
            changes.Totals[node.DataBid.Value] = (uint)blocks.Sum(b => (long)b.Length);
        }
    }

    // A heap block with one of its items changed; the items after it move, the page map follows them.
    private static byte[] ReplaceItem(byte[] page, int itemIndex, Func<byte[], byte[]> change)
    {
        int ibHnpm = BinaryPrimitives.ReadUInt16LittleEndian(page);
        int cAlloc = BinaryPrimitives.ReadUInt16LittleEndian(page.AsSpan(ibHnpm));
        ushort cFree = BinaryPrimitives.ReadUInt16LittleEndian(page.AsSpan(ibHnpm + 2));
        var offsets = new int[cAlloc + 1];
        for (int i = 0; i <= cAlloc; i++)
            offsets[i] = BinaryPrimitives.ReadUInt16LittleEndian(page.AsSpan(ibHnpm + 4 + 2 * i));
        var items = new byte[cAlloc][];
        for (int i = 0; i < cAlloc; i++)
            items[i] = page[offsets[i]..offsets[i + 1]];
        items[itemIndex - 1] = change(items[itemIndex - 1]);

        using var result = new MemoryStream();
        result.Write(page, 0, offsets[0]);
        for (int i = 0; i < cAlloc; i++)
        {
            offsets[i] = (int)result.Position;
            result.Write(items[i]);
        }
        offsets[cAlloc] = (int)result.Position;
        if (result.Position % 2 != 0)
            result.WriteByte(0);
        int newIbHnpm = (int)result.Position;
        Span<byte> field = stackalloc byte[2];
        BinaryPrimitives.WriteUInt16LittleEndian(field, (ushort)cAlloc);
        result.Write(field);
        BinaryPrimitives.WriteUInt16LittleEndian(field, cFree);
        result.Write(field);
        foreach (int offset in offsets)
        {
            BinaryPrimitives.WriteUInt16LittleEndian(field, (ushort)offset);
            result.Write(field);
        }
        var bytes = result.ToArray();
        BinaryPrimitives.WriteUInt16LittleEndian(bytes, (ushort)newIbHnpm);
        return bytes;
    }
}

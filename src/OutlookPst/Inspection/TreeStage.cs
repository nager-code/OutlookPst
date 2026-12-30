using System;
using System.Buffers.Binary;
using System.Collections.Generic;
using System.Linq;
using OutlookPst.Foundation;
using OutlookPst.Ndb;

namespace OutlookPst.Inspection;

/// <summary>Walks the node and the block B-tree page by page, and collects the nodes and blocks they list.</summary>
internal sealed class TreeStage(InspectionContext context, SpaceStage space) : InspectionStage(context)
{
    private const int MaxTreeDepth = NdbReader.MaxTreeDepth;

    private readonly SpaceStage _space = space;
    private ulong _highestPageId;

    public void Read()
    {
        var h = Reader.Header;

        var (nodePages, nodeDepth, nodesInOrder) = WalkTree(h.BrefNbt, PageType.Nbt, (page, offset) =>
            Nodes.Add(Reader.ParseNodeEntry(page.AsSpan(offset))));
        Storage.NodeTreePages = nodePages;
        Storage.NodeTreeDepth = nodeDepth;
        if (!nodesInOrder) Nodes.Sort((a, b) => a.Nid.Value.CompareTo(b.Nid.Value));

        var (blockPages, blockDepth, blocksInOrder) = WalkTree(h.BrefBbt, PageType.Bbt, (page, offset) =>
        {
            try
            {
                Blocks.Add(Reader.ParseBlockEntry(page.AsSpan(offset)));
            }
            catch (PstFormatException ex)
            {
                Add("block-outside-file", PstFindingSeverity.Error, PstFindingArea.Structure, $"{Sentence(ex.Message)}");
            }
        });
        Storage.BlockTreePages = blockPages;
        Storage.BlockTreeDepth = blockDepth;
        if (!blocksInOrder) Blocks.Sort((a, b) => Key(a.Bid).CompareTo(Key(b.Bid)));
        Storage.HighestPageId = _highestPageId;

        Storage.NodeCount = Nodes.Count;
        Storage.NodesByType = Nodes.GroupBy(n => n.Nid.Type).ToDictionary(g => g.Key, g => g.Count());
    }

    // Walks a B-tree from its root, checks every page and hands every leaf entry on. A page that cannot be used is
    // noted and left out with all below it.
    private (int Pages, int Depth, bool InOrder) WalkTree(Bref root, PageType type, Action<byte[], int> leaf)
    {
        int pages = 0, depth = 0;
        bool inOrder = true, anyLeaf = false;
        ulong lastLeafKey = 0;
        var visited = new HashSet<ulong>();
        var pending = new Stack<PageReference>();
        pending.Push(new PageReference(root, -1, 0));
        var page = new byte[Layout.PageSize];
        while (pending.Count > 0)
        {
            Cancel();
            var reference = pending.Pop();
            if (!TryReadPage(reference.Bref, type, visited, page)) continue;
            ulong bid = CheckTrailer(reference.Bref, type, page);
            if (ReadEntries(reference, type, page) is not { } entries) continue;

            pages++;
            depth = Math.Max(depth, entries.Level + 1);
            if (bid > _highestPageId) _highestPageId = bid;
            long ib = (long)reference.Bref.Ib;
            _space.Mark(ib, Layout.PageSize, $"The page of the {NameOf(type)} B-tree at 0x{ib:X}");
            CheckOrder(reference, type, page, entries);

            if (entries.Level == 0)
            {
                for (int i = 0; i < entries.Count; i++)
                {
                    ulong key = KeyAt(page, i * entries.Size, type);
                    if (anyLeaf && key <= lastLeafKey) inOrder = false;
                    anyLeaf = true;
                    lastLeafKey = key;
                    leaf(page, i * entries.Size);
                }
            }
            else
            {
                // Pushed in reverse, so the children come off the stack in the order of their keys.
                for (int i = entries.Count - 1; i >= 0; i--)
                    pending.Push(new PageReference(Layout.ReadBref(page.AsSpan(i * entries.Size + Layout.BidSize)), entries.Level - 1,
                        KeyAt(page, i * entries.Size, type)));
            }
        }

        return (pages, depth, inOrder);
    }

    // A reference to a page: where it lies, and the level and the first key the page above gives it (-1 and 0 for the
    // root, of which nothing is said).
    private readonly record struct PageReference(Bref Bref, int Level, ulong Key);

    // How the entries of a page are laid out.
    private readonly record struct PageEntries(int Count, int Size, int Level);

    private static string NameOf(PageType type) => type == PageType.Nbt ? "node" : "block";

    // False when there is no page of the tree at that place, or it was there before.
    private bool TryReadPage(Bref bref, PageType type, HashSet<ulong> visited, byte[] page)
    {
        string tree = NameOf(type);
        if (bref.Ib > (ulong)Math.Max(0, FileLength - Layout.PageSize))
        {
            Add("page-outside-file", PstFindingSeverity.Error, PstFindingArea.Structure,
                $"A page of the {tree} B-tree is said to lie at 0x{bref.Ib:X}, beyond the end of the file.");
            return false;
        }

        long ib = (long)bref.Ib;
        if (!visited.Add(bref.Ib))
        {
            Add("tree-page-twice", PstFindingSeverity.Error, PstFindingArea.Structure,
                $"The {tree} B-tree reaches the page at 0x{ib:X} twice.", ib);
            return false;
        }

        Reader.ReadRaw(ib, page);
        int trailer = Layout.PageSize - Layout.PageTrailerSize;
        if (page[trailer] != (byte)type || page[trailer + 1] != (byte)type)
        {
            Add("page-type", PstFindingSeverity.Error, PstFindingArea.Structure,
                $"Where a page of the {tree} B-tree belongs lies a page of type 0x{page[trailer]:X2}.", ib);
            return false;
        }
        return true;
    }

    // Checks the ID, the signature and the checksum of a page (MS-PST 2.2.2.7.1). Returns the ID the page gives itself.
    private ulong CheckTrailer(Bref bref, PageType type, byte[] page)
    {
        string tree = NameOf(type);
        long ib = (long)bref.Ib;
        int trailer = Layout.PageSize - Layout.PageTrailerSize;
        ushort signature = BinaryPrimitives.ReadUInt16LittleEndian(page.AsSpan(trailer + 2));
        uint crc;
        ulong bid;
        if (Layout.Format == PstFormat.Ansi)
        {
            bid = BinaryPrimitives.ReadUInt32LittleEndian(page.AsSpan(trailer + 4));
            crc = BinaryPrimitives.ReadUInt32LittleEndian(page.AsSpan(trailer + 8));
        }
        else
        {
            crc = BinaryPrimitives.ReadUInt32LittleEndian(page.AsSpan(trailer + 4));
            bid = BinaryPrimitives.ReadUInt64LittleEndian(page.AsSpan(trailer + 8));
        }

        if (bid != bref.Bid.Value)
            Add("page-id", PstFindingSeverity.Error, PstFindingArea.Structure,
                $"The page of the {tree} B-tree at 0x{ib:X} says it is page 0x{bid:X}; the tree refers to it as 0x{bref.Bid.Value:X}.", ib);
        if (signature != Signature.Compute(bref.Ib, bid))
            Add("page-signature", PstFindingSeverity.Error, PstFindingArea.Structure,
                $"The signature of the page of the {tree} B-tree at 0x{ib:X} does not fit its place and ID.", ib);
        bool crcMatches = Crc.Compute(page.AsSpan(0, trailer)) == crc ||
            (Layout.Format == PstFormat.Ansi && Crc.Compute(page.AsSpan(0, Layout.BtEntriesSize)) == crc);
        if (!crcMatches)
            Add("page-checksum", PstFindingSeverity.Error, PstFindingArea.Structure,
                $"The page of the {tree} B-tree at 0x{ib:X} does not match its checksum.", ib);
        return bid;
    }

    // What a page says of its entries; null when no page of the tree can be so.
    private PageEntries? ReadEntries(PageReference reference, PageType type, byte[] page)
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
        if (entrySize >= minSize && (long)count * entrySize <= Layout.BtEntriesSize && level <= MaxTreeDepth
            && (reference.Level < 0 || level == reference.Level))
            return new PageEntries(count, entrySize, level);

        long ib = (long)reference.Bref.Ib;
        Add("tree-layout", PstFindingSeverity.Error, PstFindingArea.Structure,
            $"The page of the {NameOf(type)} B-tree at 0x{ib:X} claims {count} entries of {entrySize} bytes on level {level}{(reference.Level >= 0 ? Invariant($", where level {reference.Level} belongs.") : ".")}", ib);
        return null;
    }

    private void CheckOrder(PageReference reference, PageType type, byte[] page, PageEntries entries)
    {
        ulong previous = 0;
        bool inOrder = true;
        for (int i = 0; i < entries.Count; i++)
        {
            ulong key = KeyAt(page, i * entries.Size, type);
            if ((i > 0 && key <= previous) || (i == 0 && reference.Level >= 0 && key < reference.Key)) inOrder = false;
            previous = key;
        }
        long ib = (long)reference.Bref.Ib;
        if (!inOrder)
            Add("tree-order", PstFindingSeverity.Error, PstFindingArea.Structure,
                $"The keys of the page of the {NameOf(type)} B-tree at 0x{ib:X} are not in order.", ib);
    }

    private ulong KeyAt(byte[] page, int offset, PageType type)
    {
        ulong raw = Layout.ReadId(page.AsSpan(offset));
        return type == PageType.Nbt ? (uint)raw : raw & ~Bid.ReservedMask;
    }

    private static string Sentence(string message) => message.EndsWith('.') ? message : message + ".";
}

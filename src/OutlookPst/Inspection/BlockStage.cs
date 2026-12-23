using System;
using System.Buffers.Binary;
using System.Collections.Generic;
using OutlookPst.Foundation;
using OutlookPst.Ndb;

namespace OutlookPst.Inspection;

/// <summary>
/// Looks at every block: its place, size, ID, signature and checksum, and, for the blocks that list blocks, every
/// reference. The references are counted and compared with the count each block keeps.
/// </summary>
internal sealed class BlockStage(InspectionContext context, SpaceStage space) : InspectionStage(context)
{
    private readonly SpaceStage _space = space;
    private int[] _references = [];

    // Which lists of subnodes each list of subnodes leads to: the lists of the subnodes it lists (SLBLOCK), or the
    // lists it is made of (SIBLOCK).
    private readonly Dictionary<ulong, List<ulong>> _subnodeLists = [];

    public void Read()
    {
        var storage = Storage;
        _references = new int[Blocks.Count];
        int trailerSize = Layout.BlockTrailerSize;
        var buffer = new byte[Layout.BlockSpan(Layout.MaxBlockDataSize)];
        ulong highest = 0;

        for (int i = 0; i < Blocks.Count; i++)
        {
            if ((i & 0xFF) == 0) Cancel();
            var entry = Blocks[i];
            ulong key = Key(entry.Bid);
            if (key > highest) highest = key;
            storage.BlockCount++;
            if (entry.Bid.IsInternal) storage.InternalBlockCount++;
            else storage.DataBlockCount++;
            if (entry.IsCompressed) storage.CompressedBlockCount++;
            storage.StoredBytes += entry.StoredSize;
            storage.DataBytes += entry.Size;

            if (entry.StoredSize <= 0 || entry.StoredSize > Layout.MaxBlockDataSize || entry.Size > Layout.MaxBlockDataSize ||
                (entry.IsCompressed && !Layout.HasCompressedBlocks))
            {
                Add("block-size", PstFindingSeverity.Error, PstFindingArea.Structure,
                    $"Block 0x{key:X} is said to hold {entry.StoredSize} bytes ({entry.Size} unpacked), which no block can.", entry.Offset);
                continue;
            }

            int span = (int)Layout.BlockSpan(entry.StoredSize);
            if (entry.Offset < 0 || entry.Offset % Layout.BlockAlignment != 0 || entry.Offset > FileLength - span)
            {
                Add("block-outside-file", PstFindingSeverity.Error, PstFindingArea.Structure,
                    $"Block 0x{key:X} is said to lie at 0x{entry.Offset:X}, which is beyond the end of the file or off the grid of the format.");
                continue;
            }

            _space.Mark(entry.Offset, span, $"Block 0x{key:X}");
            bool intact = true;
            if (Options.CheckBlocks)
            {
                Reader.ReadRaw(entry.Offset, buffer.AsSpan(0, span));
                intact = CheckBlock(entry, key, buffer.AsSpan(0, entry.StoredSize), buffer.AsSpan(span - trailerSize, trailerSize));
                storage.BlocksChecked++;
            }

            if (!entry.Bid.IsInternal) continue;
            try
            {
                // A list of blocks is stored as it is, unless the file compresses its blocks.
                byte[] list = Options.CheckBlocks && !entry.IsCompressed && intact
                    ? buffer.AsSpan(0, entry.StoredSize).ToArray()
                    : Reader.ReadBlock(entry);
                ReadList(list, key, entry.Offset);
            }
            catch (PstFormatException ex)
            {
                Add("block-list", PstFindingSeverity.Error, PstFindingArea.Structure,
                    $"The list of blocks in block 0x{key:X} cannot be read: {ex.Message}", entry.Offset);
            }
        }

        storage.HighestBlockId = highest;
        foreach (var node in Nodes)
        {
            Refer(node.DataBid.Value, node.Nid, 0);
            Refer(node.SubnodeBid.Value, node.Nid, 0);
        }

        FindSubnodeLoops();
        CompareReferences();
    }

    // The references found against the count each block keeps, which is one more.
    private void CompareReferences()
    {
        for (int i = 0; i < Blocks.Count; i++)
        {
            var entry = Blocks[i];
            int references = _references[i];
            if (references == 0)
            {
                Storage.UnreferencedBlockCount++;
                Storage.UnreferencedBlockBytes += entry.StoredSize;
                Add("block-unreferenced", PstFindingSeverity.Notice, PstFindingArea.Structure,
                    $"Nothing refers to block 0x{Key(entry.Bid):X} ({entry.StoredSize:N0} bytes).", entry.Offset);
            }
            else if (entry.RefCount != references + 1)
            {
                Add("block-reference-count", PstFindingSeverity.Warning, PstFindingArea.Structure,
                    $"Block 0x{Key(entry.Bid):X} counts {entry.RefCount - 1} references; {references} refer to it.", entry.Offset);
            }
        }
    }

    // BLOCKTRAILER (MS-PST 2.2.2.8.1): cb, wSig, then dwCRC and bid (Unicode) or bid and dwCRC (ANSI).
    private bool CheckBlock(BlockEntry entry, ulong key, ReadOnlySpan<byte> stored, ReadOnlySpan<byte> trailer)
    {
        int cb = BinaryPrimitives.ReadUInt16LittleEndian(trailer);
        ushort signature = BinaryPrimitives.ReadUInt16LittleEndian(trailer[2..]);
        uint crc;
        ulong bid;
        if (Layout.Format == PstFormat.Ansi)
        {
            bid = BinaryPrimitives.ReadUInt32LittleEndian(trailer[4..]);
            crc = BinaryPrimitives.ReadUInt32LittleEndian(trailer[8..]);
        }
        else
        {
            crc = BinaryPrimitives.ReadUInt32LittleEndian(trailer[4..]);
            bid = BinaryPrimitives.ReadUInt64LittleEndian(trailer[8..]);
        }

        bool intact = true;
        if ((bid & ~Bid.ReservedMask) != key)
        {
            Add("block-id", PstFindingSeverity.Error, PstFindingArea.Structure,
                $"Where block 0x{key:X} belongs lies a block that says it is 0x{bid:X}.", entry.Offset);
            intact = false;
        }
        else if (cb != entry.StoredSize)
        {
            Add("block-size", PstFindingSeverity.Error, PstFindingArea.Structure,
                $"Block 0x{key:X} says it holds {cb} bytes; the block B-tree says {entry.StoredSize}.", entry.Offset);
            intact = false;
        }

        if (signature != Signature.Compute((ulong)entry.Offset, bid))
        {
            Add("block-signature", PstFindingSeverity.Error, PstFindingArea.Structure,
                $"The signature of block 0x{key:X} does not fit its place and ID.", entry.Offset);
            intact = false;
        }

        if (Crc.Compute(stored) != crc)
        {
            Add("block-checksum", PstFindingSeverity.Error, PstFindingArea.Structure,
                $"Block 0x{key:X} ({entry.StoredSize:N0} bytes) does not match its checksum.", entry.Offset);
            intact = false;
        }

        return intact;
    }

    // XBLOCK and XXBLOCK list the blocks of a node's data, SLBLOCK and SIBLOCK those of its subnodes
    // (MS-PST 2.2.2.8.3.2, 2.2.2.8.3.3).
    private void ReadList(byte[] data, ulong from, long offset)
    {
        int w = Layout.BidSize;
        if (data.Length < 8)
        {
            Add("block-list", PstFindingSeverity.Error, PstFindingArea.Structure, $"Block 0x{from:X} is too short for a list of blocks.", offset);
            return;
        }

        int count = BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(2));
        int start, size;
        switch (data[0], data[1])
        {
            case (0x01, 1 or 2):
                start = 8;
                size = w;
                break;
            case (0x02, 0):
                start = Layout.SubnodeHeaderSize;
                size = Layout.SlEntrySize;
                break;
            case (0x02, 1):
                start = Layout.SubnodeHeaderSize;
                size = Layout.SiEntrySize;
                break;
            default:
                Add("block-list", PstFindingSeverity.Error, PstFindingArea.Structure,
                    $"Block 0x{from:X} is marked as a list of blocks, and is of the unknown kind {data[0]}/{data[1]}.", offset);
                return;
        }

        if (start + (long)count * size > data.Length)
        {
            Add("block-list", PstFindingSeverity.Error, PstFindingArea.Structure,
                $"Block 0x{from:X} claims to list {count} entries, more than it has room for.", offset);
            return;
        }

        for (int i = 0; i < count; i++)
        {
            var entry = data.AsSpan(start + i * size);
            if (data[0] == 0x01)
            {
                Refer(Layout.ReadId(entry), null, from);
            }
            else
            {
                ulong id = Layout.ReadId(entry[w..]);
                Refer(id, null, from);
                if (data[1] == 0)
                {
                    id = Layout.ReadId(entry[(2 * w)..]);
                    Refer(id, null, from);
                }

                if ((id & Bid.InternalMask) != 0) LeadsTo(from, id & ~Bid.ReservedMask);
            }
        }
    }

    private void LeadsTo(ulong list, ulong next)
    {
        if (!_subnodeLists.TryGetValue(list, out var lists)) _subnodeLists[list] = lists = [];
        lists.Add(next);
    }

    // A list of subnodes that leads back to itself holds a message attached, through its attachments, to itself: a
    // reader that follows the attachments never comes to an end. Each such loop is found once, where it closes.
    private void FindSubnodeLoops()
    {
        var state = new Dictionary<ulong, bool>(); // false: on the path being followed; true: done
        var path = new Stack<(ulong List, int Next)>();
        foreach (ulong root in _subnodeLists.Keys)
        {
            if (state.ContainsKey(root)) continue;
            state[root] = false;
            path.Push((root, 0));
            while (path.Count > 0)
            {
                var (list, next) = path.Pop();
                var lists = _subnodeLists.GetValueOrDefault(list);
                if (lists is null || next >= lists.Count)
                {
                    state[list] = true;
                    continue;
                }

                path.Push((list, next + 1));
                ulong to = lists[next];
                if (!state.TryGetValue(to, out bool done))
                {
                    state[to] = false;
                    path.Push((to, 0));
                }
                else if (!done)
                {
                    Add("subnode-loop", PstFindingSeverity.Error, PstFindingArea.Structure,
                        $"The list of subnodes in block 0x{list:X} leads back to block 0x{to:X}, which leads to it: a message is attached to itself.");
                }
            }
        }
    }

    private void Refer(ulong bid, Nid? fromNode, ulong fromBlock)
    {
        if (bid == 0) return;
        int index = FindBlock(bid & ~Bid.ReservedMask);
        if (index >= 0)
        {
            _references[index]++;
            return;
        }

        string from = fromNode is { } nid ? $"Node 0x{nid.Value:X}" : $"Block 0x{fromBlock:X}";
        Add("block-missing", PstFindingSeverity.Error, PstFindingArea.Structure,
            $"{from} refers to block 0x{bid:X}, which the block B-tree does not list.");
    }

    private int FindBlock(ulong key)
    {
        int lo = 0, hi = Blocks.Count - 1;
        while (lo <= hi)
        {
            int mid = (lo + hi) >>> 1;
            ulong k = Key(Blocks[mid].Bid);
            if (k == key) return mid;
            if (k < key) lo = mid + 1;
            else hi = mid - 1;
        }
        return -1;
    }
}

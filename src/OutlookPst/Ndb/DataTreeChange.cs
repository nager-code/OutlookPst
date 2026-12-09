using System;
using System.Buffers.Binary;
using System.Collections.Generic;
using OutlookPst.Foundation;

namespace OutlookPst.Ndb;

/// <summary>
/// Changes the data of a node or subnode of a file that is changed in place, block by block: blocks get new
/// content, and blocks are added at the end. Only the blocks that change and the lists above them
/// (XBLOCK, XXBLOCK, MS-PST 2.2.2.8.3.2) are written anew; every other block stays where it is and is referred to
/// once more. Nothing is written before <see cref="Write"/>.
/// </summary>
internal sealed class DataTreeChange
{
    private const int MaxPerList = (PstConstants.MaxBlockDataSize - 8) / 8; // 1021

    // The blocks one XBLOCK lists; a node of one block has one group without a list.
    private sealed class Group
    {
        public Bid List;
        public readonly List<ulong> Blocks = new List<ulong>();
        public long Total;
        public bool Changed;
    }

    private readonly NdbReader _reader;
    private readonly Bid _root;
    private readonly List<Group> _groups = new List<Group>();
    private readonly Dictionary<int, byte[]> _data = new Dictionary<int, byte[]>(); // the new content of a block
    private readonly Dictionary<int, int> _sizes = new Dictionary<int, int>();      // the size of a block of the file
    private int _count;

    /// <summary>Reads the lists of the data that <paramref name="root"/> names; the data blocks are not read.</summary>
    public DataTreeChange(NdbReader reader, Bid root)
    {
        _reader = reader ?? throw new ArgumentNullException(nameof(reader));
        _root = root;
        var top = reader.FindBlock(root);
        if (!top.Bid.IsInternal)
        {
            var only = new Group { Total = top.Size };
            only.Blocks.Add(root.Value);
            _groups.Add(only);
            _sizes[0] = top.Size;
        }
        else
        {
            var (level, total, ids) = reader.ReadDataList(top);
            if (level == 1)
            {
                _groups.Add(GroupOf(top.Bid, total, ids));
            }
            else
            {
                long named = 0;
                foreach (ulong id in ids)
                {
                    var child = reader.FindBlock(new Bid(id));
                    if (!child.Bid.IsInternal)
                        throw new PstFormatException($"The file is damaged: the list of lists {top.Bid} names a data block", top.Offset);
                    var (childLevel, childTotal, childIds) = reader.ReadDataList(child);
                    if (childLevel != 1)
                        throw new PstFormatException($"The file is damaged: the list of lists {top.Bid} names a list of lists", top.Offset);
                    _groups.Add(GroupOf(child.Bid, childTotal, childIds));
                    named += childTotal;
                }
                if (named != total)
                    throw new PstFormatException($"The file is damaged: the lists under {top.Bid} do not name the data it says", top.Offset);
            }
        }
        foreach (var group in _groups) _count += group.Blocks.Count;
    }

    private static Group GroupOf(Bid list, long total, ulong[] ids)
    {
        var group = new Group { List = list, Total = total };
        group.Blocks.AddRange(ids);
        return group;
    }

    /// <summary>The number of blocks, those added included.</summary>
    public int BlockCount => _count;

    /// <summary>True when a block was given new content or one was added.</summary>
    public bool Changed => _data.Count > 0;

    /// <summary>The size of a block as it is now.</summary>
    public int SizeOf(int index)
    {
        if (_data.TryGetValue(index, out var data)) return data.Length;
        if (_sizes.TryGetValue(index, out int size)) return size;
        var (group, at) = Locate(index);
        size = _reader.FindBlock(new Bid(group.Blocks[at])).Size;
        _sizes[index] = size;
        return size;
    }

    /// <summary>Reads a block as it is now. The array of a block that was given new content is the one given.</summary>
    public byte[] Read(int index)
    {
        if (_data.TryGetValue(index, out var data)) return data;
        var (group, at) = Locate(index);
        var entry = _reader.FindBlock(new Bid(group.Blocks[at]));
        if (entry.Bid.IsInternal)
            throw new PstFormatException($"The file is damaged: a list of data blocks names the list {entry.Bid} as data", entry.Offset);
        _sizes[index] = entry.Size;
        return _reader.ReadBlock(entry);
    }

    /// <summary>Gives a block new content.</summary>
    public void Replace(int index, byte[] data)
    {
        Check(data);
        var (group, _) = Locate(index);
        group.Total += data.Length - SizeOf(index);
        group.Changed = true;
        _data[index] = data;
    }

    /// <summary>Adds a block at the end.</summary>
    public void Append(byte[] data)
    {
        Check(data);
        var group = _groups[_groups.Count - 1];
        if (group.Blocks.Count >= MaxPerList)
        {
            if (_groups.Count >= MaxPerList)
                throw new NotSupportedException("The data needs more blocks than a list of lists can name.");
            group = new Group();
            _groups.Add(group);
        }
        group.Blocks.Add(0);
        group.Total += data.Length;
        group.Changed = true;
        _data[_count++] = data;
    }

    private static void Check(byte[] data)
    {
        if (data == null) throw new ArgumentNullException(nameof(data));
        if (data.Length == 0 || data.Length > PstConstants.MaxBlockDataSize)
            throw new ArgumentException($"A block holds 1 to {PstConstants.MaxBlockDataSize} bytes.", nameof(data));
    }

    private (Group Group, int At) Locate(int index)
    {
        if ((uint)index >= (uint)_count) throw new ArgumentOutOfRangeException(nameof(index));
        foreach (var group in _groups)
        {
            if (index < group.Blocks.Count) return (group, index);
            index -= group.Blocks.Count;
        }
        throw new InvalidOperationException("The blocks do not add up.");
    }

    /// <summary>
    /// Writes the blocks that changed and the lists above them, and returns what names the data now. The blocks
    /// and lists that stay are referred to once more, so they outlive the lists of the file that named them, which
    /// lose their reference when the node gets its new data. Without a change, the data the file has is returned
    /// and nothing is referred to.
    /// </summary>
    public Bid Write(NdbUpdater updater)
    {
        if (updater == null) throw new ArgumentNullException(nameof(updater));
        if (!Changed) return _root;

        long total = 0;
        foreach (var group in _groups) total += group.Total;
        if (total > uint.MaxValue)
            throw new NotSupportedException("The data is larger than a list of data blocks can say.");

        var lists = new List<Bid>(_groups.Count);
        int index = 0;
        foreach (var group in _groups)
        {
            if (!group.Changed)
            {
                index += group.Blocks.Count;
                updater.AddReference(group.List);
                lists.Add(group.List);
                continue;
            }
            var blocks = new List<Bid>(group.Blocks.Count);
            for (int i = 0; i < group.Blocks.Count; i++, index++)
            {
                if (_data.TryGetValue(index, out var data))
                {
                    blocks.Add(updater.AddBlock(data));
                }
                else
                {
                    var kept = new Bid(group.Blocks[i]);
                    updater.AddReference(kept);
                    blocks.Add(kept);
                }
            }
            lists.Add(_count == 1
                ? blocks[0]
                : updater.AddBlock(DataTreeBuilder.BuildXBlock(blocks, (uint)group.Total, level: 1), isInternal: true));
        }
        return lists.Count == 1
            ? lists[0]
            : updater.AddBlock(DataTreeBuilder.BuildXBlock(lists, (uint)total, level: 2), isInternal: true);
    }
}

/// <summary>Changes the list of the subnodes of a node of a file that is changed in place.</summary>
internal static class SubnodeListChange
{
    private const int HeaderSize = 8;
    private const int LeafEntrySize = 24;
    private const int IndexEntrySize = 16;

    /// <summary>
    /// Writes the list of subnodes <paramref name="list"/> names anew with other data for the subnode
    /// <paramref name="nid"/>, and returns what names the list now. Only the SLBLOCK with the subnode and, when
    /// there is one, the SIBLOCK above it are written; what the other entries name is referred to once more.
    /// </summary>
    public static Bid ReplaceData(NdbReader reader, NdbUpdater updater, Bid list, Nid nid, Bid data)
    {
        var top = reader.FindBlock(list);
        byte[] block = ReadList(reader, top);
        if (block[1] == 0)
            return WriteLeaf(updater, block, top, nid, data);

        // An SIBLOCK: its entries give the first subnode of each SLBLOCK, in their order.
        int count = Count(block, IndexEntrySize, top);
        int found = -1;
        var entries = new List<SiEntry>(count);
        for (int i = 0; i < count; i++)
        {
            var e = block.AsSpan(HeaderSize + i * IndexEntrySize);
            var entry = new SiEntry(new Nid((uint)BinaryPrimitives.ReadUInt64LittleEndian(e)), new Bid(BinaryPrimitives.ReadUInt64LittleEndian(e.Slice(8))));
            if (entry.Nid.Value <= nid.Value) found = i;
            entries.Add(entry);
        }
        if (found < 0)
            throw new PstFormatException($"The file is damaged: the list of subnodes {top.Bid} has no subnode {nid}", top.Offset);
        var leaf = reader.FindBlock(entries[found].Bid);
        byte[] leafBlock = ReadList(reader, leaf);
        if (leafBlock[1] != 0)
            throw new PstFormatException($"The file is damaged: the list of subnodes {top.Bid} has more than two levels", top.Offset);
        Bid written = WriteLeaf(updater, leafBlock, leaf, nid, data);
        for (int i = 0; i < count; i++)
        {
            if (i == found) entries[i] = new SiEntry(entries[i].Nid, written);
            else updater.AddReference(entries[i].Bid);
        }
        return updater.AddBlock(SubnodeBlockBuilder.BuildSiBlock(entries), isInternal: true);
    }

    private static Bid WriteLeaf(NdbUpdater updater, byte[] block, BlockEntry from, Nid nid, Bid data)
    {
        int count = Count(block, LeafEntrySize, from);
        bool found = false;
        var entries = new List<SlEntry>(count);
        for (int i = 0; i < count; i++)
        {
            var e = block.AsSpan(HeaderSize + i * LeafEntrySize);
            var entry = new SlEntry(new Nid((uint)BinaryPrimitives.ReadUInt64LittleEndian(e)),
                new Bid(BinaryPrimitives.ReadUInt64LittleEndian(e.Slice(8))), new Bid(BinaryPrimitives.ReadUInt64LittleEndian(e.Slice(16))));
            if (entry.Nid == nid && !found)
            {
                found = true;
                // The data it had loses its reference with the list of the file.
                if (entry.BidData == data) updater.AddReference(data);
                entry = new SlEntry(nid, data, entry.BidSub);
            }
            else
            {
                updater.AddReference(entry.BidData);
            }
            updater.AddReference(entry.BidSub);
            entries.Add(entry);
        }
        if (!found)
            throw new PstFormatException($"The file is damaged: the list of subnodes {from.Bid} has no subnode {nid}", from.Offset);
        return updater.AddBlock(SubnodeBlockBuilder.BuildSlBlock(entries), isInternal: true);
    }

    private static byte[] ReadList(NdbReader reader, BlockEntry entry)
    {
        if (!entry.Bid.IsInternal)
            throw new PstFormatException($"The file is damaged: block {entry.Bid} is named as a list of subnodes but holds data", entry.Offset);
        byte[] block = reader.ReadBlock(entry);
        if (block.Length < HeaderSize || block[0] != 0x02 || block[1] > 1)
            throw new PstFormatException($"The file is damaged: block {entry.Bid} is not a list of subnodes", entry.Offset);
        return block;
    }

    private static int Count(byte[] block, int entrySize, BlockEntry from)
    {
        int count = BinaryPrimitives.ReadUInt16LittleEndian(block.AsSpan(2));
        if (count == 0 || HeaderSize + count * entrySize > block.Length)
            throw new PstFormatException($"The file is damaged: the list of subnodes {from.Bid} has {count} entries", from.Offset);
        return count;
    }
}

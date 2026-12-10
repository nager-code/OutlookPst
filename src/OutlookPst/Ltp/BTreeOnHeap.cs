using System;
using System.Buffers.Binary;
using System.Collections.Generic;
using OutlookPst.Foundation;

namespace OutlookPst.Ltp;

/// <summary>A record of a <see cref="BTreeOnHeap"/>: its key and its data.</summary>
internal readonly struct BthRecord
{
    internal BthRecord(ReadOnlyMemory<byte> key, ReadOnlyMemory<byte> data)
    {
        Key = key;
        Data = data;
    }

    /// <summary>The key, a little-endian number of <see cref="BTreeOnHeap.KeySize"/> bytes.</summary>
    public ReadOnlyMemory<byte> Key { get; }

    /// <summary>The data of <see cref="BTreeOnHeap.DataSize"/> bytes.</summary>
    public ReadOnlyMemory<byte> Data { get; }
}

/// <summary>
/// Reads a B-tree on a heap (BTH, MS-PST 2.3.2): records of fixed size sorted by a key, in heap items, with index
/// levels above them when they need more than one item. Property contexts keep their properties in one, table
/// contexts the index of their rows.
/// </summary>
internal sealed class BTreeOnHeap
{
    /// <summary>The type of a BTH header (<c>bType</c>).</summary>
    public const byte HeaderType = 0xB5;

    // The format puts no limit on the index levels; heaps are small enough that real trees have one or two.
    private const int MaxIndexLevels = 8;

    private readonly HeapOnNode _heap;

    private BTreeOnHeap(HeapOnNode heap, int keySize, int dataSize, int indexLevels, Hid root)
    {
        _heap = heap;
        KeySize = keySize;
        DataSize = dataSize;
        IndexLevels = indexLevels;
        Root = root;
    }

    /// <summary>The size of a key in bytes: 2, 4, 8 or 16.</summary>
    public int KeySize { get; }

    /// <summary>The size of the data of a record in bytes.</summary>
    public int DataSize { get; }

    /// <summary>The number of index levels above the records.</summary>
    public int IndexLevels { get; }

    /// <summary>The heap item at the top of the tree; null when the tree is empty.</summary>
    public Hid Root { get; }

    /// <summary>Reads the BTHHEADER at <paramref name="header"/> in <paramref name="heap"/>.</summary>
    public static BTreeOnHeap Read(HeapOnNode heap, Hid header)
    {
        if (heap == null) throw new ArgumentNullException(nameof(heap));
        var item = heap.GetItem(header).Span;
        if (item.Length < 8 || item[0] != HeaderType)
            throw new PstFormatException("The file is damaged: a heap item named as the header of a B-tree is not one.");
        int keySize = item[1];
        int dataSize = item[2];
        int levels = item[3];
        if (keySize is not (2 or 4 or 8 or 16) || dataSize is < 1 or > 32 || levels > MaxIndexLevels)
            throw new PstFormatException($"The file is damaged: a B-tree on a heap has keys of {keySize}, data of {dataSize} bytes and {levels} levels.");
        return new BTreeOnHeap(heap, keySize, dataSize, levels, new Hid(BinaryPrimitives.ReadUInt32LittleEndian(item.Slice(4))));
    }

    /// <summary>Reads all records in the order of their keys.</summary>
    public List<BthRecord> ReadAll()
    {
        var records = new List<BthRecord>();
        if (Root.IsNull)
            return records;

        // Every heap item is visited at most once, so an index that names an item again and again cannot multiply
        // the work.
        var visited = new HashSet<uint>();
        var pending = new Stack<(Hid Hid, int Level)>();
        pending.Push((Root, IndexLevels));
        while (pending.Count > 0)
        {
            var (hid, level) = pending.Pop();
            if (!visited.Add(hid.Value))
                throw new PstFormatException("The file is damaged: a B-tree on a heap reaches one of its items twice.");

            var item = _heap.GetItem(hid);
            int size = level == 0 ? KeySize + DataSize : KeySize + 4;
            if (item.Length % size != 0)
                throw new PstFormatException("The file is damaged: an item of a B-tree on a heap does not hold whole records.");
            int count = item.Length / size;
            if (level == 0)
            {
                for (int i = 0; i < count; i++)
                    records.Add(new BthRecord(item.Slice(i * size, KeySize), item.Slice(i * size + KeySize, DataSize)));
            }
            else
            {
                for (int i = count - 1; i >= 0; i--)
                    pending.Push((new Hid(BinaryPrimitives.ReadUInt32LittleEndian(item.Span.Slice(i * size + KeySize))), level - 1));
            }
        }
        return records;
    }

    /// <summary>Looks a record up by its key, given as a number.</summary>
    public bool TryFind(ulong key, out ReadOnlyMemory<byte> data)
    {
        data = default;
        if (Root.IsNull || KeySize > 8)
            return false;

        var hid = Root;
        for (int level = IndexLevels; ; level--)
        {
            var item = _heap.GetItem(hid);
            int size = level == 0 ? KeySize + DataSize : KeySize + 4;
            if (item.Length % size != 0)
                throw new PstFormatException("The file is damaged: an item of a B-tree on a heap does not hold whole records.");
            var span = item.Span;
            int lo = 0, hi = item.Length / size - 1, found = -1;
            while (lo <= hi)
            {
                int mid = (lo + hi) >>> 1;
                ulong k = ReadKey(span.Slice(mid * size));
                if (level == 0 && k == key)
                {
                    data = item.Slice(mid * size + KeySize, DataSize);
                    return true;
                }
                if (k <= key)
                {
                    found = mid;
                    lo = mid + 1;
                }
                else
                {
                    hi = mid - 1;
                }
            }
            if (level == 0 || found < 0)
                return false;
            hid = new Hid(BinaryPrimitives.ReadUInt32LittleEndian(span.Slice(found * size + KeySize)));
        }
    }

    private ulong ReadKey(ReadOnlySpan<byte> record) => KeySize switch
    {
        2 => BinaryPrimitives.ReadUInt16LittleEndian(record),
        4 => BinaryPrimitives.ReadUInt32LittleEndian(record),
        _ => BinaryPrimitives.ReadUInt64LittleEndian(record),
    };
}

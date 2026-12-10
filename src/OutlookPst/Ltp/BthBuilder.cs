using System;
using System.Collections.Generic;
using OutlookPst.Foundation;

namespace OutlookPst.Ltp;

/// <summary>
/// Builds a BTree-on-Heap (BTH) body and returns its root HID and index depth. MS-PST 2.3.2.
/// Leaf records (key + data) are packed into heap items; when they exceed one heap item, index
/// levels of (key + 4-byte child HID) records are synthesized bottom-up until one root remains.
/// The caller writes the BTHHEADER (bType, cbKey, cbEnt, bIdxLevels, hidRoot) separately.
/// </summary>
internal static class BthBuilder
{
    /// <summary>
    /// Packs the already key-sorted <paramref name="leafRecords"/> (each exactly cbKey + cbEnt bytes)
    /// into <paramref name="hn"/> and returns the BTH root HID and the number of index levels.
    /// </summary>
    public static (Hid Root, byte IdxLevels) Build(
        HeapOnNodeBuilder hn, IReadOnlyList<byte[]> leafRecords, int cbKey, int cbEnt)
    {
        if (leafRecords == null) throw new ArgumentNullException(nameof(leafRecords));
        return Build(hn, leafRecords.Count, (index, record) => leafRecords[index].AsSpan(0, record.Length).CopyTo(record), cbKey, cbEnt);
    }

    /// <summary>Writes the leaf record at <paramref name="index"/> (cbKey + cbEnt bytes) into <paramref name="record"/>.</summary>
    internal delegate void RecordWriter(int index, Span<byte> record);

    /// <summary>
    /// As the other <c>Build</c>, for leaf records that are not held as arrays of their own: <paramref name="write"/>
    /// gives the record at an index, in key order.
    /// </summary>
    internal static (Hid Root, byte IdxLevels) Build(
        HeapOnNodeBuilder hn, int leafCount, RecordWriter write, int cbKey, int cbEnt)
    {
        if (leafCount == 0) return (Hid.Null, 0);

        int leafSize = cbKey + cbEnt;
        int idxSize = cbKey + 4; // intermediate record: key + hidNextLevel
        int maxLeaf = HeapOnNodeBuilder.MaxItemSize / leafSize;
        int maxIdx = HeapOnNodeBuilder.MaxItemSize / idxSize;
        if (maxLeaf < 1 || maxIdx < 1) throw new ArgumentException("Key/entry sizes too large for the heap.");

        // Leaf level: chunk records into heap items, remembering each item's first key and HID.
        var level = PackLevel(hn, leafCount, write, leafSize, cbKey, maxLeaf);

        byte idxLevels = 0;
        while (level.Count > 1)
        {
            var indexRecords = new List<byte[]>(level.Count);
            foreach (var (firstKey, hid) in level)
            {
                var rec = new byte[idxSize];
                Array.Copy(firstKey, 0, rec, 0, cbKey);
                new SpanWriter(rec.AsSpan(cbKey)).WriteUInt32(hid.Value);
                indexRecords.Add(rec);
            }
            level = PackLevel(hn, indexRecords.Count, (index, record) => indexRecords[index].CopyTo(record), idxSize, cbKey, maxIdx);
            idxLevels++;
        }

        return (level[0].Hid, idxLevels);
    }

    private static List<(byte[] FirstKey, Hid Hid)> PackLevel(
        HeapOnNodeBuilder hn, int count, RecordWriter write, int recordSize, int cbKey, int maxPerItem)
    {
        var result = new List<(byte[], Hid)>();
        for (int i = 0; i < count; i += maxPerItem)
        {
            int n = Math.Min(maxPerItem, count - i);
            var item = new byte[n * recordSize];
            for (int k = 0; k < n; k++)
                write(i + k, item.AsSpan(k * recordSize, recordSize));

            var firstKey = new byte[cbKey];
            Array.Copy(item, 0, firstKey, 0, cbKey);
            result.Add((firstKey, hn.Add(item)));
        }
        return result;
    }
}

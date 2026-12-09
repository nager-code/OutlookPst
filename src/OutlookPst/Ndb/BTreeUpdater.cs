using System;
using System.Buffers.Binary;
using System.Collections.Generic;
using OutlookPst.Foundation;

namespace OutlookPst.Ndb;

/// <summary>
/// Changes the node or block B-tree of a file in place (MS-PST 2.6.1.1.8): the leaves that get, lose or change
/// entries are written anew, and with them the pages above them up to the root; every other page stays where it is.
/// A page that overflows is split, one that becomes empty goes, and a root left with one entry gives way to the page
/// under it. Pages are never changed where they are: the new ones go to free space, the old ones are given up.
/// </summary>
internal sealed class BTreeUpdater
{
    private const int EntriesSize = NdbFormat.BtPageEntriesSize; // 488
    private const int IntermediateSize = NdbFormat.BtEntrySize;  // 24

    private readonly NdbReader _reader;
    private readonly PageType _type;
    private readonly int _leafSize;
    private readonly Func<Bref> _newPage;
    private readonly Action<long> _releasePage;
    private readonly Action<long, byte[]> _write;
    // Intermediate pages written here that have one entry, with the page it names: a root like that is skipped.
    private readonly Dictionary<ulong, Bref> _singleChild = new Dictionary<ulong, Bref>();

    /// <param name="reader">Reads the pages of the file as it was.</param>
    /// <param name="type">The node or the block B-tree.</param>
    /// <param name="newPage">Takes 512 bytes on a page boundary and a page ID for a new page.</param>
    /// <param name="releasePage">Gives up the page at an offset, once the new tree is in use.</param>
    /// <param name="write">Writes a page.</param>
    public BTreeUpdater(NdbReader reader, PageType type, Func<Bref> newPage, Action<long> releasePage, Action<long, byte[]> write)
    {
        _reader = reader;
        _type = type;
        _leafSize = type == PageType.Nbt ? NdbFormat.NbtEntrySize : NdbFormat.BbtEntrySize;
        _newPage = newPage;
        _releasePage = releasePage;
        _write = write;
    }

    /// <summary>
    /// Applies <paramref name="changes"/> (ordered by key; an entry of null takes the key out) to the tree under
    /// <paramref name="root"/> and returns the root of the tree as it is then.
    /// </summary>
    public Bref Update(Bref root, IReadOnlyList<(ulong Key, byte[]? Entry)> changes)
    {
        if (changes.Count == 0) return root;
        for (int i = 1; i < changes.Count; i++)
            if (changes[i].Key <= changes[i - 1].Key)
                throw new ArgumentException("The changes must be ordered by key, each key once.", nameof(changes));

        var (pages, level) = Rewrite(root, -1, changes, 0, changes.Count);
        if (pages.Count == 0)
            return WritePage(new List<(ulong, byte[])>(), 0).Bref;
        while (pages.Count > 1)
        {
            level++;
            pages = WriteLevel(pages, level);
        }
        var top = pages[0].Bref;
        while (_singleChild.TryGetValue(top.Ib, out var child))
        {
            _releasePage((long)top.Ib);
            top = child;
        }
        return top;
    }

    // Writes the subtree under one page anew with the changes in [from, to) and returns the pages that take its
    // place (none when it is empty now), with their first keys, and its level.
    private (List<(ulong Key, Bref Bref)> Pages, int Level) Rewrite(Bref bref, int expectedLevel,
        IReadOnlyList<(ulong Key, byte[]? Entry)> changes, int from, int to)
    {
        // The reader makes sure the entries are at least as wide as their structure. MS-PST lets them be wider; what
        // follows the structure is padding, and the pages written here have entries of the structure's size.
        var (page, count, entrySize, level) = _reader.ReadTreePage(bref, _type, expectedLevel);
        _releasePage((long)bref.Ib);

        if (level == 0)
        {
            var entries = new List<(ulong Key, byte[] Entry)>(count + to - from);
            int c = from;
            for (int i = 0; i < count; i++)
            {
                ulong key = _reader.KeyOf(page, i * entrySize, _type);
                while (c < to && changes[c].Key < key)
                {
                    if (changes[c].Entry is { } added) entries.Add((changes[c].Key, added));
                    c++;
                }
                if (c < to && changes[c].Key == key)
                {
                    if (changes[c].Entry is { } replaced) entries.Add((key, replaced));
                    c++;
                    continue;
                }
                entries.Add((key, page.AsSpan(i * entrySize, _leafSize).ToArray()));
            }
            for (; c < to; c++)
                if (changes[c].Entry is { } added) entries.Add((changes[c].Key, added));
            return (entries.Count == 0 ? new List<(ulong, Bref)>() : WriteSplit(entries, 0), 0);
        }

        var result = new List<(ulong Key, Bref Bref)>(count + 1);
        int next = from;
        for (int i = 0; i < count; i++)
        {
            ulong key = _reader.KeyOf(page, i * entrySize, _type);
            var child = _reader.ChildOf(page, i * entrySize);
            // A child holds the keys from its own up to the next child's; the first also those below it.
            int end = next;
            if (i == count - 1)
            {
                end = to;
            }
            else
            {
                ulong nextKey = _reader.KeyOf(page, (i + 1) * entrySize, _type);
                while (end < to && changes[end].Key < nextKey) end++;
            }
            if (end == next)
            {
                result.Add((key, child));
                continue;
            }
            var (pages, _) = Rewrite(child, level - 1, changes, next, end);
            result.AddRange(pages);
            next = end;
        }
        if (result.Count == 0) return (result, level);
        var entriesOf = new List<(ulong Key, byte[] Entry)>(result.Count);
        foreach (var (key, child) in result) entriesOf.Add((key, Intermediate(key, child)));
        return (WriteSplit(entriesOf, level), level);
    }

    // The pages over a level of pages that did not fit under one.
    private List<(ulong Key, Bref Bref)> WriteLevel(List<(ulong Key, Bref Bref)> pages, int level)
    {
        var entries = new List<(ulong Key, byte[] Entry)>(pages.Count);
        foreach (var (key, child) in pages) entries.Add((key, Intermediate(key, child)));
        return WriteSplit(entries, level);
    }

    // Writes entries into as few pages as hold them, filled evenly, so a page split leaves room on both sides.
    private List<(ulong Key, Bref Bref)> WriteSplit(List<(ulong Key, byte[] Entry)> entries, int level)
    {
        int max = EntriesSize / (level == 0 ? _leafSize : IntermediateSize);
        int pageCount = (entries.Count + max - 1) / max;
        var pages = new List<(ulong Key, Bref Bref)>(pageCount);
        int done = 0;
        for (int p = 0; p < pageCount; p++)
        {
            int take = (entries.Count - done) / (pageCount - p);
            var chunk = entries.GetRange(done, take);
            pages.Add(WritePage(chunk, level));
            done += take;
        }
        return pages;
    }

    private (ulong Key, Bref Bref) WritePage(List<(ulong Key, byte[] Entry)> entries, int level)
    {
        int entrySize = level == 0 ? _leafSize : IntermediateSize;
        var bref = _newPage();
        var buffer = new byte[PstConstants.PageSize];
        for (int i = 0; i < entries.Count; i++)
            entries[i].Entry.CopyTo(buffer, i * entrySize);
        buffer[EntriesSize] = (byte)entries.Count;
        buffer[EntriesSize + 1] = (byte)(EntriesSize / entrySize);
        buffer[EntriesSize + 2] = (byte)entrySize;
        buffer[EntriesSize + 3] = (byte)level;
        int t = NdbFormat.PageTrailerOffset;
        buffer[t] = (byte)_type;
        buffer[t + 1] = (byte)_type;
        BinaryPrimitives.WriteUInt16LittleEndian(buffer.AsSpan(t + 2), Signature.Compute(bref.Ib, bref.Bid.Value));
        BinaryPrimitives.WriteUInt32LittleEndian(buffer.AsSpan(t + 4), Crc.Compute(buffer.AsSpan(0, t)));
        BinaryPrimitives.WriteUInt64LittleEndian(buffer.AsSpan(t + 8), bref.Bid.Value);
        _write((long)bref.Ib, buffer);
        if (level > 0 && entries.Count == 1)
            _singleChild[bref.Ib] = new Bref(new Bid(BinaryPrimitives.ReadUInt64LittleEndian(entries[0].Entry.AsSpan(8))),
                BinaryPrimitives.ReadUInt64LittleEndian(entries[0].Entry.AsSpan(16)));
        return (entries.Count > 0 ? entries[0].Key : 0, bref);
    }

    // BTENTRY: the key, then the page it leads to.
    private static byte[] Intermediate(ulong key, Bref child)
    {
        var entry = new byte[IntermediateSize];
        BinaryPrimitives.WriteUInt64LittleEndian(entry, key);
        BinaryPrimitives.WriteUInt64LittleEndian(entry.AsSpan(8), child.Bid.Value);
        BinaryPrimitives.WriteUInt64LittleEndian(entry.AsSpan(16), child.Ib);
        return entry;
    }

    /// <summary>NBTENTRY (Unicode): the NID widened to 8 bytes, the data and subnode blocks, the parent, padding.</summary>
    public static byte[] NodeEntry(Nid nid, Bid data, Bid sub, Nid parent)
    {
        var entry = new byte[NdbFormat.NbtEntrySize];
        BinaryPrimitives.WriteUInt64LittleEndian(entry, nid.Value);
        BinaryPrimitives.WriteUInt64LittleEndian(entry.AsSpan(8), data.Value);
        BinaryPrimitives.WriteUInt64LittleEndian(entry.AsSpan(16), sub.Value);
        BinaryPrimitives.WriteUInt32LittleEndian(entry.AsSpan(24), parent.Value);
        return entry;
    }

    /// <summary>BBTENTRY (Unicode): where the block is, its size and how many references it has.</summary>
    public static byte[] BlockEntry(Bid bid, long offset, int size, int refCount)
    {
        var entry = new byte[NdbFormat.BbtEntrySize];
        BinaryPrimitives.WriteUInt64LittleEndian(entry, bid.Value);
        BinaryPrimitives.WriteUInt64LittleEndian(entry.AsSpan(8), (ulong)offset);
        BinaryPrimitives.WriteUInt16LittleEndian(entry.AsSpan(16), (ushort)size);
        BinaryPrimitives.WriteUInt16LittleEndian(entry.AsSpan(18), (ushort)refCount);
        return entry;
    }
}

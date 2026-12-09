using System;
using System.Buffers.Binary;
using System.Collections.Generic;
using OutlookPst.Foundation;
using OutlookPst.Ndb;

namespace OutlookPst.Ltp;

/// <summary>
/// Changes a heap-on-node (MS-PST 2.3.1) of a file that is changed in place, page by page: items are added, grow
/// or are given up, and only the pages this touches are read and written anew. An item keeps its ID while it
/// stays in its page: the items after it move, and the page map with them.
/// </summary>
/// <remarks>
/// A page is written as <see cref="HeapPages"/> lays it out, as Outlook writes it, with how full it is noted where
/// the heap notes it. An item that is given up keeps its place in the map with no bytes, and the next item added to
/// the page takes it.
/// </remarks>
internal sealed class HeapChange
{
    /// <summary>The most bytes an item holds.</summary>
    public const int MaxItemSize = HeapOnNodeBuilder.MaxItemSize;

    private const int BlockSize = HeapPages.BlockSize;

    private sealed class Page
    {
        public byte[] Header = Array.Empty<byte>();
        public readonly List<byte[]> Items = new List<byte[]>(); // an item without bytes is a free place
        public int ItemBytes;
        public int FreePlaces;
        public bool Changed;

        // The bytes the page takes with one more item of the size, in a new place or a free one.
        public int SizeWith(int more, bool newPlace) => HeapPages.Size(Header.Length, ItemBytes + more, Items.Count + (newPlace ? 1 : 0));
    }

    private readonly DataTreeChange _data;
    private readonly List<Page?> _pages = new List<Page?>();
    private readonly Dictionary<uint, int> _roomKept = new Dictionary<uint, int>();
    private readonly SortedSet<int> _changed = new SortedSet<int>();
    private readonly int _pagesBefore;

    /// <summary>Reads the first page of the heap that is the data <paramref name="data"/> changes.</summary>
    public HeapChange(DataTreeChange data)
    {
        _data = data ?? throw new ArgumentNullException(nameof(data));
        if (data.BlockCount > HeapOnNodeBuilder.MaxBlocks)
            throw new PstFormatException("The file is damaged: a heap has more pages than an item ID can name.");
        for (int i = 0; i < data.BlockCount; i++) _pages.Add(null);
        _pagesBefore = _pages.Count;
        var first = PageAt(0).Header;
        if (first[2] != HeapOnNode.Signature)
            throw new PstFormatException($"The file is damaged: the data is not a heap (signature 0x{first[2]:X2}).");
        ClientSignature = first[3];
        UserRoot = new Hid(BinaryPrimitives.ReadUInt32LittleEndian(first.AsSpan(4)));
    }

    /// <summary>What the heap holds (<c>bClientSig</c>).</summary>
    public byte ClientSignature { get; }

    /// <summary>The item the user of the heap starts from.</summary>
    public Hid UserRoot { get; }

    /// <summary>The number of pages, those added included.</summary>
    public int PageCount => _pages.Count;

    /// <summary>The bytes of the items added and grown so far.</summary>
    public long BytesAdded { get; private set; }

    /// <summary>The number of pages read from the file so far; they are held until the change is written.</summary>
    public int PagesRead { get; private set; }

    /// <summary>Gets an item. The array is the heap's own: it must not be changed.</summary>
    public byte[] Get(Hid hid)
    {
        var (page, index) = Find(hid);
        return page.Items[index];
    }

    /// <summary>Gives an item other bytes of the size it has.</summary>
    public void Set(Hid hid, byte[] item)
    {
        var (page, index) = Find(hid);
        if (item.Length != page.Items[index].Length)
            throw new ArgumentException("The item has another size.", nameof(item));
        page.Items[index] = item;
        Touch(hid.HidBlockIndex);
    }

    /// <summary>
    /// Gives an item more bytes where it is, when its page has the room: the items after it move. The room kept
    /// for other items of the page does not count, and an item that grows may take it, unless
    /// <paramref name="leaveRoomKept"/> says to leave it.
    /// </summary>
    public bool TryGrow(Hid hid, byte[] item, bool leaveRoomKept = false)
    {
        var (page, index) = Find(hid);
        int more = item.Length - page.Items[index].Length;
        if (more < 0) throw new ArgumentException("The item would shrink.", nameof(item));
        int others = 0;
        if (leaveRoomKept)
        {
            foreach (var (other, room) in _roomKept)
                if (other != hid.Value && new Hid(other).HidBlockIndex == hid.HidBlockIndex) others += room;
        }
        if (item.Length > MaxItemSize || page.SizeWith(more, newPlace: false) + others > BlockSize) return false;
        page.Items[index] = item;
        page.ItemBytes += more;
        BytesAdded += more;
        if (_roomKept.TryGetValue(hid.Value, out int kept)) _roomKept[hid.Value] = Math.Max(0, kept - more);
        Touch(hid.HidBlockIndex);
        return true;
    }

    /// <summary>Gives an item fewer bytes where it is, but at least one: the items after it move up.</summary>
    public void Shrink(Hid hid, byte[] item)
    {
        var (page, index) = Find(hid);
        int less = page.Items[index].Length - item.Length;
        if (less < 0 || item.Length == 0) throw new ArgumentException("The item would grow or be given up.", nameof(item));
        page.Items[index] = item;
        page.ItemBytes -= less;
        Touch(hid.HidBlockIndex);
    }

    /// <summary>
    /// Adds an item: to the last page, else to a page this change writes anyway, else to a new one. With
    /// <paramref name="room"/>, the page must have that many bytes more, and they are kept for the item to grow
    /// into: nothing else is added to the page that would take them.
    /// </summary>
    public Hid Add(byte[] item, int room = 0)
    {
        if (item == null) throw new ArgumentNullException(nameof(item));
        if (item.Length == 0 || item.Length > MaxItemSize)
            throw new ArgumentException($"An item of a heap holds 1 to {MaxItemSize} bytes.", nameof(item));

        // Most items go to the last page; the others are looked through when it is full, which is once a page.
        int at = Fits(_pages.Count - 1, item.Length + room) ? _pages.Count - 1 : -1;
        if (at < 0)
        {
            foreach (int candidate in _changed)
                if (Fits(candidate, item.Length + room)) { at = candidate; break; }
        }
        if (at < 0)
        {
            if (_pages.Count >= HeapOnNodeBuilder.MaxBlocks)
                throw new NotSupportedException($"A heap holds at most {HeapOnNodeBuilder.MaxBlocks} pages; the values of this one need more.");
            // The page that was the last one is written as a full block from now on.
            Touch(_pages.Count - 1);
            at = _pages.Count;
            _pages.Add(new Page { Header = new byte[HeapPages.HeaderSize(at)] });
        }

        var page = PageAt(at);
        int index = page.FreePlaces > 0 ? page.Items.FindIndex(i => i.Length == 0) : -1;
        if (index >= 0)
        {
            page.Items[index] = item;
            page.FreePlaces--;
        }
        else
        {
            index = page.Items.Count;
            page.Items.Add(item);
        }
        page.ItemBytes += item.Length;
        BytesAdded += item.Length;
        Touch(at);
        var hid = new Hid(index + 1, at);
        if (room > 0) _roomKept[hid.Value] = room;
        return hid;
    }

    /// <summary>Gives an item up: its place in the page stays, without bytes, for the next item added there.</summary>
    public void Free(Hid hid)
    {
        var (page, index) = Find(hid);
        page.ItemBytes -= page.Items[index].Length;
        page.Items[index] = Array.Empty<byte>();
        page.FreePlaces++;
        _roomKept.Remove(hid.Value);
        Touch(hid.HidBlockIndex);
    }

    /// <summary>Keeps room in the page of an item for it to grow into, or no longer keeps any (0).</summary>
    public void KeepRoom(Hid hid, int room)
    {
        if (room > 0) _roomKept[hid.Value] = room;
        else _roomKept.Remove(hid.Value);
    }

    private bool Fits(int at, int size)
    {
        var page = PageAt(at);
        bool newPlace = page.FreePlaces == 0;
        if (newPlace && page.Items.Count >= HeapPages.MaxItems) return false;
        int kept = 0;
        foreach (var (hid, room) in _roomKept)
            if (new Hid(hid).HidBlockIndex == at) kept += room;
        return page.SizeWith(size, newPlace) + kept <= BlockSize;
    }

    private void Touch(int at)
    {
        PageAt(at).Changed = true;
        _changed.Add(at);
    }

    private (Page Page, int Index) Find(Hid hid)
    {
        int at = hid.HidBlockIndex;
        int index = hid.HidIndex - 1;
        if (hid.HidType != 0 || at >= _pages.Count)
            throw new PstFormatException($"The file is damaged: the heap has no item {hid.Value:X8}.");
        var page = PageAt(at);
        if (index < 0 || index >= page.Items.Count || page.Items[index].Length == 0)
            throw new PstFormatException($"The file is damaged: the heap has no item {hid.Value:X8}.");
        return (page, index);
    }

    // Reads a page of the file the first time it is needed (HNPAGEMAP, MS-PST 2.3.1.5).
    private Page PageAt(int at)
    {
        if (_pages[at] is { } known) return known;
        byte[] block = _data.Read(at);
        PagesRead++;
        int headerSize = HeapPages.HeaderSize(at);
        if (block.Length < headerSize + 6)
            throw new PstFormatException("The file is damaged: a page of a heap is too short.");
        int map = BinaryPrimitives.ReadUInt16LittleEndian(block);
        if (map < headerSize || map + 6 > block.Length)
            throw new PstFormatException("The file is damaged: the page map of a heap lies outside its page.");
        int count = BinaryPrimitives.ReadUInt16LittleEndian(block.AsSpan(map));
        if (count > HeapPages.MaxItems || map + 4 + 2 * (count + 1) > block.Length)
            throw new PstFormatException($"The file is damaged: the page map of a heap names {count} items.");

        var page = new Page { Header = block.AsSpan(0, headerSize).ToArray() };
        int start = BinaryPrimitives.ReadUInt16LittleEndian(block.AsSpan(map + 4));
        if (start < headerSize)
            throw new PstFormatException("The file is damaged: the items of a heap overlap the head of their page.");
        for (int i = 0; i < count; i++)
        {
            int end = BinaryPrimitives.ReadUInt16LittleEndian(block.AsSpan(map + 6 + 2 * i));
            if (end < start || end > map)
                throw new PstFormatException("The file is damaged: the items of a heap overlap or leave their page.");
            page.Items.Add(end == start ? Array.Empty<byte>() : block.AsSpan(start, end - start).ToArray());
            page.ItemBytes += end - start;
            if (end == start) page.FreePlaces++;
            start = end;
        }
        _pages[at] = page;
        return page;
    }

    /// <summary>
    /// Hands the pages that changed to the data of the node, with how full they are noted where the heap notes
    /// it. Nothing can be changed after.
    /// </summary>
    public void Flush()
    {
        // The level of a page is noted in the first page or in the page of levels before it, which is written
        // with it then, and has its own level noted in itself: so the pages are gone through from the last one.
        var pending = new SortedSet<int>(_changed);
        while (pending.Count > 0)
        {
            int at = pending.Max;
            pending.Remove(at);
            var (holder, offset, shift) = HeapPages.LevelPlace(at);
            var header = PageAt(holder).Header;
            int level = at == _pages.Count - 1 ? 0 : HeapPages.LevelOfFull(PageAt(at).SizeWith(0, newPlace: false));
            if (((header[offset] >> shift) & 0xF) == level) continue;
            HeapPages.SetLevel(header, at, level);
            if (_changed.Contains(holder)) continue;
            Touch(holder);
            pending.Add(holder);
        }

        foreach (int at in _changed)
        {
            var page = PageAt(at);
            byte[] block = HeapPages.Write(page.Header, page.Items, page.ItemBytes, page.FreePlaces, full: at < _pages.Count - 1);
            if (at < _pagesBefore) _data.Replace(at, block);
            else _data.Append(block);
        }
    }
}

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
/// A page is written as Outlook writes it: the items one after the other, the page map right after the last of
/// them, and what is left of the block after the map. A page that is not the last one is a full block, and how
/// full it is is noted in the first page or in the page that holds the fill levels of its 128 pages
/// (<c>rgbFillLevel</c>); for the last page Outlook notes none. An item that is given up keeps its place in the
/// map with no bytes, and the next item added to the page takes it.
/// </remarks>
internal sealed class HeapChange
{
    /// <summary>The most bytes an item holds.</summary>
    public const int MaxItemSize = HeapOnNodeBuilder.MaxItemSize;

    private const int BlockSize = PstConstants.MaxBlockDataSize;
    private const int FirstHeaderSize = 12;  // HNHDR
    private const int PageHeaderSize = 2;    // HNPAGEHDR
    private const int LevelsHeaderSize = 66; // HNBITMAPHDR
    private const int MaxItems = 0x7FF;      // an HID names the item in 11 bits
    private const int LevelsPerPage = 128;

    private sealed class Page
    {
        public byte[] Header = Array.Empty<byte>();
        public readonly List<byte[]> Items = new List<byte[]>(); // an item without bytes is a free place
        public int ItemBytes;
        public int FreePlaces;
        public bool Changed;

        // The bytes the page takes with one more item of the size, in a new place or a free one.
        public int SizeWith(int more, bool newPlace)
        {
            int end = Header.Length + ItemBytes + more;
            return end + (end & 1) + 4 + 2 * (Items.Count + (newPlace ? 1 : 0) + 1);
        }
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
            _pages.Add(new Page { Header = new byte[at >= 8 && (at - 8) % LevelsPerPage == 0 ? LevelsHeaderSize : PageHeaderSize] });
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
        if (newPlace && page.Items.Count >= MaxItems) return false;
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

    private static int HeaderSize(int at) =>
        at == 0 ? FirstHeaderSize : at >= 8 && (at - 8) % LevelsPerPage == 0 ? LevelsHeaderSize : PageHeaderSize;

    // Reads a page of the file the first time it is needed (HNPAGEMAP, MS-PST 2.3.1.5).
    private Page PageAt(int at)
    {
        if (_pages[at] is { } known) return known;
        byte[] block = _data.Read(at);
        PagesRead++;
        int headerSize = HeaderSize(at);
        if (block.Length < headerSize + 6)
            throw new PstFormatException("The file is damaged: a page of a heap is too short.");
        int map = BinaryPrimitives.ReadUInt16LittleEndian(block);
        if (map < headerSize || map + 6 > block.Length)
            throw new PstFormatException("The file is damaged: the page map of a heap lies outside its page.");
        int count = BinaryPrimitives.ReadUInt16LittleEndian(block.AsSpan(map));
        if (count > MaxItems || map + 4 + 2 * (count + 1) > block.Length)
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
            int holder = at < 8 ? 0 : 8 + (at - 8) / LevelsPerPage * LevelsPerPage;
            int nibble = at < 8 ? at : at - holder;
            var header = PageAt(holder).Header;
            int offset = (at < 8 ? 8 : 2) + nibble / 2;
            int shift = nibble % 2 * 4;
            int level = at == _pages.Count - 1 ? 0 : Level(BlockSize - PageAt(at).SizeWith(0, newPlace: false));
            if (((header[offset] >> shift) & 0xF) == level) continue;
            header[offset] = (byte)((header[offset] & ~(0xF << shift)) | (level << shift));
            if (_changed.Contains(holder)) continue;
            Touch(holder);
            pending.Add(holder);
        }

        foreach (int at in _changed)
        {
            byte[] block = Build(PageAt(at), at < _pages.Count - 1);
            if (at < _pagesBefore) _data.Replace(at, block);
            else _data.Append(block);
        }
    }

    // The fill level of a page with so many free bytes (MS-PST 2.3.1.2).
    private static int Level(int free) =>
        free >= 3584 ? 0 : free >= 2560 ? 1 : free >= 2048 ? 2 : free >= 1792 ? 3 : free >= 1536 ? 4 : free >= 1280 ? 5 :
        free >= 1024 ? 6 : free >= 768 ? 7 : free >= 512 ? 8 : free >= 256 ? 9 : free >= 128 ? 10 : free >= 64 ? 11 :
        free >= 32 ? 12 : free >= 16 ? 13 : free >= 8 ? 14 : 15;

    private static byte[] Build(Page page, bool full)
    {
        int size = page.SizeWith(0, newPlace: false);
        if (size > BlockSize) throw new InvalidOperationException("A page of the heap holds more than a block.");
        var block = new byte[full ? BlockSize : size];
        page.Header.CopyTo(block, 0);
        int cursor = page.Header.Length;
        int map = cursor + page.ItemBytes;
        map += map & 1;
        BinaryPrimitives.WriteUInt16LittleEndian(block, (ushort)map);
        BinaryPrimitives.WriteUInt16LittleEndian(block.AsSpan(map), (ushort)page.Items.Count);
        BinaryPrimitives.WriteUInt16LittleEndian(block.AsSpan(map + 2), (ushort)page.FreePlaces);
        for (int i = 0; i < page.Items.Count; i++)
        {
            BinaryPrimitives.WriteUInt16LittleEndian(block.AsSpan(map + 4 + 2 * i), (ushort)cursor);
            page.Items[i].CopyTo(block, cursor);
            cursor += page.Items[i].Length;
        }
        BinaryPrimitives.WriteUInt16LittleEndian(block.AsSpan(map + 4 + 2 * page.Items.Count), (ushort)cursor);
        return block;
    }
}

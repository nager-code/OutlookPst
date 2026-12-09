using System;
using System.Buffers.Binary;
using OutlookPst.Foundation;
using OutlookPst.Ndb;

namespace OutlookPst.Ltp;

/// <summary>
/// Reads a heap-on-node (HN, MS-PST 2.3.1): the items a property or table context is built from. Every data block of
/// the node is one page of the heap, with a page map at its end that gives where each item starts and ends. The
/// pages are read and their maps checked when the heap is read; items are slices of the pages.
/// </summary>
internal sealed class HeapOnNode
{
    /// <summary>The signature of a heap (<c>bSig</c> in HNHDR).</summary>
    public const byte Signature = 0xEC;

    private const int FirstHeaderSize = 12; // HNHDR: ibHnpm, bSig, bClientSig, hidUserRoot, rgbFillLevel
    private const int PageHeaderSize = 2;   // HNPAGEHDR and HNBITMAPHDR both start with ibHnpm

    private readonly FormatLayout _layout;
    private readonly byte[][] _pages;
    private readonly ushort[][] _starts; // per page: the start of each item, and the end of the last one

    private HeapOnNode(FormatLayout layout, byte[][] pages, ushort[][] starts, byte clientSignature, Hid userRoot)
    {
        _layout = layout;
        _pages = pages;
        _starts = starts;
        ClientSignature = clientSignature;
        UserRoot = userRoot;
    }

    /// <summary>What the heap holds (<c>bClientSig</c>): 0xBC a property context, 0x7C a table context, 0xB5 a B-tree.</summary>
    public byte ClientSignature { get; }

    /// <summary>The item the heap's user starts from (<c>hidUserRoot</c>).</summary>
    public Hid UserRoot { get; }

    /// <summary>The number of pages (data blocks) of the heap.</summary>
    public int PageCount => _pages.Length;

    /// <summary>Reads the heap of a node.</summary>
    public static HeapOnNode Read(Node node)
    {
        if (node == null) throw new ArgumentNullException(nameof(node));
        var data = node.ReadData();
        var reader = node.Reader;
        if (data.BlockCount == 0)
            throw new PstFormatException($"The file is damaged: {node} has no data to read a heap from.");
        if (data.Length > reader.Options.MaxValueLength)
            throw new PstValueTooLargeException(data.Length, reader.Options.MaxValueLength);

        var pages = new byte[data.BlockCount][];
        var starts = new ushort[data.BlockCount][];
        for (int i = 0; i < pages.Length; i++)
        {
            pages[i] = data.ReadBlock(i);
            starts[i] = ReadPageMap(pages[i], i == 0 ? FirstHeaderSize : PageHeaderSize, node);
        }

        var first = pages[0];
        if (first[2] != Signature)
            throw new PstFormatException($"The file is damaged: the data of {node} is not a heap (signature 0x{first[2]:X2}).");
        return new HeapOnNode(reader.Layout, pages, starts, first[3], new Hid(BinaryPrimitives.ReadUInt32LittleEndian(first.AsSpan(4))));
    }

    /// <summary>Gets an item of the heap.</summary>
    /// <exception cref="PstFormatException">The heap has no such item; something in the file refers to one that is not there.</exception>
    public ReadOnlyMemory<byte> GetItem(Hid hid) =>
        TryGetItem(hid, out var item)
            ? item
            : throw new PstFormatException($"The file is damaged: the heap has no item {hid.Value:X8}.");

    /// <summary>Gets an item of the heap, if it has one with the ID.</summary>
    public bool TryGetItem(Hid hid, out ReadOnlyMemory<byte> item)
    {
        item = default;
        if (hid.HidType != 0)
            return false;
        int page = _layout.HidBlockIndex(hid.Value);
        int index = _layout.HidIndex(hid.Value);
        if (page >= _pages.Length || index < 1 || index >= _starts[page].Length)
            return false;
        int start = _starts[page][index - 1];
        item = _pages[page].AsMemory(start, _starts[page][index] - start);
        return true;
    }

    // HNPAGEMAP (MS-PST 2.3.1.5) at ibHnpm: cAlloc, cFree, then cAlloc + 1 offsets.
    private static ushort[] ReadPageMap(byte[] page, int headerSize, Node node)
    {
        if (page.Length < headerSize)
            throw new PstFormatException($"The file is damaged: a page of the heap of {node} is too short.");
        int map = BinaryPrimitives.ReadUInt16LittleEndian(page);
        if (map < headerSize || map + 4 > page.Length)
            throw new PstFormatException($"The file is damaged: the page map of a heap of {node} lies outside its page.");
        int count = BinaryPrimitives.ReadUInt16LittleEndian(page.AsSpan(map));
        if (map + 4 + 2 * (count + 1) > page.Length)
            throw new PstFormatException($"The file is damaged: the page map of a heap of {node} names {count} items.");

        var starts = new ushort[count + 1];
        int previous = headerSize;
        for (int i = 0; i <= count; i++)
        {
            int start = BinaryPrimitives.ReadUInt16LittleEndian(page.AsSpan(map + 4 + 2 * i));
            if (start < previous || start > map)
                throw new PstFormatException($"The file is damaged: the items of a heap of {node} overlap or leave their page.");
            starts[i] = (ushort)start;
            previous = start;
        }
        return starts;
    }
}

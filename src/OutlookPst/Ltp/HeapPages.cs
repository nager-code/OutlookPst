using System;
using System.Buffers.Binary;
using System.Collections.Generic;
using OutlookPst.Foundation;

namespace OutlookPst.Ltp;

/// <summary>
/// The layout of the pages of a heap-on-node (MS-PST 2.3.1), as both the writer of new heaps
/// (<see cref="HeapOnNodeBuilder"/>) and the change of a heap in place (<see cref="HeapChange"/>) write it, which
/// is how Outlook writes it: the head of the page, the items one after the other, the page map (HNPAGEMAP) right
/// after the last of them, and what is left of the block after the map. Every page but the last is a full block.
/// </summary>
/// <remarks>
/// How full the pages are (<c>rgbFillLevel</c>, MS-PST 2.3.1.2) is noted for the first 8 pages in the head of the
/// first page (HNHDR) and for each run of 128 pages after them in the head of the first page of the run
/// (HNBITMAPHDR, pages 8, 136, 264, …), which notes its own as well. For the last page Outlook notes none.
/// </remarks>
internal static class HeapPages
{
    /// <summary>The bytes of a page: a full block.</summary>
    public const int BlockSize = PstConstants.MaxBlockDataSize;

    /// <summary>The head of the first page (HNHDR): ibHnpm, bSig, bClientSig, hidUserRoot, rgbFillLevel.</summary>
    public const int FirstHeaderSize = 12;

    /// <summary>The head of a page that notes no fill levels (HNPAGEHDR): ibHnpm.</summary>
    public const int PageHeaderSize = 2;

    /// <summary>The head of a page that notes the fill levels of its run (HNBITMAPHDR): ibHnpm, rgbFillLevel.</summary>
    public const int LevelsHeaderSize = 66;

    /// <summary>The most items a page holds: an HID names the item in 11 bits.</summary>
    public const int MaxItems = 0x7FF;

    /// <summary>The pages whose fill levels the first page notes.</summary>
    public const int FirstLevels = 8;

    /// <summary>The pages whose fill levels a page of levels notes, itself included.</summary>
    public const int LevelsPerPage = 128;

    /// <summary>The bytes of the head of a page.</summary>
    public static int HeaderSize(int page) =>
        page == 0 ? FirstHeaderSize : IsLevelsPage(page) ? LevelsHeaderSize : PageHeaderSize;

    /// <summary>Whether a page notes the fill levels of the run of pages it starts (an HNBITMAPHDR page).</summary>
    public static bool IsLevelsPage(int page) => page >= FirstLevels && (page - FirstLevels) % LevelsPerPage == 0;

    /// <summary>The bytes a page takes with its head, items of so many bytes, and a map of so many items.</summary>
    public static int Size(int headerSize, int itemBytes, int items)
    {
        int end = headerSize + itemBytes;
        return end + (end & 1) + 4 + 2 * (items + 1);
    }

    /// <summary>The fill level of a page with so many free bytes (MS-PST 2.3.1.2): 0 for 3584 and more, 15 for less than 8.</summary>
    public static int Level(int free) =>
        free >= 3584 ? 0 : free >= 2560 ? 1 : free >= 2048 ? 2 : free >= 1792 ? 3 : free >= 1536 ? 4 : free >= 1280 ? 5 :
        free >= 1024 ? 6 : free >= 768 ? 7 : free >= 512 ? 8 : free >= 256 ? 9 : free >= 128 ? 10 : free >= 64 ? 11 :
        free >= 32 ? 12 : free >= 16 ? 13 : free >= 8 ? 14 : 15;

    /// <summary>The page whose head notes the fill level of a page, and where in that head it is.</summary>
    public static (int Holder, int Offset, int Shift) LevelPlace(int page)
    {
        int holder = page < FirstLevels ? 0 : FirstLevels + (page - FirstLevels) / LevelsPerPage * LevelsPerPage;
        int nibble = page < FirstLevels ? page : page - holder;
        return (holder, (page < FirstLevels ? 8 : 2) + nibble / 2, nibble % 2 * 4);
    }

    /// <summary>Notes a fill level in the head of the page that holds it.</summary>
    public static void SetLevel(Span<byte> holderHeader, int page, int level)
    {
        var (_, offset, shift) = LevelPlace(page);
        holderHeader[offset] = (byte)((holderHeader[offset] & ~(0xF << shift)) | (level << shift));
    }

    /// <summary>The fill level a page of so many bytes has as a full block.</summary>
    public static int LevelOfFull(int size) => Level(BlockSize - size);

    /// <summary>
    /// Writes a page: <paramref name="header"/> (whose first two bytes, ibHnpm, are set here), the items, and the
    /// page map. An item without bytes is a free place in the map (<paramref name="freePlaces"/> counts them). A
    /// <paramref name="full"/> page is a whole block, as every page but the last one has to be.
    /// </summary>
    public static byte[] Write(ReadOnlySpan<byte> header, IReadOnlyList<byte[]> items, int itemBytes, int freePlaces, bool full)
    {
        int size = Size(header.Length, itemBytes, items.Count);
        if (size > BlockSize) throw new InvalidOperationException("A page of the heap holds more than a block.");
        var block = new byte[full ? BlockSize : size];
        header.CopyTo(block);
        int cursor = header.Length;
        int map = cursor + itemBytes;
        map += map & 1;
        BinaryPrimitives.WriteUInt16LittleEndian(block, (ushort)map);
        BinaryPrimitives.WriteUInt16LittleEndian(block.AsSpan(map), (ushort)items.Count);
        BinaryPrimitives.WriteUInt16LittleEndian(block.AsSpan(map + 2), (ushort)freePlaces);
        for (int i = 0; i < items.Count; i++)
        {
            BinaryPrimitives.WriteUInt16LittleEndian(block.AsSpan(map + 4 + 2 * i), (ushort)cursor);
            items[i].CopyTo(block, cursor);
            cursor += items[i].Length;
        }
        BinaryPrimitives.WriteUInt16LittleEndian(block.AsSpan(map + 4 + 2 * items.Count), (ushort)cursor);
        return block;
    }
}

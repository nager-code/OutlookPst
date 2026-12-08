using System;
using System.Buffers.Binary;
using OutlookPst.Foundation;

namespace OutlookPst.Ndb;

/// <summary>The variant of the file format, given by <c>wVer</c> in the header (MS-PST 2.2.2.6).</summary>
public enum PstFormat
{
    /// <summary>
    /// The ANSI format of Outlook 97 to 2002 (<c>wVer</c> 14 or 15): 32-bit block IDs and offsets, files up to 2 GB.
    /// </summary>
    Ansi,

    /// <summary>The Unicode format of Outlook 2003 and later (<c>wVer</c> 23): 64-bit block IDs and offsets.</summary>
    Unicode,

    /// <summary>
    /// The Unicode format with 4 KB pages that Outlook 2013 and later use for OST files (<c>wVer</c> 36). Its blocks
    /// can be up to 64 KB and compressed. [MS-PST] does not describe it; the layout follows libpff.
    /// </summary>
    Unicode4K,
}

/// <summary>
/// The sizes and offsets that differ between the <see cref="PstFormat"/> variants. Everything else in the reader is
/// written once for all of them against these values.
/// </summary>
internal sealed class FormatLayout
{
    public static readonly FormatLayout Ansi = new FormatLayout(
        PstFormat.Ansi, pageSize: 512, pageTrailerSize: 12, btEntriesSize: 496, bidSize: 4,
        nbtEntrySize: 16, bbtEntrySize: 12, btEntrySize: 12, blockTrailerSize: 12, blockAlignment: 64,
        maxBlockSize: 8192, hidIndexBits: 11);

    public static readonly FormatLayout Unicode = new FormatLayout(
        PstFormat.Unicode, pageSize: 512, pageTrailerSize: 16, btEntriesSize: 488, bidSize: 8,
        nbtEntrySize: 32, bbtEntrySize: 24, btEntrySize: 24, blockTrailerSize: 16, blockAlignment: 64,
        maxBlockSize: 8192, hidIndexBits: 11);

    public static readonly FormatLayout Unicode4K = new FormatLayout(
        PstFormat.Unicode4K, pageSize: 4096, pageTrailerSize: 24, btEntriesSize: 4056, bidSize: 8,
        nbtEntrySize: 32, bbtEntrySize: 24, btEntrySize: 24, blockTrailerSize: 24, blockAlignment: 512,
        maxBlockSize: 65536, hidIndexBits: 14);

    private FormatLayout(PstFormat format, int pageSize, int pageTrailerSize, int btEntriesSize, int bidSize,
        int nbtEntrySize, int bbtEntrySize, int btEntrySize, int blockTrailerSize, int blockAlignment,
        int maxBlockSize, int hidIndexBits)
    {
        Format = format;
        PageSize = pageSize;
        PageTrailerSize = pageTrailerSize;
        BtEntriesSize = btEntriesSize;
        BidSize = bidSize;
        NbtEntrySize = nbtEntrySize;
        BbtEntrySize = bbtEntrySize;
        BtEntrySize = btEntrySize;
        BlockTrailerSize = blockTrailerSize;
        BlockAlignment = blockAlignment;
        MaxBlockSize = maxBlockSize;
        HidIndexBits = hidIndexBits;
    }

    public PstFormat Format { get; }

    /// <summary>Size of a page of the node and block B-trees and of the allocation maps.</summary>
    public int PageSize { get; }

    /// <summary>Size of the PAGETRAILER at the end of a page.</summary>
    public int PageTrailerSize { get; }

    /// <summary>Bytes for entries at the start of a B-tree page (<c>rgentries</c>); the counts follow them.</summary>
    public int BtEntriesSize { get; }

    /// <summary>True when <c>cEnt</c> and <c>cEntMax</c> of a B-tree page are 16-bit values (4 KB pages).</summary>
    public bool WideEntryCounts => Format == PstFormat.Unicode4K;

    /// <summary>Size of a block ID, and of a file offset, in bytes.</summary>
    public int BidSize { get; }

    /// <summary>Size of a BREF: a block ID followed by a file offset.</summary>
    public int BrefSize => 2 * BidSize;

    public int NbtEntrySize { get; }

    public int BbtEntrySize { get; }

    public int BtEntrySize { get; }

    public int BlockTrailerSize { get; }

    /// <summary>Blocks start at, and fill, multiples of this many bytes.</summary>
    public int BlockAlignment { get; }

    /// <summary>The largest block, trailer included.</summary>
    public int MaxBlockSize { get; }

    /// <summary>The most data one block holds: 8180 (ANSI), 8176 (Unicode) or 65512 (4 KB pages).</summary>
    public int MaxBlockDataSize => MaxBlockSize - BlockTrailerSize;

    /// <summary>True when blocks can be compressed (4 KB pages).</summary>
    public bool HasCompressedBlocks => Format == PstFormat.Unicode4K;

    /// <summary>Size of the header of an SLBLOCK or SIBLOCK; Unicode adds 4 bytes of padding.</summary>
    public int SubnodeHeaderSize => Format == PstFormat.Ansi ? 4 : 8;

    /// <summary>Size of an SLENTRY: NID, data block ID and subnode block ID.</summary>
    public int SlEntrySize => 3 * BidSize;

    /// <summary>Size of an SIENTRY: NID and block ID.</summary>
    public int SiEntrySize => 2 * BidSize;

    /// <summary>
    /// Bits of a heap ID (HID) that hold the index of the item; the block index takes the 32 - 5 - this bits above
    /// it. 11 in the formats of [MS-PST], 14 with 4 KB pages.
    /// </summary>
    public int HidIndexBits { get; }

    /// <summary>The 1-based index of an item within its heap block.</summary>
    public int HidIndex(uint hid) => (int)((hid >> 5) & ((1u << HidIndexBits) - 1));

    /// <summary>The 0-based index of the heap block that holds an item.</summary>
    public int HidBlockIndex(uint hid) => (int)(hid >> (5 + HidIndexBits));

    /// <summary>The size a block takes in the file: data and trailer, rounded up to the alignment.</summary>
    public long BlockSpan(int storedSize)
    {
        long needed = (long)storedSize + BlockTrailerSize;
        return (needed + BlockAlignment - 1) / BlockAlignment * BlockAlignment;
    }

    public static FormatLayout For(PstFormat format) => format switch
    {
        PstFormat.Ansi => Ansi,
        PstFormat.Unicode => Unicode,
        _ => Unicode4K,
    };

    /// <summary>Reads a block ID or file offset of the width of this format.</summary>
    public ulong ReadId(ReadOnlySpan<byte> span) =>
        BidSize == 4 ? BinaryPrimitives.ReadUInt32LittleEndian(span)
                     : BinaryPrimitives.ReadUInt64LittleEndian(span);

    /// <summary>Reads a BREF of the width of this format.</summary>
    public Bref ReadBref(ReadOnlySpan<byte> span) =>
        new Bref(new Bid(ReadId(span)), ReadId(span.Slice(BidSize)));
}

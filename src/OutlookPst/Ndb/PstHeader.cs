using System;
using System.Buffers.Binary;
using OutlookPst.Foundation;

namespace OutlookPst.Ndb;

/// <summary>
/// The HEADER of a PST or OST file (MS-PST 2.2.2.6) with its ROOT (2.2.2.5): what the reader found in a file, or
/// what the writer is to write. The writer writes Unicode files without encoding only; the other values of
/// <see cref="Format"/> and <see cref="Encoding"/> come from files that were read.
/// </summary>
internal sealed class PstHeader
{
    /// <summary>The variant of the format.</summary>
    public PstFormat Format { get; set; } = PstFormat.Unicode;
    /// <summary>How the data blocks are encoded (<c>bCryptMethod</c>).</summary>
    public BlockEncoding Encoding { get; set; } = BlockEncoding.None;
    /// <summary>True for an OST file (an offline copy of a mailbox, <c>wMagicClient</c> "SO"), false for a PST ("SM").</summary>
    public bool IsOst { get; set; }
    /// <summary>The file format version (<c>wVer</c>): 14 or 15 for ANSI, 23 for Unicode, 36 for 4 KB pages.</summary>
    public ushort Version { get; set; } = PstConstants.VersionUnicode;
    /// <summary>The client file format version (<c>wVerClient</c>).</summary>
    public ushort ClientVersion { get; set; } = PstConstants.VersionClient;

    /// <summary>Next block BID counter (raw value, advances by 4 per block).</summary>
    public ulong BidNextB { get; set; }
    /// <summary>Next page BID counter.</summary>
    public ulong BidNextP { get; set; }
    /// <summary>Monotonic header-modification counter.</summary>
    public uint DwUnique { get; set; } = 1;
    /// <summary>Per-NID_TYPE next nidIndex counters (32 entries).</summary>
    public uint[] Rgnid { get; set; } = CreateDefaultRgnid();

    /// <summary>File size in bytes.</summary>
    public ulong IbFileEof { get; set; }
    /// <summary>Offset of the last AMap page.</summary>
    public ulong IbAMapLast { get; set; }
    /// <summary>Total free space across all AMaps.</summary>
    public ulong CbAMapFree { get; set; }
    /// <summary>Total free space across all PMaps (deprecated; written as zero).</summary>
    public ulong CbPMapFree { get; set; }
    /// <summary>Reference to the NBT root page.</summary>
    public Bref BrefNbt { get; set; }
    /// <summary>Reference to the BBT root page.</summary>
    public Bref BrefBbt { get; set; }
    /// <summary>
    /// Whether the allocation maps are valid (<c>fAMapValid</c>): 0 when they are not and must be rebuilt before
    /// space is allocated, 1 or 2 when they are.
    /// </summary>
    public byte AMapValid { get; set; } = 0x02;

    /// <summary>The default rgnid array a blank PST starts with (MS-PST 2.2.2.6).</summary>
    public static uint[] CreateDefaultRgnid()
    {
        var rgnid = new uint[32];
        for (int i = 0; i < 32; i++) rgnid[i] = 0x400;
        rgnid[(int)NidType.SearchFolder] = 0x4000;
        rgnid[(int)NidType.NormalMessage] = 0x10000;
        rgnid[(int)NidType.AssocMessage] = 0x8000;
        return rgnid;
    }
}

/// <summary>Serializes a <see cref="PstHeader"/> to its 564-byte on-disk image, including both CRCs.</summary>
internal static class HeaderWriter
{
    /// <summary>Builds the 564-byte header buffer.</summary>
    public static byte[] Serialize(PstHeader h)
    {
        if (h.Format != PstFormat.Unicode || h.Encoding != BlockEncoding.None)
            throw new NotSupportedException("Only Unicode files without block encoding are written.");

        var buffer = new byte[PstConstants.HeaderSize];
        var span = buffer.AsSpan();
        BinaryPrimitives.WriteUInt32LittleEndian(span.Slice(HeaderLayout.Magic), PstConstants.Magic);
        BinaryPrimitives.WriteUInt16LittleEndian(span.Slice(HeaderLayout.MagicClient), PstConstants.MagicClient);
        BinaryPrimitives.WriteUInt16LittleEndian(span.Slice(HeaderLayout.Version), PstConstants.VersionUnicode);
        BinaryPrimitives.WriteUInt16LittleEndian(span.Slice(HeaderLayout.ClientVersion), PstConstants.VersionClient);
        span[HeaderLayout.PlatformCreate] = PstConstants.PlatformCreate;
        span[HeaderLayout.PlatformAccess] = PstConstants.PlatformAccess;
        span.Slice(HeaderLayout.FreeMaps, 256).Fill(0xFF); // rgbFM and rgbFP, no longer used
        span[HeaderLayout.Sentinel] = 0x80;
        span[HeaderLayout.CryptMethod] = PstConstants.CryptNone;
        HeaderLayout.WriteState(span, h); // cbPMapFree stays 0, as the PMaps are no longer used
        HeaderLayout.Seal(span);
        return buffer;
    }
}

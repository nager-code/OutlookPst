using System;
using System.Buffers.Binary;
using OutlookPst.Foundation;

namespace OutlookPst.Ndb;

/// <summary>
/// Where the fields of the HEADER (MS-PST 2.2.2.6) and of its ROOT (2.2.2.5) lie, for the reader
/// (<see cref="HeaderReader"/>), the writer of new files (<see cref="HeaderWriter"/>), the change of a file in
/// place (<see cref="NdbUpdater"/>) and the report; and its two checksums. The offsets are those of the Unicode
/// header unless their name says ANSI; the 4K variant has the Unicode header.
/// </summary>
internal static class HeaderLayout
{
    /// <summary><c>dwMagic</c>, "!BDN".</summary>
    public const int Magic = 0;
    /// <summary><c>dwCRCPartial</c>.</summary>
    public const int PartialCrc = 4;
    /// <summary><c>wMagicClient</c>, "SM" or "SO".</summary>
    public const int MagicClient = 8;
    /// <summary><c>wVer</c>.</summary>
    public const int Version = 10;
    /// <summary><c>wVerClient</c>.</summary>
    public const int ClientVersion = 12;
    /// <summary><c>bPlatformCreate</c>.</summary>
    public const int PlatformCreate = 14;
    /// <summary><c>bPlatformAccess</c>.</summary>
    public const int PlatformAccess = 15;

    /// <summary><c>bidNextP</c>.</summary>
    public const int NextPageId = 32;
    /// <summary><c>dwUnique</c>.</summary>
    public const int Unique = 40;
    /// <summary><c>rgnid</c>, 32 counters of 4 bytes.</summary>
    public const int Rgnid = 44;
    /// <summary>The ROOT.</summary>
    public const int Root = 180;
    /// <summary><c>ibFileEof</c>, in the ROOT.</summary>
    public const int FileEnd = Root + 4;
    /// <summary><c>ibAMapLast</c>, in the ROOT.</summary>
    public const int LastAMap = Root + 12;
    /// <summary><c>cbAMapFree</c>, in the ROOT.</summary>
    public const int AMapFree = Root + 20;
    /// <summary><c>BREFNBT</c>, in the ROOT.</summary>
    public const int NbtRoot = Root + 36;
    /// <summary><c>BREFBBT</c>, in the ROOT.</summary>
    public const int BbtRoot = Root + 52;
    /// <summary><c>fAMapValid</c>, in the ROOT.</summary>
    public const int AMapValid = Root + 68;
    /// <summary><c>rgbFM</c> and <c>rgbFP</c>, 128 bytes each, no longer used: 0xFF.</summary>
    public const int FreeMaps = 256;
    /// <summary><c>bSentinel</c>, 0x80.</summary>
    public const int Sentinel = 512;
    /// <summary><c>bCryptMethod</c>.</summary>
    public const int CryptMethod = 513;
    /// <summary><c>bidNextB</c>.</summary>
    public const int NextBlockId = 516;
    /// <summary><c>dwCRCFull</c>.</summary>
    public const int FullCrc = 524;

    /// <summary>The bytes of the ANSI header.</summary>
    public const int AnsiSize = 512;
    /// <summary><c>bidNextB</c> of the ANSI header.</summary>
    public const int AnsiNextBlockId = 24;
    /// <summary><c>bidNextP</c> of the ANSI header.</summary>
    public const int AnsiNextPageId = 28;
    /// <summary><c>dwUnique</c> of the ANSI header.</summary>
    public const int AnsiUnique = 32;
    /// <summary><c>rgnid</c> of the ANSI header.</summary>
    public const int AnsiRgnid = 36;
    /// <summary>The ROOT of the ANSI header.</summary>
    public const int AnsiRoot = 164;
    /// <summary><c>bSentinel</c> of the ANSI header.</summary>
    public const int AnsiSentinel = 460;
    /// <summary><c>bCryptMethod</c> of the ANSI header.</summary>
    public const int AnsiCryptMethod = 461;

    // Both checksums start after wMagicClient; the partial one covers 471 bytes (in either form), the full one, of
    // the Unicode header only, 516.
    private const int CrcStart = 8;
    private const int PartialCrcLength = 471;
    private const int FullCrcLength = 516;

    /// <summary>The partial checksum of a header (<c>dwCRCPartial</c>) as its bytes give it.</summary>
    public static uint ComputePartialCrc(ReadOnlySpan<byte> header) => Crc.Compute(header.Slice(CrcStart, PartialCrcLength));

    /// <summary>The full checksum of a Unicode header (<c>dwCRCFull</c>) as its bytes give it.</summary>
    public static uint ComputeFullCrc(ReadOnlySpan<byte> header) => Crc.Compute(header.Slice(CrcStart, FullCrcLength));

    /// <summary>
    /// Writes into a Unicode header what a change of the file changes: the counters of IDs, the ROOT but for
    /// <c>cbPMapFree</c>, and <c>dwUnique</c>. The checksums are left to <see cref="Seal"/>.
    /// </summary>
    public static void WriteState(Span<byte> header, PstHeader h)
    {
        if (h.Rgnid == null || h.Rgnid.Length != 32)
            throw new ArgumentException("Rgnid must contain exactly 32 entries.", nameof(h));
        BinaryPrimitives.WriteUInt64LittleEndian(header.Slice(NextPageId), h.BidNextP);
        BinaryPrimitives.WriteUInt32LittleEndian(header.Slice(Unique), h.DwUnique);
        for (int i = 0; i < 32; i++) BinaryPrimitives.WriteUInt32LittleEndian(header.Slice(Rgnid + 4 * i), h.Rgnid[i]);
        BinaryPrimitives.WriteUInt64LittleEndian(header.Slice(FileEnd), h.IbFileEof);
        BinaryPrimitives.WriteUInt64LittleEndian(header.Slice(LastAMap), h.IbAMapLast);
        BinaryPrimitives.WriteUInt64LittleEndian(header.Slice(AMapFree), h.CbAMapFree);
        WriteBref(header.Slice(NbtRoot), h.BrefNbt);
        WriteBref(header.Slice(BbtRoot), h.BrefBbt);
        header[AMapValid] = h.AMapValid;
        BinaryPrimitives.WriteUInt64LittleEndian(header.Slice(NextBlockId), h.BidNextB);
    }

    /// <summary>Sets both checksums of a Unicode header to what its bytes give.</summary>
    public static void Seal(Span<byte> header)
    {
        BinaryPrimitives.WriteUInt32LittleEndian(header.Slice(PartialCrc), ComputePartialCrc(header));
        BinaryPrimitives.WriteUInt32LittleEndian(header.Slice(FullCrc), ComputeFullCrc(header));
    }

    private static void WriteBref(Span<byte> at, Bref bref)
    {
        BinaryPrimitives.WriteUInt64LittleEndian(at, bref.Bid.Value);
        BinaryPrimitives.WriteUInt64LittleEndian(at.Slice(8), bref.Ib);
    }
}

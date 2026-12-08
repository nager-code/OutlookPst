using System;
using System.Buffers.Binary;
using OutlookPst.Foundation;

namespace OutlookPst.Ndb;

/// <summary>Reads the HEADER and ROOT of a file (MS-PST 2.2.2.5, 2.2.2.6) in its ANSI and Unicode forms.</summary>
internal static class HeaderReader
{
    /// <summary>Bytes to read from the start of a file to have the header of any variant.</summary>
    public const int ReadSize = PstConstants.HeaderSize; // 564, the Unicode header; the ANSI one has 512

    private const int AnsiHeaderSize = 512;
    private const ushort MagicClientOst = 0x4F53; // "SO"

    public static PstHeader Read(ReadOnlySpan<byte> bytes, bool verifyChecksums)
    {
        if (bytes.Length < AnsiHeaderSize || BinaryPrimitives.ReadUInt32LittleEndian(bytes) != PstConstants.Magic)
            throw new PstFormatException("The file is not a PST or OST file: it does not start with \"!BDN\".");

        ushort magicClient = BinaryPrimitives.ReadUInt16LittleEndian(bytes.Slice(8));
        if (magicClient != PstConstants.MagicClient && magicClient != MagicClientOst)
            throw new PstFormatException($"The file is not a PST or OST file: its client signature is 0x{magicClient:X4}.");

        ushort version = BinaryPrimitives.ReadUInt16LittleEndian(bytes.Slice(10));
        PstFormat format = version switch
        {
            14 or 15 => PstFormat.Ansi,
            >= 21 and <= 23 => PstFormat.Unicode,
            36 => PstFormat.Unicode4K,
            _ => throw new PstFormatException($"The file format version {version} is not one OutlookPst reads."),
        };
        if (format != PstFormat.Ansi && bytes.Length < PstConstants.HeaderSize)
            throw new PstFormatException("The file ends within its header.");

        if (verifyChecksums)
        {
            uint partial = BinaryPrimitives.ReadUInt32LittleEndian(bytes.Slice(4));
            if (Crc.Compute(bytes.Slice(8, 471)) != partial)
                throw new PstFormatException("The header of the file is damaged: its checksum does not match.", 0);
            if (format != PstFormat.Ansi &&
                Crc.Compute(bytes.Slice(8, 516)) != BinaryPrimitives.ReadUInt32LittleEndian(bytes.Slice(524)))
                throw new PstFormatException("The header of the file is damaged: its full checksum does not match.", 0);
        }

        var header = new PstHeader
        {
            Format = format,
            IsOst = magicClient == MagicClientOst,
            Version = version,
            ClientVersion = BinaryPrimitives.ReadUInt16LittleEndian(bytes.Slice(12)),
        };

        var layout = FormatLayout.For(format);
        int rgnidOffset, rootOffset, cryptOffset;
        if (format == PstFormat.Ansi)
        {
            header.BidNextB = BinaryPrimitives.ReadUInt32LittleEndian(bytes.Slice(24));
            header.BidNextP = BinaryPrimitives.ReadUInt32LittleEndian(bytes.Slice(28));
            header.DwUnique = BinaryPrimitives.ReadUInt32LittleEndian(bytes.Slice(32));
            rgnidOffset = 36;
            rootOffset = 164;
            cryptOffset = 461;
        }
        else
        {
            header.BidNextP = BinaryPrimitives.ReadUInt64LittleEndian(bytes.Slice(32));
            header.DwUnique = BinaryPrimitives.ReadUInt32LittleEndian(bytes.Slice(40));
            header.BidNextB = BinaryPrimitives.ReadUInt64LittleEndian(bytes.Slice(516));
            rgnidOffset = 44;
            rootOffset = 180;
            cryptOffset = 513;
        }

        var rgnid = new uint[32];
        for (int i = 0; i < rgnid.Length; i++)
            rgnid[i] = BinaryPrimitives.ReadUInt32LittleEndian(bytes.Slice(rgnidOffset + 4 * i));
        header.Rgnid = rgnid;

        // ROOT: dwReserved, ibFileEof, ibAMapLast, cbAMapFree, cbPMapFree, BREFNBT, BREFBBT, fAMapValid.
        int w = layout.BidSize;
        var root = bytes.Slice(rootOffset + 4);
        header.IbFileEof = layout.ReadId(root);
        header.IbAMapLast = layout.ReadId(root.Slice(w));
        header.CbAMapFree = layout.ReadId(root.Slice(2 * w));
        header.CbPMapFree = layout.ReadId(root.Slice(3 * w));
        header.BrefNbt = layout.ReadBref(root.Slice(4 * w));
        header.BrefBbt = layout.ReadBref(root.Slice(4 * w + layout.BrefSize));
        header.AMapValid = root[4 * w + 2 * layout.BrefSize];

        byte crypt = bytes[cryptOffset];
        header.Encoding = crypt switch
        {
            0 => BlockEncoding.None,
            1 => BlockEncoding.Permute,
            2 => BlockEncoding.Cyclic,
            _ => throw new PstFormatException($"The file uses the block encoding 0x{crypt:X2}, which OutlookPst does not read."),
        };
        return header;
    }
}

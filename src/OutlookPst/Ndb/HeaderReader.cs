using System;
using System.Buffers.Binary;
using OutlookPst.Foundation;

namespace OutlookPst.Ndb;

/// <summary>Reads the HEADER and ROOT of a file (MS-PST 2.2.2.5, 2.2.2.6) in its ANSI and Unicode forms.</summary>
internal static class HeaderReader
{
    /// <summary>Bytes to read from the start of a file to have the header of any variant.</summary>
    public const int ReadSize = PstConstants.HeaderSize; // 564, the Unicode header; the ANSI one has 512

    private const ushort MagicClientOst = 0x4F53; // "SO"

    public static PstHeader Read(ReadOnlySpan<byte> bytes, bool verifyChecksums)
    {
        if (bytes.Length < HeaderLayout.AnsiSize || BinaryPrimitives.ReadUInt32LittleEndian(bytes) != PstConstants.Magic)
            throw new PstFormatException("The file is not a PST or OST file: it does not start with \"!BDN\".");

        ushort magicClient = BinaryPrimitives.ReadUInt16LittleEndian(bytes.Slice(HeaderLayout.MagicClient));
        if (magicClient != PstConstants.MagicClient && magicClient != MagicClientOst)
            throw new PstFormatException($"The file is not a PST or OST file: its client signature is 0x{magicClient:X4}.");

        ushort version = BinaryPrimitives.ReadUInt16LittleEndian(bytes.Slice(HeaderLayout.Version));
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
            if (HeaderLayout.ComputePartialCrc(bytes) != BinaryPrimitives.ReadUInt32LittleEndian(bytes.Slice(HeaderLayout.PartialCrc)))
                throw new PstFormatException("The header of the file is damaged: its checksum does not match.", 0);
            if (format != PstFormat.Ansi &&
                HeaderLayout.ComputeFullCrc(bytes) != BinaryPrimitives.ReadUInt32LittleEndian(bytes.Slice(HeaderLayout.FullCrc)))
                throw new PstFormatException("The header of the file is damaged: its full checksum does not match.", 0);
        }

        var header = new PstHeader
        {
            Format = format,
            IsOst = magicClient == MagicClientOst,
            Version = version,
            ClientVersion = BinaryPrimitives.ReadUInt16LittleEndian(bytes.Slice(HeaderLayout.ClientVersion)),
        };

        var layout = FormatLayout.For(format);
        int rgnidOffset, rootOffset, cryptOffset;
        if (format == PstFormat.Ansi)
        {
            header.BidNextB = BinaryPrimitives.ReadUInt32LittleEndian(bytes.Slice(HeaderLayout.AnsiNextBlockId));
            header.BidNextP = BinaryPrimitives.ReadUInt32LittleEndian(bytes.Slice(HeaderLayout.AnsiNextPageId));
            header.DwUnique = BinaryPrimitives.ReadUInt32LittleEndian(bytes.Slice(HeaderLayout.AnsiUnique));
            rgnidOffset = HeaderLayout.AnsiRgnid;
            rootOffset = HeaderLayout.AnsiRoot;
            cryptOffset = HeaderLayout.AnsiCryptMethod;
        }
        else
        {
            header.BidNextP = BinaryPrimitives.ReadUInt64LittleEndian(bytes.Slice(HeaderLayout.NextPageId));
            header.DwUnique = BinaryPrimitives.ReadUInt32LittleEndian(bytes.Slice(HeaderLayout.Unique));
            header.BidNextB = BinaryPrimitives.ReadUInt64LittleEndian(bytes.Slice(HeaderLayout.NextBlockId));
            rgnidOffset = HeaderLayout.Rgnid;
            rootOffset = HeaderLayout.Root;
            cryptOffset = HeaderLayout.CryptMethod;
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

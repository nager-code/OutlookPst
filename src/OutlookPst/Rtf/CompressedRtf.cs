using System;
using System.Buffers.Binary;
using OutlookPst.Foundation;

namespace OutlookPst.Rtf;

/// <summary>
/// Compressed RTF (MS-OXRTFCP), the form in which a message keeps its RTF body (PidTagRtfCompressed, 0x1009).
/// </summary>
internal static class CompressedRtf
{
    /// <summary>COMPTYPE of compressed content ("LZFu").</summary>
    private const uint Compressed = 0x75465A4C;

    /// <summary>COMPTYPE of content stored as it is ("MELA").</summary>
    private const uint Uncompressed = 0x414C454D;

    private const int HeaderSize = 16;
    private const int DictionarySize = 4096;

    /// <summary>The string the dictionary starts with (MS-OXRTFCP 2.1.2.1); the write offset starts after it.</summary>
    private static ReadOnlySpan<byte> Preload =>
        @"{\rtf1\ansi\mac\deff0\deftab720{\fonttbl;}{\f0\fnil \froman \fswiss \fmodern \fscript \fdecor MS Sans SerifSymbolArialTimes New RomanCourier{\colortbl\red0\green0\blue0"u8
        + "\r\n"u8
        + @"\par \pard\plain\f0\fs20\b\i\u\tab\tx"u8;

    /// <summary>
    /// Decompresses compressed RTF: content compressed with LZFu or stored as it is (MELA).
    /// </summary>
    /// <param name="data">The value of PidTagRtfCompressed: the 16-byte header and the content.</param>
    /// <param name="verifyChecksum">
    /// Whether the CRC of compressed content is checked. The specification requires it; turn it off only to read
    /// what is left of damaged content.
    /// </param>
    /// <param name="maxLength">
    /// The most bytes the RTF may have. A header that announces more, or content that unpacks to more, raises a
    /// <see cref="PstValueTooLargeException"/>: compressed RTF can unpack to eight times its size and more.
    /// </param>
    /// <returns>The RTF, as bytes: RTF is a text in 7-bit ASCII with escapes for other characters.</returns>
    /// <exception cref="PstFormatException">The data is not compressed RTF, or it is damaged.</exception>
    /// <exception cref="PstValueTooLargeException">The RTF is longer than <paramref name="maxLength"/>.</exception>
    public static byte[] Decompress(ReadOnlySpan<byte> data, bool verifyChecksum = true, long maxLength = 256L * 1024 * 1024)
    {
        if (maxLength < 0) throw new ArgumentOutOfRangeException(nameof(maxLength), maxLength, "The limit must not be negative.");
        if (data.Length < HeaderSize)
            throw new PstFormatException($"The compressed RTF is {data.Length} bytes long, shorter than its 16-byte header.");

        uint compSize = BinaryPrimitives.ReadUInt32LittleEndian(data);
        uint rawSize = BinaryPrimitives.ReadUInt32LittleEndian(data[4..]);
        uint compType = BinaryPrimitives.ReadUInt32LittleEndian(data[8..]);
        uint crc = BinaryPrimitives.ReadUInt32LittleEndian(data[12..]);
        // No array is longer than Array.MaxLength, whatever limit the caller sets: a RAWSIZE past it is too large
        // to read, not a size that turns negative as an int.
        long limit = Math.Min(maxLength, Array.MaxLength);
        if (rawSize > limit) throw new PstValueTooLargeException(rawSize, limit);

        // COMPSIZE counts the content and the 12 header bytes after it. Some writers add bytes after the content;
        // the content does not reach beyond the data, whatever COMPSIZE says.
        long contentLength = Math.Min((long)compSize - 12, data.Length - HeaderSize);
        if (contentLength < 0)
            throw new PstFormatException($"The compressed RTF gives its size as {compSize} bytes, less than the rest of its header.");
        var content = data.Slice(HeaderSize, (int)contentLength);

        switch (compType)
        {
            case Uncompressed:
                // Read up to RAWSIZE: the specification allows reading to the end instead, but then the padding
                // some writers add would end up in the RTF. The CRC is not checked: it must be zero.
                return content[..(int)Math.Min(rawSize, (uint)content.Length)].ToArray();
            case Compressed:
                if (verifyChecksum && Crc.Compute(content) != crc)
                    throw new PstFormatException($"The compressed RTF is damaged: its CRC is 0x{crc:X8}, the content gives 0x{Crc.Compute(content):X8}.");
                return Inflate(content, (int)rawSize, limit, verifyChecksum);
            default:
                throw new PstFormatException($"The compressed RTF has the unknown compression type 0x{compType:X8}.");
        }
    }

    private static byte[] Inflate(ReadOnlySpan<byte> content, int rawSize, long maxLength, bool strict)
    {
        Span<byte> dictionary = stackalloc byte[DictionarySize];
        Preload.CopyTo(dictionary);
        int write = Preload.Length;

        // RAWSIZE is what the header claims: start with it, but grow when the content gives more. Each byte of
        // content gives at most 8.5 bytes of RTF, so the content length bounds the RTF as well.
        var output = new byte[Math.Min(rawSize, content.Length * 9L)];
        int length = 0;
        int position = 0;
        while (true)
        {
            if (position >= content.Length) return Truncated(output, length, strict);
            byte control = content[position++];
            for (int bit = 0; bit < 8; bit++)
            {
                if ((control & (1 << bit)) == 0)
                {
                    if (position >= content.Length) return Truncated(output, length, strict);
                    byte literal = content[position++];
                    Append(ref output, ref length, literal, maxLength);
                    dictionary[write] = literal;
                    write = (write + 1) % DictionarySize;
                    continue;
                }

                if (position + 2 > content.Length) return Truncated(output, length, strict);
                int reference = BinaryPrimitives.ReadUInt16BigEndian(content[position..]);
                position += 2;
                int offset = reference >> 4;
                if (offset == write) return Result(output, length);
                int count = (reference & 0xF) + 2;
                for (int i = 0; i < count; i++)
                {
                    // A reference may reach into the bytes it writes itself, so read byte by byte.
                    byte value = dictionary[offset];
                    offset = (offset + 1) % DictionarySize;
                    Append(ref output, ref length, value, maxLength);
                    dictionary[write] = value;
                    write = (write + 1) % DictionarySize;
                }
            }
        }
    }

    /// <summary>Content without its end mark: damaged, but when the checksum is not checked, what it gave is kept.</summary>
    private static byte[] Truncated(byte[] output, int length, bool strict) => strict
        ? throw new PstFormatException("The compressed RTF is damaged: its content ends before its end mark.")
        : Result(output, length);

    private static byte[] Result(byte[] output, int length) =>
        length == output.Length ? output : output.AsSpan(0, length).ToArray();

    private static void Append(ref byte[] output, ref int length, byte value, long maxLength)
    {
        if (length == output.Length)
        {
            if (length >= maxLength) throw new PstValueTooLargeException(length + 1L, maxLength);
            Array.Resize(ref output, (int)Math.Min(Math.Max(256, (long)length * 2), Math.Min(maxLength, Array.MaxLength)));
        }
        output[length++] = value;
    }
}

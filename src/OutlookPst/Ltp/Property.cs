using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using OutlookPst.Foundation;

namespace OutlookPst.Ltp;

/// <summary>
/// A single property value destined for a Property Context. <see cref="Data"/> holds the raw
/// little-endian value bytes (for fixed types) or the encoded payload (for String/Binary).
///
/// <para>A large binary value (typically an attachment payload) can instead be supplied as a
/// <em>stream source</em> via <see cref="BinaryStream"/>: the bytes are never held in memory as a
/// single array — they are read on demand, block by block, straight to disk. Such a value is always
/// spilled to the node's subnode tree, and its byte length is known up front (<see cref="ValueLength"/>).</para>
/// </summary>
public sealed class Property
{
    /// <summary>Property id (upper 16 bits of the property tag).</summary>
    public ushort PropId { get; }
    /// <summary>Property type.</summary>
    public PropertyType Type { get; }
    /// <summary>Raw value bytes. Empty means a present-but-empty variable property (or a streamed value).</summary>
    public byte[] Data { get; }

    // When set, the value is produced on demand from a fresh stream rather than held in Data.
    internal Func<Stream>? StreamSource { get; }

    // When set, the value stays in this subnode of the node the property context is written for, as it is.
    internal Nid? ExistingSubnode { get; private init; }

    /// <summary>Byte length of the value — <see cref="Data"/>.Length, or the declared length for a streamed value.</summary>
    public long ValueLength => StreamSource != null ? field : Data.Length;

    /// <summary>Creates a property from raw value bytes.</summary>
    public Property(ushort propId, PropertyType type, byte[] data)
    {
        PropId = propId;
        Type = type;
        Data = data ?? [];
    }

    private Property(ushort propId, PropertyType type, Func<Stream> streamSource, long length)
    {
        PropId = propId;
        Type = type;
        Data = [];
        StreamSource = streamSource ?? throw new ArgumentNullException(nameof(streamSource));
        ArgumentOutOfRangeException.ThrowIfNegative(length);
        ValueLength = length;
    }

    // A value that stays where it is: in a subnode of the node whose property context is written anew.
    internal static Property InSubnode(ushort propId, PropertyType type, Nid subnode) =>
        new(propId, type, []) { ExistingSubnode = subnode };

    /// <summary>
    /// A binary property whose bytes are read on demand from the stream returned by
    /// <paramref name="open"/>. <paramref name="length"/> must equal the exact number of bytes the
    /// stream will yield. The value is streamed to disk in blocks (never fully buffered) and stored in
    /// the node's subnode tree. <paramref name="open"/> is invoked exactly once; the returned stream
    /// is read sequentially and disposed by the writer. With a length of 0 there is nothing to read,
    /// and <paramref name="open"/> is not invoked.
    /// </summary>
    public static Property BinaryStream(ushort propId, Func<Stream> open, long length) =>
        new(propId, PropertyType.Binary, open, length);

    /// <summary>A 32-bit integer property.</summary>
    public static Property Int32(ushort propId, int value) =>
        new(propId, PropertyType.Integer32, BitConverter.GetBytes(value));

    /// <summary>A 16-bit integer property.</summary>
    public static Property Int16(ushort propId, short value) =>
        new(propId, PropertyType.Integer16, BitConverter.GetBytes(value));

    /// <summary>A boolean property.</summary>
    public static Property Bool(ushort propId, bool value) =>
        new(propId, PropertyType.Boolean, [(byte)(value ? 1 : 0)]);

    /// <summary>A 64-bit integer property.</summary>
    public static Property Int64(ushort propId, long value) =>
        new(propId, PropertyType.Integer64, BitConverter.GetBytes(value));

    /// <summary>A Unicode (UTF-16LE) string property.</summary>
    public static Property Unicode(ushort propId, string value) =>
        new(propId, PropertyType.String, Encoding.Unicode.GetBytes(value ?? string.Empty));

    /// <summary>A multi-valued Unicode string property (PtypMultipleString), e.g. the categories of an item.</summary>
    public static Property MultipleUnicode(ushort propId, IReadOnlyList<string> values) =>
        new(propId, PropertyType.MultipleString, EncodeMultipleUnicode(values));

    /// <summary>
    /// Encodes the value of a multi-valued Unicode string property: a count, one offset per string
    /// (from the start of the value), then the UTF-16LE strings without terminators. MS-PST 2.3.3.4.2.
    /// </summary>
    public static byte[] EncodeMultipleUnicode(IReadOnlyList<string> values)
    {
        ArgumentNullException.ThrowIfNull(values);

        var encoded = new byte[values.Count][];
        for (int i = 0; i < values.Count; i++)
            encoded[i] = Encoding.Unicode.GetBytes(values[i] ?? string.Empty);
        return EncodeMultipleBinary(encoded);
    }

    /// <summary>
    /// Encodes the value of a multi-valued binary property (PtypMultipleBinary): a count, one offset
    /// per value (from the start of the encoded value), then the values. MS-PST 2.3.3.4.2.
    /// </summary>
    public static byte[] EncodeMultipleBinary(IReadOnlyList<byte[]> values)
    {
        ArgumentNullException.ThrowIfNull(values);

        int size = 4 + 4 * values.Count;
        for (int i = 0; i < values.Count; i++)
            size += values[i].Length;

        var data = new byte[size];
        BitConverter.GetBytes(values.Count).CopyTo(data, 0);
        int offset = 4 + 4 * values.Count;
        for (int i = 0; i < values.Count; i++)
        {
            BitConverter.GetBytes(offset).CopyTo(data, 4 + 4 * i);
            values[i].CopyTo(data, offset);
            offset += values[i].Length;
        }
        return data;
    }

    /// <summary>A binary property.</summary>
    public static Property Binary(ushort propId, byte[] value) =>
        new(propId, PropertyType.Binary, value ?? []);

    /// <summary>A FILETIME property from a UTC timestamp.</summary>
    public static Property Time(ushort propId, DateTime utc) =>
        new(propId, PropertyType.Time, BitConverter.GetBytes(utc.ToFileTimeUtc()));
}

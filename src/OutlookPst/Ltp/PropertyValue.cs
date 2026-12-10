using System;
using System.Buffers.Binary;
using System.Globalization;
using System.IO;
using System.Text;
using OutlookPst.Foundation;
using OutlookPst.Ndb;

namespace OutlookPst.Ltp;

/// <summary>
/// The value of a property, as a property context or a table row holds it. The value is held as the bytes of the
/// file and converted when one of the <c>Get</c> methods is called; each converts the types it names and throws an
/// <see cref="InvalidOperationException"/> for others. A value too large for the heap lies in a subnode and is read
/// only when asked for, also as a stream (<see cref="OpenRead"/>).
/// </summary>
public sealed class PropertyValue
{
    private readonly ReadOnlyMemory<byte> _data;
    private readonly Node _owner;
    private readonly Nid _subnode;
    private NodeData? _external;

    internal PropertyValue(PropertyTag tag, ReadOnlyMemory<byte> data, Node owner)
    {
        Tag = tag;
        _data = data;
        _owner = owner;
    }

    internal PropertyValue(PropertyTag tag, Nid subnode, Node owner)
    {
        Tag = tag;
        _owner = owner;
        _subnode = subnode;
        IsInSubnode = true;
    }

    /// <summary>The property's tag.</summary>
    public PropertyTag Tag { get; }

    /// <summary>The property's ID.</summary>
    public ushort Id => Tag.Id;

    /// <summary>The property's type.</summary>
    public PropertyType Type => Tag.Type;

    /// <summary>True when the value lies in a subnode of its node because it was too large for the heap.</summary>
    public bool IsInSubnode { get; }

    /// <summary>The length of the value in bytes.</summary>
    public long Length => IsInSubnode ? External.Length : _data.Length;

    /// <summary>The subnode that holds the value, when <see cref="IsInSubnode"/>.</summary>
    internal Nid SubnodeNid => _subnode;

    /// <summary>Opens a read-only stream over the bytes of the value.</summary>
    public Stream OpenRead() => IsInSubnode ? External.OpenRead() : new MemoryStream(_data.ToArray(), writable: false);

    /// <summary>The bytes of the value as the file stores them, for a value of any type.</summary>
    /// <exception cref="PstValueTooLargeException">The value is larger than <see cref="PstReadOptions.MaxValueLength"/>.</exception>
    public byte[] GetRawBytes() => IsInSubnode ? External.ToArray() : _data.ToArray();

    /// <summary>The value of an <see cref="PropertyType.Integer16"/> property.</summary>
    public short GetInt16() => BinaryPrimitives.ReadInt16LittleEndian(Fixed(2, PropertyType.Integer16));

    /// <summary>The value of an <see cref="PropertyType.Integer32"/> or <see cref="PropertyType.ErrorCode"/> property.</summary>
    public int GetInt32() => BinaryPrimitives.ReadInt32LittleEndian(Fixed(4, PropertyType.Integer32, PropertyType.ErrorCode));

    /// <summary>The value of an <see cref="PropertyType.Integer64"/> property.</summary>
    public long GetInt64() => BinaryPrimitives.ReadInt64LittleEndian(Fixed(8, PropertyType.Integer64));

    /// <summary>The value of a <see cref="PropertyType.Boolean"/> property.</summary>
    public bool GetBoolean() => Fixed(1, PropertyType.Boolean)[0] != 0;

    /// <summary>The value of a <see cref="PropertyType.Floating32"/> property.</summary>
    public float GetSingle() => BinaryPrimitives.ReadSingleLittleEndian(Fixed(4, PropertyType.Floating32));

    /// <summary>The value of a <see cref="PropertyType.Floating64"/> or <see cref="PropertyType.AppTime"/> property.</summary>
    public double GetDouble() => BinaryPrimitives.ReadDoubleLittleEndian(Fixed(8, PropertyType.Floating64, PropertyType.AppTime));

    /// <summary>The value of a <see cref="PropertyType.Currency"/> property.</summary>
    public decimal GetCurrency() => ToCurrency(Fixed(8, PropertyType.Currency));

    /// <summary>
    /// The value of a <see cref="PropertyType.Time"/> property, in UTC, or of an <see cref="PropertyType.AppTime"/>
    /// property, whose time zone the value does not give.
    /// </summary>
    public DateTime GetDateTime()
    {
        var span = Fixed(8, PropertyType.Time, PropertyType.AppTime);
        return Type == PropertyType.Time ? ToFileTime(span) : ToAppTime(span);
    }

    /// <summary>
    /// The value of a <see cref="PropertyType.Time"/> or <see cref="PropertyType.AppTime"/> property, or null where
    /// it is no time: a value of another size, or a number outside the times a <see cref="DateTime"/> can hold.
    /// </summary>
    internal DateTime? TryGetDateTime()
    {
        if (Type is not (PropertyType.Time or PropertyType.AppTime)) return null;
        ReadOnlySpan<byte> span;
        try
        {
            span = IsInSubnode ? External.ToArray() : _data.Span;
        }
        catch (PstFormatException)
        {
            return null;
        }
        if (span.Length != 8) return null;
        return Type == PropertyType.Time
            ? TryFileTime(span, out var fileTime) ? fileTime : null
            : TryAppTime(span, out var appTime) ? appTime : null;
    }

    /// <summary>The value of a <see cref="PropertyType.Guid"/> property.</summary>
    public Guid GetGuid() => new Guid(Fixed(16, PropertyType.Guid));

    /// <summary>
    /// The value of a <see cref="PropertyType.String"/> property, or of a <see cref="PropertyType.String8"/> property
    /// decoded with <paramref name="encoding"/> or, when none is given, <see cref="PstReadOptions.AnsiEncoding"/>.
    /// Zero characters at the end, which some writers include, are left out.
    /// </summary>
    public string GetString(Encoding? encoding = null)
    {
        Expect(PropertyType.String, PropertyType.String8);
        return DecodeString(Bytes(), Type == PropertyType.String, encoding);
    }

    /// <summary>The value of a <see cref="PropertyType.Binary"/> property or of one of the types stored as binary.</summary>
    public byte[] GetBinary()
    {
        Expect(PropertyType.Binary, PropertyType.ServerId, PropertyType.Restriction, PropertyType.RuleAction);
        return GetRawBytes();
    }

    /// <summary>
    /// The subnode an <see cref="PropertyType.Object"/> property refers to: for an attachment that is a message,
    /// the node of that message.
    /// </summary>
    public Node GetObjectNode()
    {
        var span = Fixed(8, PropertyType.Object);
        var nid = new Nid(BinaryPrimitives.ReadUInt32LittleEndian(span));
        return _owner.TryGetSubnode(nid, out var node)
            ? node
            : throw new PstFormatException($"The file is damaged: the object {Tag} of {_owner} refers to subnode {nid}, which it does not have.");
    }

    /// <summary>The values of a <see cref="PropertyType.MultipleInteger16"/> property.</summary>
    public short[] GetInt16Array() =>
        FixedArray(2, PropertyType.MultipleInteger16, static s => BinaryPrimitives.ReadInt16LittleEndian(s));

    /// <summary>The values of a <see cref="PropertyType.MultipleInteger32"/> property.</summary>
    public int[] GetInt32Array() =>
        FixedArray(4, PropertyType.MultipleInteger32, static s => BinaryPrimitives.ReadInt32LittleEndian(s));

    /// <summary>The values of a <see cref="PropertyType.MultipleInteger64"/> property.</summary>
    public long[] GetInt64Array() =>
        FixedArray(8, PropertyType.MultipleInteger64, static s => BinaryPrimitives.ReadInt64LittleEndian(s));

    /// <summary>The values of a <see cref="PropertyType.MultipleFloating32"/> property.</summary>
    public float[] GetSingleArray() =>
        FixedArray(4, PropertyType.MultipleFloating32, static s => BinaryPrimitives.ReadSingleLittleEndian(s));

    /// <summary>The values of a <see cref="PropertyType.MultipleFloating64"/> property.</summary>
    public double[] GetDoubleArray() =>
        FixedArray(8, PropertyType.MultipleFloating64, static s => BinaryPrimitives.ReadDoubleLittleEndian(s));

    /// <summary>The values of a <see cref="PropertyType.MultipleCurrency"/> property.</summary>
    public decimal[] GetCurrencyArray() => FixedArray(8, PropertyType.MultipleCurrency, ToCurrency);

    /// <summary>The values of a <see cref="PropertyType.MultipleTime"/> or <see cref="PropertyType.MultipleAppTime"/> property.</summary>
    public DateTime[] GetDateTimeArray() => Type == PropertyType.MultipleAppTime
        ? FixedArray(8, PropertyType.MultipleAppTime, ToAppTime)
        : FixedArray(8, PropertyType.MultipleTime, ToFileTime);

    /// <summary>The values of a <see cref="PropertyType.MultipleGuid"/> property.</summary>
    public Guid[] GetGuidArray() => FixedArray(16, PropertyType.MultipleGuid, static s => new Guid(s));

    /// <summary>
    /// The values of a <see cref="PropertyType.MultipleString"/> property, or of a
    /// <see cref="PropertyType.MultipleString8"/> property decoded with <paramref name="encoding"/> or
    /// <see cref="PstReadOptions.AnsiEncoding"/>.
    /// </summary>
    public string[] GetStringArray(Encoding? encoding = null)
    {
        Expect(PropertyType.MultipleString, PropertyType.MultipleString8);
        var data = Bytes();
        var ranges = SplitVariable(data);
        var result = new string[ranges.Length];
        for (int i = 0; i < ranges.Length; i++)
            result[i] = DecodeString(data.AsSpan(ranges[i]), Type == PropertyType.MultipleString, encoding);
        return result;
    }

    /// <summary>The values of a <see cref="PropertyType.MultipleBinary"/> property.</summary>
    public byte[][] GetBinaryArray()
    {
        Expect(PropertyType.MultipleBinary);
        var data = Bytes();
        var ranges = SplitVariable(data);
        var result = new byte[ranges.Length][];
        for (int i = 0; i < ranges.Length; i++)
            result[i] = data.AsSpan(ranges[i]).ToArray();
        return result;
    }

    /// <summary>
    /// The value as an object of the type that fits its <see cref="Type"/>: <see cref="short"/>, <see cref="int"/>,
    /// <see cref="long"/>, <see cref="bool"/>, <see cref="float"/>, <see cref="double"/>, <see cref="decimal"/>,
    /// <see cref="DateTime"/>, <see cref="Guid"/>, <see cref="string"/> or <see cref="byte"/>[], or an array of one
    /// of them. A type the reader does not know comes as its bytes.
    /// </summary>
    public object ToObject() => Type switch
    {
        PropertyType.Integer16 => GetInt16(),
        PropertyType.Integer32 or PropertyType.ErrorCode => GetInt32(),
        PropertyType.Integer64 => GetInt64(),
        PropertyType.Boolean => GetBoolean(),
        PropertyType.Floating32 => GetSingle(),
        PropertyType.Floating64 => GetDouble(),
        PropertyType.Currency => GetCurrency(),
        PropertyType.Time or PropertyType.AppTime => GetDateTime(),
        PropertyType.Guid => GetGuid(),
        PropertyType.String or PropertyType.String8 => GetString(),
        PropertyType.MultipleInteger16 => GetInt16Array(),
        PropertyType.MultipleInteger32 => GetInt32Array(),
        PropertyType.MultipleInteger64 => GetInt64Array(),
        PropertyType.MultipleFloating32 => GetSingleArray(),
        PropertyType.MultipleFloating64 => GetDoubleArray(),
        PropertyType.MultipleCurrency => GetCurrencyArray(),
        PropertyType.MultipleTime or PropertyType.MultipleAppTime => GetDateTimeArray(),
        PropertyType.MultipleGuid => GetGuidArray(),
        PropertyType.MultipleString or PropertyType.MultipleString8 => GetStringArray(),
        PropertyType.MultipleBinary => GetBinaryArray(),
        _ => GetRawBytes(),
    };

    /// <inheritdoc/>
    public override string ToString() => $"{Tag} ({Type}, {(IsInSubnode ? "in a subnode" : $"{_data.Length} bytes")})";

    private NodeData External =>
        _external ??= _owner.TryGetSubnode(_subnode, out var node)
            ? node.ReadData()
            : throw new PstFormatException($"The file is damaged: property {Tag} of {_owner} lies in subnode {_subnode}, which it does not have.");

    private byte[] Bytes() => IsInSubnode ? External.ToArray() : _data.ToArray();

    private ReadOnlySpan<byte> Fixed(int size, params PropertyType[] types)
    {
        Expect(types);
        var span = IsInSubnode ? External.ToArray() : _data.Span;
        if (span.Length != size)
            throw new PstFormatException($"The file is damaged: the {Type} value of {Tag} has {span.Length} bytes, not {size}.");
        return span;
    }

    private T[] FixedArray<T>(int size, PropertyType type, Func<ReadOnlySpan<byte>, T> convert)
    {
        Expect(type);
        var data = Bytes();
        if (data.Length % size != 0)
            throw new PstFormatException($"The file is damaged: the {Type} value of {Tag} does not hold whole values.");
        var result = new T[data.Length / size];
        for (int i = 0; i < result.Length; i++)
            result[i] = convert(data.AsSpan(i * size, size));
        return result;
    }

    // Multi-valued variable-size values (MS-PST 2.3.3.4.2): a count, an offset per value from the start of the
    // data, then the values; each ends where the next begins and the last at the end of the data.
    private Range[] SplitVariable(byte[] data)
    {
        if (data.Length == 0)
            return Array.Empty<Range>();
        if (data.Length < 4)
            throw new PstFormatException($"The file is damaged: the {Type} value of {Tag} is too short for its count.");
        uint count = BinaryPrimitives.ReadUInt32LittleEndian(data);
        if (count > (uint)(data.Length - 4) / 4)
            throw new PstFormatException($"The file is damaged: the {Type} value of {Tag} counts {count} values in {data.Length} bytes.");

        var ranges = new Range[count];
        int first = 4 + 4 * (int)count;
        int previous = first;
        for (int i = 0; i < ranges.Length; i++)
        {
            uint start = BinaryPrimitives.ReadUInt32LittleEndian(data.AsSpan(4 + 4 * i));
            uint end = i + 1 < ranges.Length ? BinaryPrimitives.ReadUInt32LittleEndian(data.AsSpan(8 + 4 * i)) : (uint)data.Length;
            if (start < previous || end < start || end > data.Length)
                throw new PstFormatException($"The file is damaged: the values of {Tag} overlap or leave their data.");
            ranges[i] = new Range((int)start, (int)end);
            previous = (int)start;
        }
        return ranges;
    }

    /// <summary>
    /// The value as <see cref="GetString(Encoding)"/> gives it, but at most <paramref name="maxLength"/> characters,
    /// and of a longer value only as many bytes are read as they can take. For a report, which keeps a name for each
    /// of many places, while a file can make that name as long as <see cref="PstReadOptions.MaxValueLength"/> in each
    /// of them. <paramref name="cut"/> tells whether the value is longer; it is never cut inside a surrogate pair.
    /// </summary>
    internal string GetString(Encoding? encoding, int maxLength, out bool cut)
    {
        Expect(PropertyType.String, PropertyType.String8);
        bool unicode = Type == PropertyType.String;
        // Two bytes a character in UTF-16; a character of an 8-bit code page takes up to four (UTF-8, GB18030). One
        // character more than is kept shows whether the value is longer.
        long budget = (unicode ? 2L : 4L) * (maxLength + 1L);
        string text;
        if (Length <= budget)
        {
            text = GetString(encoding);
        }
        else
        {
            var prefix = new byte[budget];
            int read;
            using (var stream = OpenRead()) read = stream.ReadAtLeast(prefix, prefix.Length, throwOnEndOfStream: false);
            text = DecodeString(prefix.AsSpan(0, read), unicode, encoding);
        }
        cut = text.Length > maxLength;
        return cut ? text.Substring(0, char.IsHighSurrogate(text[maxLength - 1]) ? maxLength - 1 : maxLength) : text;
    }

    private string DecodeString(ReadOnlySpan<byte> bytes, bool unicode, Encoding? encoding)
    {
        string text = unicode
            ? Encoding.Unicode.GetString(bytes)
            : (encoding ?? _owner.Reader.Options.AnsiEncoding).GetString(bytes);
        return text.TrimEnd('\0');
    }

    private void Expect(params PropertyType[] types)
    {
        if (Array.IndexOf(types, Type) < 0)
            throw new InvalidOperationException($"Property {Tag} is of type {Type}, not {string.Join(" or ", types)}.");
    }

    private static decimal ToCurrency(ReadOnlySpan<byte> span) => BinaryPrimitives.ReadInt64LittleEndian(span) / 10000m;

    private static DateTime ToFileTime(ReadOnlySpan<byte> span) =>
        TryFileTime(span, out var time)
            ? time
            : throw new PstFormatException($"The file is damaged: 0x{BinaryPrimitives.ReadInt64LittleEndian(span):X16} is not a time.");

    private static bool TryFileTime(ReadOnlySpan<byte> span, out DateTime time)
    {
        long ticks = BinaryPrimitives.ReadInt64LittleEndian(span);
        bool valid = ticks >= 0 && ticks <= MaxFileTime;
        time = valid ? DateTime.FromFileTimeUtc(ticks) : default;
        return valid;
    }

    private static readonly long MaxFileTime = DateTime.MaxValue.ToFileTimeUtc();

    private static DateTime ToAppTime(ReadOnlySpan<byte> span) =>
        TryAppTime(span, out var time)
            ? time
            : throw new PstFormatException($"The file is damaged: {BinaryPrimitives.ReadDoubleLittleEndian(span).ToString("R", CultureInfo.InvariantCulture)} is not a time.");

    private static bool TryAppTime(ReadOnlySpan<byte> span, out DateTime time)
    {
        double days = BinaryPrimitives.ReadDoubleLittleEndian(span);
        // DateTime.FromOADate takes days from about -657435 (year 100) to 2958465 (year 9999). It rounds to the
        // millisecond first, so a few values just below the end round to the end of the year 9999 and are refused too.
        time = default;
        if (!(days > -657435.0 && days < 2958466.0)) return false;
        try
        {
            time = DateTime.FromOADate(days);
            return true;
        }
        catch (ArgumentException)
        {
            return false;
        }
    }
}

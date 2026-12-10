using System;
using System.Buffers.Binary;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using OutlookPst.Foundation;
using OutlookPst.Ltp;

namespace OutlookPst.Messaging;

/// <summary>
/// The name of a named property: a property set and either a number (LID) or a string. Each file maps the names it
/// uses to property IDs from 0x8000 on in its own way; <see cref="NamedPropertyMap"/> holds that mapping.
/// </summary>
public readonly struct PropertyName : IEquatable<PropertyName>
{
    private PropertyName(Guid propertySet, uint lid, string? name)
    {
        PropertySet = propertySet;
        Lid = lid;
        Name = name;
    }

    /// <summary>The property set the name belongs to.</summary>
    public Guid PropertySet { get; }

    /// <summary>The number of a numeric name; zero for a string name.</summary>
    public uint Lid { get; }

    /// <summary>The string of a string name; null for a numeric name.</summary>
    public string? Name { get; }

    /// <summary>True for a string name.</summary>
    public bool IsString => Name != null;

    /// <summary>A numeric name.</summary>
    public static PropertyName FromLid(Guid propertySet, uint lid) => new PropertyName(propertySet, lid, null);

    /// <summary>A string name.</summary>
    public static PropertyName FromName(Guid propertySet, string name) =>
        new PropertyName(propertySet, 0, name ?? throw new ArgumentNullException(nameof(name)));

    /// <inheritdoc/>
    public bool Equals(PropertyName other) =>
        PropertySet == other.PropertySet && Lid == other.Lid && string.Equals(Name, other.Name, StringComparison.Ordinal);

    /// <inheritdoc/>
    public override bool Equals(object? obj) => obj is PropertyName other && Equals(other);

    /// <inheritdoc/>
    public override int GetHashCode() => HashCode.Combine(PropertySet, Lid, Name);

    /// <summary>Equality operator.</summary>
    public static bool operator ==(PropertyName a, PropertyName b) => a.Equals(b);

    /// <summary>Inequality operator.</summary>
    public static bool operator !=(PropertyName a, PropertyName b) => !a.Equals(b);

    /// <inheritdoc/>
    public override string ToString() => IsString ? $"{{{PropertySet}}}:\"{Name}\"" : $"{{{PropertySet}}}:0x{Lid:X4}";
}

/// <summary>
/// Reads the name-to-ID map of a file (MS-PST 2.4.7): which named property each property ID from 0x8000 on stands
/// for. The map is the property context of the node <see cref="Nid.NameToIdMap"/>; its entry stream gives, for each
/// ID, the property set and the number or the offset of the name in the string stream.
/// </summary>
public sealed class NamedPropertyMap
{
    /// <summary>The first property ID that stands for a named property.</summary>
    internal const ushort FirstId = 0x8000;
    private const int MaxIds = 0x8000;

    private readonly Dictionary<ushort, PropertyName> _names;
    private readonly Dictionary<PropertyName, ushort> _ids;

    private NamedPropertyMap(Dictionary<ushort, PropertyName> names, Dictionary<PropertyName, ushort> ids)
    {
        _names = names;
        _ids = ids;
    }

    /// <summary>The number of named properties the file maps.</summary>
    public int Count => _names.Count;

    /// <summary>The property IDs and the names they stand for.</summary>
    // A projection, not the backing dictionary itself: a caller cannot cast it back and add, remove or replace a
    // mapping that is then shared by everyone reading the same file.
    public IEnumerable<KeyValuePair<ushort, PropertyName>> Entries => _names.Select(static entry => entry);

    /// <summary>A map without names, for a file that has none.</summary>
    public static NamedPropertyMap Empty { get; } =
        new NamedPropertyMap(new Dictionary<ushort, PropertyName>(), new Dictionary<PropertyName, ushort>());

    /// <summary>Reads the map from the property context of the name-to-ID map node.</summary>
    public static NamedPropertyMap Read(PropertyContext map)
    {
        if (map == null) throw new ArgumentNullException(nameof(map));
        return Read(Stream(map, PropertyTags.NameidStreamGuid),
            Stream(map, PropertyTags.NameidStreamEntry),
            Stream(map, PropertyTags.NameidStreamString));
    }

    // The three streams of the map (MS-PST 2.4.7): the GUIDs, the NAMEID entries and the string names.
    internal static NamedPropertyMap Read(byte[] guids, byte[] entries, byte[] strings)
    {
        if (guids.Length % 16 != 0 || entries.Length % 8 != 0)
            throw new PstFormatException("The file is damaged: the streams of its name-to-ID map do not hold whole entries.");

        // There are at most 0x8000 IDs, whatever number of entries the stream holds.
        int capacity = Math.Min(entries.Length / 8, MaxIds);
        var names = new Dictionary<ushort, PropertyName>(capacity);
        var ids = new Dictionary<PropertyName, ushort>(capacity);
        // A name is read once from its place in the string stream, however many entries name it, and the names read
        // may take no more than the stream holds: names that overlap would let 32768 entries make as many strings as
        // long as the stream, gigabytes out of a stream of a megabyte.
        var read = new Dictionary<uint, string>();
        long unread = strings.Length;
        for (int offset = 0; offset < entries.Length; offset += 8)
        {
            // NAMEID (MS-PST 2.4.7.1): dwPropertyID, then N in bit 0 and wGuid above it, then wPropIdx.
            var e = entries.AsSpan(offset, 8);
            uint propertyId = BinaryPrimitives.ReadUInt32LittleEndian(e);
            ushort guidAndKind = BinaryPrimitives.ReadUInt16LittleEndian(e.Slice(4));
            ushort index = BinaryPrimitives.ReadUInt16LittleEndian(e.Slice(6));
            if (index >= 0x8000)
                throw new PstFormatException($"The file is damaged: its name-to-ID map gives the index {index}.");

            var set = PropertySet(guidAndKind >> 1, guids);
            PropertyName name;
            if ((guidAndKind & 1) == 0)
            {
                name = PropertyName.FromLid(set, propertyId);
            }
            else
            {
                if (!read.TryGetValue(propertyId, out string? text))
                {
                    text = ReadName(strings, propertyId, ref unread);
                    read.Add(propertyId, text);
                }
                name = PropertyName.FromName(set, text);
            }
            ushort id = (ushort)(FirstId + index);
            // An ID stands for the first name the map gives it: a name given an ID that is taken does not lead to it.
            if (names.TryAdd(id, name)) ids.TryAdd(name, id);
        }
        return new NamedPropertyMap(names, ids);
    }

    /// <summary>Gets the name a property ID stands for.</summary>
    public bool TryGetName(ushort id, out PropertyName name) => _names.TryGetValue(id, out name);

    /// <summary>Gets the property ID the file uses for a name.</summary>
    public bool TryGetId(PropertyName name, out ushort id) => _ids.TryGetValue(name, out id);

    private static byte[] Stream(PropertyContext map, ushort id)
    {
        if (!map.TryGetValue(id, out var value))
            return Array.Empty<byte>();
        if (value.Type != PropertyType.Binary)
            throw new PstFormatException($"The file is damaged: stream 0x{id:X4} of its name-to-ID map is of type {value.Type}, not binary.");
        return value.GetBinary();
    }

    // wGuid: 1 is PS_MAPI, 2 PS_PUBLIC_STRINGS, from 3 on the GUID at (wGuid - 3) * 16 in the GUID stream.
    private static Guid PropertySet(int index, byte[] guids)
    {
        switch (index)
        {
            case 0:
                return Guid.Empty;
            case 1:
                return PropertySets.Mapi;
            case 2:
                return PropertySets.PublicStrings;
            default:
                long offset = (long)(index - 3) * 16;
                if (offset + 16 > guids.Length)
                    throw new PstFormatException($"The file is damaged: its name-to-ID map refers to property set {index}, which it does not list.");
                return new Guid(guids.AsSpan((int)offset, 16));
        }
    }

    // A name in the string stream (MS-PST 2.4.7.4): its length in bytes, then the name in UTF-16LE. Each name has a
    // place of its own in the stream; what is read is counted against what the stream holds (see Read).
    private static string ReadName(byte[] strings, uint offset, ref long unread)
    {
        if (offset > (uint)strings.Length - 4 || strings.Length < 4)
            throw new PstFormatException("The file is damaged: its name-to-ID map refers to a name outside its string stream.");
        uint length = BinaryPrimitives.ReadUInt32LittleEndian(strings.AsSpan((int)offset));
        if (length > (uint)strings.Length - offset - 4)
            throw new PstFormatException("The file is damaged: a name of its name-to-ID map runs past its string stream.");
        unread -= 4 + (long)length;
        if (unread < 0)
            throw new PstFormatException("The file is damaged: the names of its name-to-ID map overlap.");
        return Encoding.Unicode.GetString(strings, (int)offset + 4, (int)length);
    }
}

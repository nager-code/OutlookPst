using System;
using System.Collections.Generic;
using System.Text;
using OutlookPst.Foundation;

namespace OutlookPst.Messaging;

/// <summary>
/// Store-wide registry that assigns NPIDs (≥ 0x8000) to named properties and serializes the three
/// streams of the Name-to-ID map (MS-PST 2.4.7): the Entry stream (NAMEID records), the GUID stream,
/// and the String stream. One registry per store; the same (set, id) always resolves to one NPID.
/// </summary>
internal sealed class NamedPropertyRegistry
{

    /// <summary>Recommended hash-bucket count (MS-PST 2.4.7.4); readers MUST read the stored value.</summary>
    public const int BucketCount = 251;

    private struct Entry
    {
        public uint DwPropertyId; // Entry stream: numeric id, or string-stream offset when IsString
        public uint BucketKey;    // Bucket hash key: numeric id, or CRC32 of the name when IsString
        public ushort GuidIndex;  // 1=PS_MAPI, 2=PS_PUBLIC_STRINGS, >=3 -> GUID stream
        public bool IsString;
        public ushort PropIdx;    // wPropIdx: the property ID is 0x8000 + PropIdx
    }

    private readonly List<Entry> _entries = new List<Entry>();
    private readonly List<Guid> _guids = new List<Guid>();              // custom GUIDs (wGuid >= 3)
    private readonly List<byte> _stringStream = new List<byte>();
    private readonly Dictionary<(Guid, uint), ushort> _numericCache = new Dictionary<(Guid, uint), ushort>();
    private readonly Dictionary<(Guid, string), ushort> _stringCache = new Dictionary<(Guid, string), ushort>();
    private int _nextPropIdx;
    private int _takenOver;

    /// <summary>Creates an empty registry, for a new store.</summary>
    public NamedPropertyRegistry()
    {
    }

    /// <summary>
    /// Creates a registry that holds the names of an existing file under the IDs that file gives them, so that
    /// properties copied from it keep their meaning. Names added later get IDs after the highest one taken over.
    /// </summary>
    public static NamedPropertyRegistry From(NamedPropertyMap map)
    {
        if (map == null) throw new ArgumentNullException(nameof(map));
        var registry = new NamedPropertyRegistry();
        var entries = new List<KeyValuePair<ushort, PropertyName>>(map.Entries);
        entries.Sort(static (a, b) => a.Key.CompareTo(b.Key));
        foreach (var (id, name) in entries)
        {
            ushort index = (ushort)(id - NamedPropertyMap.FirstId);
            if (name.IsString) registry.AddString(name.PropertySet, name.Name!, index);
            else registry.AddNumeric(name.PropertySet, name.Lid, index);
        }
        registry._takenOver = registry._entries.Count;
        return registry;
    }

    /// <summary>The number of names the registry holds.</summary>
    public int Count => _entries.Count;

    /// <summary>True when names were added to those taken over with <see cref="From"/>, or to an empty registry.</summary>
    public bool HasNewNames => _entries.Count > _takenOver;

    // At most what the name-to-ID map of these names takes in a file: its property context with the GUID, entry
    // and string streams, an entry of 8 bytes in a bucket for each name, and the buckets, counted twice for the
    // room a heap or a block may leave unused.
    internal long EncodedBytes =>
        16L * 1024 + 2 * (16L * _guids.Count + 16L * _entries.Count + _stringStream.Count + 32L * BucketCount);

    /// <summary>Resolves a named property to its NPID, assigning a new one on first use.</summary>
    public ushort Resolve(NamedProperty named)
    {
        if (named.Lid.HasValue) return ResolveNumeric(named.Set, named.Lid.Value);
        return ResolveString(named.Set, named.Name ?? string.Empty);
    }

    private ushort ResolveNumeric(Guid set, uint lid)
    {
        if (_numericCache.TryGetValue((set, lid), out var existing)) return existing;
        return AddNumeric(set, lid, NextIndex());
    }

    private ushort ResolveString(Guid set, string name)
    {
        if (_stringCache.TryGetValue((set, name), out var existing)) return existing;
        return AddString(set, name, NextIndex());
    }

    private ushort NextIndex()
    {
        if (_nextPropIdx >= NamedPropertyMap.FirstId)
            throw new NotSupportedException("The store has no property IDs left for another named property.");
        return (ushort)_nextPropIdx;
    }

    private ushort AddNumeric(Guid set, uint lid, ushort index)
    {
        ushort npid = (ushort)(NamedPropertyMap.FirstId + index);
        _entries.Add(new Entry { DwPropertyId = lid, BucketKey = lid, GuidIndex = GuidIndex(set), IsString = false, PropIdx = index });
        _numericCache.TryAdd((set, lid), npid);
        _nextPropIdx = Math.Max(_nextPropIdx, index + 1);
        return npid;
    }

    private ushort AddString(Guid set, string name, ushort index)
    {
        uint offset = (uint)_stringStream.Count;
        byte[] nameBytes = Encoding.Unicode.GetBytes(name);
        AppendUInt32(_stringStream, (uint)nameBytes.Length);
        _stringStream.AddRange(nameBytes);
        while (_stringStream.Count % 4 != 0) _stringStream.Add(0); // 4-byte alignment

        ushort npid = (ushort)(NamedPropertyMap.FirstId + index);
        _entries.Add(new Entry
        {
            DwPropertyId = offset,                 // Entry stream points at the string
            BucketKey = Crc.Compute(nameBytes),    // bucket hashes by CRC32 of the name
            GuidIndex = GuidIndex(set),
            IsString = true,
            PropIdx = index,
        });
        _stringCache.TryAdd((set, name), npid);
        _nextPropIdx = Math.Max(_nextPropIdx, index + 1);
        return npid;
    }

    private ushort GuidIndex(Guid set)
    {
        if (set == Guid.Empty) return 0; // wGuid 0: no property set
        if (set == PropertySets.Mapi) return 1;
        if (set == PropertySets.PublicStrings) return 2;
        int pos = _guids.IndexOf(set);
        if (pos < 0) { _guids.Add(set); pos = _guids.Count - 1; }
        return (ushort)(pos + 3);
    }

    /// <summary>The GUID stream (PidTagNameidStreamGuid, 0x0002).</summary>
    public byte[] GuidStream()
    {
        var buffer = new byte[_guids.Count * 16];
        for (int i = 0; i < _guids.Count; i++)
            _guids[i].ToByteArray().CopyTo(buffer, i * 16);
        return buffer;
    }

    /// <summary>The Entry stream (PidTagNameidStreamEntry, 0x0003): one 8-byte NAMEID per property.</summary>
    public byte[] EntryStream()
    {
        var buffer = new byte[_entries.Count * 8];
        var w = new SpanWriter(buffer);
        for (int i = 0; i < _entries.Count; i++)
        {
            var e = _entries[i];
            w.WriteUInt32(e.DwPropertyId);
            w.WriteUInt16((ushort)((e.GuidIndex << 1) | (e.IsString ? 1 : 0)));
            w.WriteUInt16(e.PropIdx); // wPropIdx (NPID = 0x8000 + wPropIdx)
        }
        return buffer;
    }

    /// <summary>The String stream (PidTagNameidStreamString, 0x0004).</summary>
    public byte[] StringStream() => _stringStream.ToArray();

    /// <summary>
    /// The non-empty hash buckets, keyed by bucket index (property id = 0x1000 + index). Each value
    /// is a flat array of 8-byte bucket NAMEID records (key + (wGuid&lt;&lt;1|N) + wPropIdx).
    /// </summary>
    public IEnumerable<KeyValuePair<int, byte[]>> Buckets()
    {
        var map = new Dictionary<int, List<byte>>();
        for (int i = 0; i < _entries.Count; i++)
        {
            var e = _entries[i];
            ushort guidField = (ushort)((e.GuidIndex << 1) | (e.IsString ? 1 : 0));
            int bucket = (int)((e.BucketKey ^ guidField) % BucketCount);
            if (!map.TryGetValue(bucket, out var list)) { list = new List<byte>(); map[bucket] = list; }
            AppendUInt32(list, e.BucketKey);
            list.Add((byte)guidField); list.Add((byte)(guidField >> 8));
            list.Add((byte)e.PropIdx); list.Add((byte)(e.PropIdx >> 8)); // wPropIdx
        }
        foreach (var kv in map)
            yield return new KeyValuePair<int, byte[]>(kv.Key, kv.Value.ToArray());
    }

    private static void AppendUInt32(List<byte> dest, uint value)
    {
        dest.Add((byte)value);
        dest.Add((byte)(value >> 8));
        dest.Add((byte)(value >> 16));
        dest.Add((byte)(value >> 24));
    }
}

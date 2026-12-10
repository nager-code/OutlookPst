using System.Buffers.Binary;
using System.Text;
using OutlookPst.Foundation;
using OutlookPst.Messaging;

namespace OutlookPst.Tests;

/// <summary>The name-to-ID map (MS-PST 2.4.7), read straight from its three streams.</summary>
public sealed class NamedPropertyMapTests
{
    // One NAMEID entry: a string name at the given offset, under property index (id - 0x8000).
    private static byte[] Entries(params (ushort Id, uint Offset)[] names)
    {
        var e = new byte[names.Length * 8];
        for (int i = 0; i < names.Length; i++)
        {
            BinaryPrimitives.WriteUInt32LittleEndian(e.AsSpan(i * 8), names[i].Offset);
            BinaryPrimitives.WriteUInt16LittleEndian(e.AsSpan(i * 8 + 4), (1 << 1) | 1); // PS_MAPI, string name
            BinaryPrimitives.WriteUInt16LittleEndian(e.AsSpan(i * 8 + 6), (ushort)(names[i].Id - 0x8000));
        }
        return e;
    }

    // A string stream holding one name at offset 0: its byte length, then the name in UTF-16LE.
    private static byte[] OneName(string name)
    {
        byte[] text = Encoding.Unicode.GetBytes(name);
        var s = new byte[4 + text.Length];
        BinaryPrimitives.WriteUInt32LittleEndian(s, (uint)text.Length);
        text.CopyTo(s, 4);
        return s;
    }

    [Fact]
    public void Entries_that_name_the_same_offset_share_one_decoded_string()
    {
        // 20000 entries, each under its own ID, all pointing at the one name at offset 0.
        const int count = 20_000;
        var entries = Entries(Enumerable.Range(0, count).Select(i => ((ushort)(0x8000 + i), 0u)).ToArray());
        var map = NamedPropertyMap.Read([], entries, OneName("Keywords"));

        Assert.Equal(count, map.Count);
        string? first = null;
        foreach (var (_, name) in map.Entries)
        {
            Assert.Equal("Keywords", name.Name);
            if (first == null) first = name.Name;
            else Assert.True(ReferenceEquals(first, name.Name), "each entry keeps its own copy of the name");
        }
    }

    [Fact]
    public void A_name_outside_the_string_stream_is_damage()
    {
        var entries = Entries((0x8000, 0x10000));
        Assert.Throws<PstFormatException>(() => NamedPropertyMap.Read([], entries, OneName("x")));
    }
}

using OutlookPst.Ndb;
using OutlookPst.Tests.Support;

namespace OutlookPst.Tests;

/// <summary>
/// ANSI files and encoded blocks. OutlookPst writes neither, so the tests write a file with OutlookPst and rewrite its
/// node database in the other format or encoding (<see cref="NdbRewriter"/>); the result must read exactly like the
/// original. XstReader reads the rewritten files too, so the rewriter is checked by a reader that is not OutlookPst's.
/// </summary>
public sealed class FormatAndEncodingTests : IDisposable
{
    private readonly TempDirectory _dir = new();

    public void Dispose() => _dir.Dispose();

    public static TheoryData<PstFormat, BlockEncoding> Variants => new()
    {
        { PstFormat.Unicode, BlockEncoding.None },
        { PstFormat.Unicode, BlockEncoding.Permute },
        { PstFormat.Unicode, BlockEncoding.Cyclic },
        { PstFormat.Ansi, BlockEncoding.None },
        { PstFormat.Ansi, BlockEncoding.Permute },
        { PstFormat.Ansi, BlockEncoding.Cyclic },
    };

    [Theory]
    [MemberData(nameof(Variants))]
    public void A_rewritten_store_reads_like_the_original(PstFormat format, BlockEncoding encoding)
    {
        var original = _dir.File("mixed.pst");
        SampleStores.WriteMixed(original);
        var rewritten = _dir.File($"mixed-{format}-{encoding}.pst");
        NdbRewriter.Rewrite(original, rewritten, format, encoding);

        AssertReadsLike(original, rewritten, format, encoding);
    }

    [Theory]
    [InlineData(PstFormat.Ansi, BlockEncoding.Cyclic)]
    [InlineData(PstFormat.Unicode, BlockEncoding.Permute)]
    public void A_rewritten_large_store_reads_like_the_original(PstFormat format, BlockEncoding encoding)
    {
        var original = _dir.File("large.pst");
        SampleStores.WriteLarge(original);
        var rewritten = _dir.File($"large-{format}-{encoding}.pst");
        NdbRewriter.Rewrite(original, rewritten, format, encoding);

        AssertReadsLike(original, rewritten, format, encoding);
    }

    [Theory]
    [InlineData(PstFormat.Ansi, BlockEncoding.Cyclic)]
    [InlineData(PstFormat.Ansi, BlockEncoding.None)]
    [InlineData(PstFormat.Unicode, BlockEncoding.None)]
    public async Task A_mailbox_of_the_Enron_corpus_reads_the_same_in_another_format(PstFormat format, BlockEncoding encoding)
    {
        var original = await TestFiles.EnronSouth();
        var rewritten = _dir.File($"south-{format}-{encoding}.pst");
        NdbRewriter.Rewrite(original, rewritten, format, encoding);

        AssertReadsLike(original, rewritten, format, encoding);
    }

    [Fact]
    public void The_default_options_decode_8_bit_strings_as_Windows_1252()
    {
        Assert.Equal(1252, PstReadOptions.Default.AnsiEncoding.CodePage);
        Assert.Equal(1252, new PstReadOptions().AnsiEncoding.CodePage);
    }

    [Fact]
    public void Permutation_follows_the_table_of_the_specification()
    {
        // mpbbCrypt of MS-PST 5.1: its first table maps 0 to 0x41, 1 to 0x36 and 0xFF to 0x3D.
        byte[] data = [0x00, 0x01, 0xFF];
        BlockCodec.Encode(data, BlockEncoding.Permute, bid: 0);
        Assert.Equal(new byte[] { 0x41, 0x36, 0x3D }, data);
        BlockCodec.Decode(data, BlockEncoding.Permute, bid: 0);
        Assert.Equal(new byte[] { 0x00, 0x01, 0xFF }, data);
    }

    [Theory]
    [InlineData(BlockEncoding.Permute)]
    [InlineData(BlockEncoding.Cyclic)]
    public void Encoding_and_decoding_restore_every_byte(BlockEncoding encoding)
    {
        var original = new byte[8192];
        new Random(7).NextBytes(original);
        for (int i = 0; i < 256; i++)
            original[i] = (byte)i;

        foreach (ulong bid in new ulong[] { 0, 4, 0x1234_5678, 0xFFFF_FFFF, 0x1_0000_0004 })
        {
            var data = (byte[])original.Clone();
            BlockCodec.Encode(data, encoding, bid);
            Assert.NotEqual(original, data);
            BlockCodec.Decode(data, encoding, bid);
            Assert.Equal(original, data);
        }
    }

    [Fact]
    public void Cyclic_encoding_depends_on_the_low_32_bits_of_the_block_ID()
    {
        var a = new byte[64];
        var b = new byte[64];
        var c = new byte[64];
        BlockCodec.Encode(a, BlockEncoding.Cyclic, bid: 0x0000_0001_0000_0008);
        BlockCodec.Encode(b, BlockEncoding.Cyclic, bid: 0x0000_0002_0000_0008);
        BlockCodec.Encode(c, BlockEncoding.Cyclic, bid: 0x0000_0001_0000_000C);
        Assert.Equal(a, b);
        Assert.NotEqual(a, c);
    }

    [Fact]
    public void No_encoding_leaves_the_bytes_as_they_are()
    {
        byte[] data = [1, 2, 3];
        BlockCodec.Encode(data, BlockEncoding.None, bid: 8);
        BlockCodec.Decode(data, BlockEncoding.None, bid: 8);
        Assert.Equal(new byte[] { 1, 2, 3 }, data);
    }

    private static void AssertReadsLike(string original, string rewritten, PstFormat format, BlockEncoding encoding)
    {
        List<string> expected;
        using (var pst = PstFile.Open(original))
            expected = PstWalker.Walk(pst);

        using (var pst = PstFile.Open(rewritten))
        {
            Assert.Equal(format, pst.Format);
            Assert.Equal(encoding, pst.Encoding);
            Assert.Equal(format == PstFormat.Ansi ? 14 : 23, pst.Header.Version);
            var actual = PstWalker.Walk(pst);
            Assert.Equal(expected.Count, actual.Count);
            for (int i = 0; i < expected.Count; i++)
                Assert.True(expected[i] == actual[i], $"Line {i} differs.\nOriginal:  {expected[i]}\nRewritten: {actual[i]}");
        }

        // The rewriter itself, checked by a reader that is not OutlookPst's.
        SnapshotAssert.Equal(XstSnapshot.Read(original).Folders, XstSnapshot.Read(rewritten).Folders);
    }
}

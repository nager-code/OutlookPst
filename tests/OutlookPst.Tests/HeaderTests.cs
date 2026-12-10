using System.Buffers.Binary;
using OutlookPst.Foundation;
using OutlookPst.Ndb;

namespace OutlookPst.Tests;

/// <summary>The HEADER and ROOT of a Unicode file (MS-PST 2.2.2.6, 2.2.2.5) as the writer writes them.</summary>
public sealed class HeaderTests
{
    [Fact]
    public void A_header_is_written_where_the_specification_places_its_fields_and_read_back()
    {
        var written = new PstHeader
        {
            BidNextB = 0x1111_2222_3333_4444,
            BidNextP = 0x5555_6666_7777_8888,
            DwUnique = 0x9999_AAAA,
            Rgnid = Enumerable.Range(0, 32).Select(i => 0x10000u + (uint)i).ToArray(),
            IbFileEof = 0x0102_0304_0506_0708,
            IbAMapLast = 0x1112_1314_1516_1718,
            CbAMapFree = 0x2122_2324_2526_2728,
            BrefNbt = new Bref(new Bid(0x3132_3334_3536_3738), 0x4142_4344_4546_4748),
            BrefBbt = new Bref(new Bid(0x5152_5354_5556_5758), 0x6162_6364_6566_6768),
        };
        var bytes = HeaderWriter.Serialize(written);

        // Where MS-PST 2.2.2.6 places each field of the Unicode header, counted here on its own.
        ulong U64(int at) => BinaryPrimitives.ReadUInt64LittleEndian(bytes.AsSpan(at));
        uint U32(int at) => BinaryPrimitives.ReadUInt32LittleEndian(bytes.AsSpan(at));
        ushort U16(int at) => BinaryPrimitives.ReadUInt16LittleEndian(bytes.AsSpan(at));
        Assert.Equal(564, bytes.Length);
        Assert.Equal("!BDN"u8.ToArray(), bytes[..4]);
        Assert.Equal("SM"u8.ToArray(), bytes[8..10]);
        Assert.Equal(23, U16(10));
        Assert.Equal(19, U16(12));
        Assert.Equal(0x5555_6666_7777_8888ul, U64(32));
        Assert.Equal(0x9999_AAAAu, U32(40));
        for (int i = 0; i < 32; i++) Assert.Equal(0x10000u + (uint)i, U32(44 + 4 * i));
        Assert.Equal(0x0102_0304_0506_0708ul, U64(184));
        Assert.Equal(0x1112_1314_1516_1718ul, U64(192));
        Assert.Equal(0x2122_2324_2526_2728ul, U64(200));
        Assert.Equal(0ul, U64(208)); // cbPMapFree
        Assert.Equal(0x3132_3334_3536_3738ul, U64(216));
        Assert.Equal(0x4142_4344_4546_4748ul, U64(224));
        Assert.Equal(0x5152_5354_5556_5758ul, U64(232));
        Assert.Equal(0x6162_6364_6566_6768ul, U64(240));
        Assert.Equal(0x02, bytes[248]); // fAMapValid
        Assert.All(bytes[256..512], b => Assert.Equal(0xFF, b)); // rgbFM, rgbFP
        Assert.Equal(0x80, bytes[512]);
        Assert.Equal(0x00, bytes[513]); // no block encoding
        Assert.Equal(0x1111_2222_3333_4444ul, U64(516));
        Assert.Equal(Crc.Compute(bytes.AsSpan(8, 471)), U32(4));
        Assert.Equal(Crc.Compute(bytes.AsSpan(8, 516)), U32(524));

        var read = HeaderReader.Read(bytes, verifyChecksums: true);
        Assert.Equal(PstFormat.Unicode, read.Format);
        Assert.Equal(BlockEncoding.None, read.Encoding);
        Assert.False(read.IsOst);
        Assert.Equal(written.BidNextB, read.BidNextB);
        Assert.Equal(written.BidNextP, read.BidNextP);
        Assert.Equal(written.DwUnique, read.DwUnique);
        Assert.Equal(written.Rgnid, read.Rgnid);
        Assert.Equal(written.IbFileEof, read.IbFileEof);
        Assert.Equal(written.IbAMapLast, read.IbAMapLast);
        Assert.Equal(written.CbAMapFree, read.CbAMapFree);
        Assert.Equal(written.BrefNbt, read.BrefNbt);
        Assert.Equal(written.BrefBbt, read.BrefBbt);
        Assert.Equal(written.AMapValid, read.AMapValid);
    }
}

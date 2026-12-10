using System.Buffers.Binary;
using System.Text;
using OutlookPst.Foundation;
using OutlookPst.Rtf;

namespace OutlookPst.Tests;

/// <summary>Compressed RTF (MS-OXRTFCP) and the HTML and text encapsulated in RTF (MS-OXRTFEX).</summary>
public sealed class RtfTests
{
    /// <summary>MS-OXRTFCP 3.1.1, "Example 1: Simple Compressed RTF".</summary>
    internal static readonly byte[] SimpleExample = Convert.FromHexString(
        "2d0000002b0000004c5a4675f1c5c7a7" +
        "03000a007263706731323542320af320" +
        "68656c090020627705b06c647d0a800f" +
        "a0");

    /// <summary>MS-OXRTFCP 3.1.2, "Example 2: Reading a Token from the Dictionary that Crosses WritePosition".</summary>
    private static readonly byte[] CrossingExample = Convert.FromHexString(
        "1a0000001c0000004c5a4675e2d44b51" +
        "410004205758595a0d6e7d010eb0");

    [Fact]
    public void Decompresses_the_examples_of_the_specification()
    {
        Assert.Equal("{\\rtf1\\ansi\\ansicpg1252\\pard hello world}\r\n", Encoding.ASCII.GetString(CompressedRtf.Decompress(SimpleExample)));
        Assert.Equal("{\\rtf1 WXYZWXYZWXYZWXYZWXYZ}", Encoding.ASCII.GetString(CompressedRtf.Decompress(CrossingExample)));
    }

    [Fact]
    public void Reads_uncompressed_content_up_to_its_size()
    {
        var rtf = "{\\rtf1 plain}"u8.ToArray();
        var data = Uncompressed(rtf, padding: 5);
        Assert.Equal(rtf, CompressedRtf.Decompress(data));

        // The CRC of uncompressed content is not checked: it must be zero, but a reader must not reject it.
        BinaryPrimitives.WriteUInt32LittleEndian(data.AsSpan(12), 0xDEADBEEF);
        Assert.Equal(rtf, CompressedRtf.Decompress(data));
    }

    [Fact]
    public void Rejects_damaged_content()
    {
        // A wrong CRC.
        var data = (byte[])SimpleExample.Clone();
        data[20] ^= 0x01;
        var crc = Assert.Throws<PstFormatException>(() => CompressedRtf.Decompress(data));
        Assert.Contains("CRC", crc.Message);
        // Without the check, the content is read as it is.
        Assert.NotEmpty(CompressedRtf.Decompress(data, verifyChecksum: false));

        // An unknown compression type and a header too short.
        data = (byte[])SimpleExample.Clone();
        data[8] = (byte)'X';
        Assert.Throws<PstFormatException>(() => CompressedRtf.Decompress(data));
        Assert.Throws<PstFormatException>(() => CompressedRtf.Decompress(SimpleExample.AsSpan(0, 15)));

        // Content without its end mark: rejected, or read up to where it ends.
        var truncated = SimpleExample.AsSpan(0, SimpleExample.Length - 3).ToArray();
        BinaryPrimitives.WriteUInt32LittleEndian(truncated, (uint)truncated.Length - 4);
        BinaryPrimitives.WriteUInt32LittleEndian(truncated.AsSpan(12), Crc.Compute(truncated.AsSpan(16)));
        Assert.Contains("end mark", Assert.Throws<PstFormatException>(() => CompressedRtf.Decompress(truncated)).Message);
        Assert.StartsWith("{\\rtf1\\ansi\\ansicpg1252\\pard hello", Encoding.ASCII.GetString(CompressedRtf.Decompress(truncated, verifyChecksum: false)));
    }

    [Fact]
    public void Keeps_to_the_length_limit()
    {
        // A header that claims more than the limit is rejected before anything is allocated.
        var ex = Assert.Throws<PstValueTooLargeException>(() => CompressedRtf.Decompress(SimpleExample, maxLength: 0x2A));
        Assert.Equal(0x2B, ex.Length);

        // Content that unpacks to more than its header claims stops at the limit, too: a run of 16 references of
        // 17 bytes each, after a header that claims one byte.
        var content = new List<byte>();
        content.Add(0); // eight literals
        content.AddRange("ABCDEFGH"u8.ToArray());
        int write = 207 + 8;
        for (int run = 0; run < 2; run++)
        {
            content.Add(0xFF);
            for (int i = 0; i < 8; i++)
            {
                int reference = (207 << 4) | 0xF; // 17 bytes from the start of the literals
                content.Add((byte)(reference >> 8));
                content.Add((byte)reference);
                write = (write + 17) % 4096;
            }
        }
        content.Add(0x01);
        content.Add((byte)(write >> 4));
        content.Add((byte)(write << 4));
        var data = Compressed(content.ToArray(), rawSize: 1);
        Assert.Equal(8 + 16 * 17, CompressedRtf.Decompress(data).Length);
        Assert.Throws<PstValueTooLargeException>(() => CompressedRtf.Decompress(data, maxLength: 100));
    }

    [Fact]
    public void Finds_the_encapsulation_in_the_first_ten_tokens()
    {
        Assert.Equal(EncapsulatedFormat.Html, RtfEncapsulation.Detect(@"{\rtf1\ansi\ansicpg1252\fromhtml1 \deff0{\fonttbl}"u8));
        Assert.Equal(EncapsulatedFormat.PlainText, RtfEncapsulation.Detect(@"{\rtf1\ansi\ansicpg1252\fromtext \fbidis \deff0"u8));
        Assert.Equal(EncapsulatedFormat.None, RtfEncapsulation.Detect(@"{\rtf1\ansi\deff0{\fonttbl}hello}"u8));
        // Only \fromhtml1 counts.
        Assert.Equal(EncapsulatedFormat.None, RtfEncapsulation.Detect(@"{\rtf1\ansi\fromhtml \deff0}"u8));
        Assert.Equal(EncapsulatedFormat.None, RtfEncapsulation.Detect(@"{\rtf1\ansi\fromhtml0 \deff0}"u8));
        // Not after the tenth token, not after text, not without the RTF heading.
        Assert.Equal(EncapsulatedFormat.None, RtfEncapsulation.Detect(@"{\rtf1\a\b\c\d\e\f\g\h\i\fromhtml1}"u8));
        Assert.Equal(EncapsulatedFormat.Html, RtfEncapsulation.Detect(@"{\rtf1\a\b\c\d\e\f\g\fromhtml1}"u8));
        Assert.Equal(EncapsulatedFormat.None, RtfEncapsulation.Detect(@"{\rtf1 text\fromhtml1}"u8));
        Assert.Equal(EncapsulatedFormat.None, RtfEncapsulation.Detect(@"\fromhtml1"u8));
        Assert.Equal(EncapsulatedFormat.None, RtfEncapsulation.Detect(""u8));

        Assert.False(RtfEncapsulation.TryExtractHtml(@"{\rtf1\ansi\fromtext Hi}"u8, out _));
        Assert.False(RtfEncapsulation.TryExtractText(@"{\rtf1\ansi\fromhtml1 Hi}"u8, out _));
    }

    /// <summary>The RTF of MS-OXRTFEX 3.1, "Encapsulating HTML into RTF", with the line breaks of the specification.</summary>
    private const string SpecificationHtmlRtf = """
        {\rtf1\ANSI\ansicpg1251\fromhtml1 \deff0
        {\fonttbl {\f0\fmodern Courier New;}{\f1\fswiss Arial;}{\f2\fswiss\fcharset0 Arial;}}
        {\colortbl\red0\green0\blue0;\red0\green0\blue255;}
        {\*\htmltag64}
        \uc1\pard\plain\deftab360 \f0\fs24
        {\*\htmltag <HTML><head>\par
        <style>\par
        <!--\par
         /* Style Definitions */\par
         p.MsoNormal, li.MsoNormal \{font-family:Arial;\}\par
        -->\par
        </style>\par
        \tab <!-- This is a HTML comment.\par
        There is a horizontal tab (%x09) character before the comment, \par
        and some new lines inside the comment. -->\par
        </head>\par
        <body>\par
        <p\par
        class="MsoNormal">}
        {\htmlrtf \f1 \htmlrtf0 Note the line break inside a P tag. {\*\htmltag <b>}{\htmlrtf \b
        \htmlrtf0 This is a bold text{\*\htmltag </b>}} \htmlrtf\par\htmlrtf0}
        \htmlrtf \par \htmlrtf0
        {\*\htmltag </p>\par
        <p class="MsoNormal">\par}
        {\htmlrtf \f1 \htmlrtf0 This is a normal text with a character references:
        {\*\htmltag &nbsp;}\htmlrtf \'a0\htmlrtf0 {\*\htmltag &lt;}\htmlrtf <\htmlrtf0 {\*\htmltag
        &uml;}\htmlrtf {\f2\'a8}\htmlrtf0{\*\htmltag <br>\par}\htmlrtf\line\htmlrtf0
        characters which have special meaning in RTF: \{\}\\{\*\htmltag
        <br>\par}\htmlrtf\line\htmlrtf0\htmlrtf\par\htmlrtf0}
        {\*\htmltag </p>\par
        <ol>\par
            <li class="MsoNormal">}{\htmlrtf
        {{\*\pn\pnlvlbody\pndec\pnstart1\pnindent360{\pntxta.}}\li360\fi-360{\pntext 1.\tab} \f1
        \htmlrtf0 This is a list item}\htmlrtf\par\htmlrtf0}
        {\*\htmltag \par
        </ol>\par
        </body>\par
        </HTML>\par }}
        """;

    [Fact]
    public void Text_made_of_braces_takes_no_memory_for_each_of_them()
    {
        // 8 MB of opening braces: remembering the state of every group took many times the size of the RTF.
        const int braces = 8 << 20;
        var head = @"{\rtf1\ansi\fromtext before "u8;
        var rtf = new byte[head.Length + braces + " after"u8.Length + braces + 1];
        head.CopyTo(rtf);
        rtf.AsSpan(head.Length, braces).Fill((byte)'{');
        " after"u8.CopyTo(rtf.AsSpan(head.Length + braces));
        rtf.AsSpan(head.Length + braces + 6).Fill((byte)'}');

        long before = GC.GetAllocatedBytesForCurrentThread();
        Assert.True(RtfEncapsulation.TryExtractText(rtf, out var text));
        long allocated = GC.GetAllocatedBytesForCurrentThread() - before;

        Assert.Equal("before  after", text);
        // The text is collected in a buffer the size of the RTF; the groups must add nothing to that.
        Assert.True(allocated < rtf.Length * 2L, $"{allocated:N0} bytes were allocated.");
    }

    [Fact]
    public void Extracts_the_html_of_the_example_of_the_specification()
    {
        // The line ends of the RTF source are no text; \par gives them. Where the RTF drops a space of the HTML (after
        // "references:" and between the character references), the HTML has none either.
        const string expected =
            "<HTML><head>\r\n<style>\r\n<!--\r\n /* Style Definitions */\r\n p.MsoNormal, li.MsoNormal {font-family:Arial;}\r\n" +
            "-->\r\n</style>\r\n\t<!-- This is a HTML comment.\r\n" +
            "There is a horizontal tab (%x09) character before the comment, \r\nand some new lines inside the comment. -->\r\n" +
            "</head>\r\n<body>\r\n<p\r\nclass=\"MsoNormal\">Note the line break inside a P tag. <b>This is a bold text</b> </p>\r\n" +
            "<p class=\"MsoNormal\">\r\nThis is a normal text with a character references:&nbsp;&lt;&uml;<br>\r\n" +
            "characters which have special meaning in RTF: {}\\<br>\r\n</p>\r\n<ol>\r\n    <li class=\"MsoNormal\">This is a list item\r\n" +
            "</ol>\r\n</body>\r\n</HTML>\r\n";
        foreach (var lineEnd in new[] { "\n", "\r\n" })
        {
            var rtf = Encoding.ASCII.GetBytes(SpecificationHtmlRtf.ReplaceLineEndings(lineEnd));
            Assert.Equal(EncapsulatedFormat.Html, RtfEncapsulation.Detect(rtf));
            Assert.True(RtfEncapsulation.TryExtractHtml(rtf, out var html));
            Assert.Equal(expected, html);
        }
    }

    [Fact]
    public void Decodes_text_in_the_code_page_of_its_font()
    {
        // In an HTMLTAG, bytes are in the document's code page (here Cyrillic); outside, in that of the current font
        // (here Greek); \u gives the character itself and skips the stand-in that follows it.
        var rtf = Encoding.ASCII.GetBytes(
            @"{\rtf1\ansi\ansicpg1251\fromhtml1 \deff0{\fonttbl{\f0\fswiss\fcharset204 Arial;}{\f1\fswiss\fcharset161 Arial;}{\f2\fnil\cpg932 MS Gothic;}}" +
            // C# reads a backslash, u and four hex digits as a character even in a verbatim string: here the backslash is escaped.
            @"{\*\htmltag <p title='\'e0'>}\f1 \'e1{\f2\'82\'a0}" + "\\u8364?\\uc2\\u8212" + @"\'97\'97 x\lquote\rquote\ldblquote\rdblquote\bullet\endash\emdash\~\tab\line" +
            @"{\*\htmltag </p>}{\*\unknown hidden}{\pict 0102}{\*\htmltag84 <br>}\bin3 {}}x}");
        Assert.True(RtfEncapsulation.TryExtractHtml(rtf, out var html));
        Assert.Equal("<p title='\u0430'>\u03B1\u3042\u20AC\u2014 x\u2018\u2019\u201C\u201D\u2022\u2013\u2014\u00A0\t\r\n</p><br>x", html);
    }

    [Fact]
    public void A_font_for_every_number_does_not_fill_the_memory_of_code_pages()
    {
        // Code pages go from 1 to 65535; numbers above name none and are not remembered. Before, each one took an entry
        // for as long as the process ran.
        const int fonts = 5000;
        var rtf = new StringBuilder(@"{\rtf1\ansi\ansicpg1252\fromhtml1 {\fonttbl");
        for (int i = 0; i < fonts; i++) rtf.Append(@"{\f").Append(i).Append(@"\cpg").Append(100000 + i).Append(" x;}");
        rtf.Append('}');
        for (int i = 0; i < fonts; i++) rtf.Append(@"\f").Append(i).Append(@"\'41");
        rtf.Append('}');

        int before = CodePages.CachedCount;
        Assert.True(RtfEncapsulation.TryExtractHtml(Encoding.ASCII.GetBytes(rtf.ToString()), out var html));

        // Text in a font whose code page is unknown is read in the code page of the document.
        Assert.Equal(new string('A', fonts), html);
        // Other tests running at the same time may add a code page or two.
        Assert.InRange(CodePages.CachedCount - before, 0, 50);
        Assert.Null(CodePages.Find(65536));
        Assert.Null(CodePages.Find(int.MaxValue));
        Assert.Null(CodePages.Find(-1252));
        Assert.Equal(1252, CodePages.Find(1252)!.CodePage);
    }

    [Fact]
    public void Extracts_plain_text()
    {
        var rtf = Encoding.ASCII.GetBytes(
            "{\\rtf1\\ansi\\ansicpg1252\\fromtext \\fbidis \\deff0{\\fonttbl\r\n{\\f0\\fswiss Arial;}\r\n{\\f1\\fmodern Courier New;}\r\n" +
            "{\\f2\\fnil\\fcharset2 Symbol;}\r\n{\\f3\\fmodern\\fcharset0 Courier New;}}\r\n{\\colortbl\\red0\\green0\\blue0;\\red0\\green0\\blue255;}\r\n" +
            "\\uc1\\pard\\plain\\deftab360 \\f0\\fs20 Hello,\\par\r\nthe price is 10 \\'80.\\tab Bye\\line\r\n{\\*\\htmltag <b>}\\{x\\}\\par\r\n}");
        Assert.Equal(EncapsulatedFormat.PlainText, RtfEncapsulation.Detect(rtf));
        Assert.True(RtfEncapsulation.TryExtractText(rtf, out var text));
        Assert.Equal("Hello,\r\nthe price is 10 €.\tBye\r\n{x}\r\n", text);
    }

    [Fact]
    public void Reads_the_rtf_as_text_in_its_code_page()
    {
        var rtf = new byte[] { (byte)'{', (byte)'\\', (byte)'r', (byte)'t', (byte)'f', (byte)'1', (byte)'\\', (byte)'a', (byte)'n', (byte)'s', (byte)'i', (byte)'c', (byte)'p', (byte)'g', (byte)'1', (byte)'2', (byte)'5', (byte)'1', (byte)' ', 0xE0, (byte)'}' };
        Assert.Equal("{\\rtf1\\ansicpg1251 а}", RtfEncapsulation.GetString(rtf));
        Assert.Equal("{\\rtf1 é}", RtfEncapsulation.GetString(new byte[] { (byte)'{', (byte)'\\', (byte)'r', (byte)'t', (byte)'f', (byte)'1', (byte)' ', 0xE9, (byte)'}' }));
    }

    [Fact]
    public void Survives_random_rtf()
    {
        // Broken escapes, unbalanced groups, huge parameters and \bin past the end must give some text, not fail.
        var random = new Random(7);
        var pieces = new[]
        {
            "{", "}", "\\", "\\'", "\\'4", "\\'zz", "\\u", "\\u-", "\\u99999999999", "\\uc99", "\\bin", "\\bin99999999", "\\*", "\\htmltag",
            "\\htmlrtf", "\\htmlrtf0", "\\f", "\\f1", "\\fonttbl", "\\fcharset128", "\\cpg65001", "\\par", "a", " ", "\r\n", "\\{", "\\\\",
        };
        for (int round = 0; round < 2000; round++)
        {
            var text = new StringBuilder(round % 2 == 0 ? "{\\rtf1\\ansi\\fromhtml1 " : "{\\rtf1\\ansi\\fromtext ");
            int count = random.Next(1, 60);
            for (int i = 0; i < count; i++) text.Append(pieces[random.Next(pieces.Length)]);
            var rtf = Encoding.ASCII.GetBytes(text.ToString());
            if (round % 2 == 0) Assert.True(RtfEncapsulation.TryExtractHtml(rtf, out _));
            else Assert.True(RtfEncapsulation.TryExtractText(rtf, out _));
        }

        var bytes = new byte[4096];
        for (int round = 0; round < 500; round++)
        {
            random.NextBytes(bytes);
            int length = random.Next(16, bytes.Length);
            BinaryPrimitives.WriteUInt32LittleEndian(bytes, (uint)length - 4);
            BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan(8), 0x75465A4C);
            try
            {
                CompressedRtf.Decompress(bytes.AsSpan(0, length), verifyChecksum: false, maxLength: 1 << 20);
            }
            catch (PstFormatException)
            {
            }
            catch (PstValueTooLargeException)
            {
            }
        }
    }

    internal static byte[] Uncompressed(byte[] rtf, int padding)
    {
        var data = new byte[16 + rtf.Length + padding];
        BinaryPrimitives.WriteUInt32LittleEndian(data, (uint)(data.Length - 4));
        BinaryPrimitives.WriteUInt32LittleEndian(data.AsSpan(4), (uint)rtf.Length);
        BinaryPrimitives.WriteUInt32LittleEndian(data.AsSpan(8), 0x414C454D);
        rtf.CopyTo(data, 16);
        return data;
    }

    [Theory]
    [InlineData(0x80000000u)] // past int: the size became negative
    [InlineData(0xFFFFFFFFu)]
    [InlineData(0x7FFFFFFFu)] // an int, but past the longest array
    public void A_header_claiming_more_than_an_array_holds_is_too_large_also_under_a_limit_above_it(uint rawSize)
    {
        // With a limit above 2 GiB, a RAWSIZE of 2 GiB or more passed the check and made the size of the first
        // buffer negative: an OverflowException, which no reader of the file expects.
        var data = Compressed("ABCDEFGH"u8.ToArray(), rawSize);
        var ex = Assert.Throws<PstValueTooLargeException>(() => CompressedRtf.Decompress(data, verifyChecksum: false, maxLength: 8L << 30));
        Assert.Equal(rawSize, ex.Length);
    }

    private static byte[] Compressed(byte[] content, uint rawSize)
    {
        var data = new byte[16 + content.Length];
        BinaryPrimitives.WriteUInt32LittleEndian(data, (uint)(data.Length - 4));
        BinaryPrimitives.WriteUInt32LittleEndian(data.AsSpan(4), rawSize);
        BinaryPrimitives.WriteUInt32LittleEndian(data.AsSpan(8), 0x75465A4C);
        BinaryPrimitives.WriteUInt32LittleEndian(data.AsSpan(12), Crc.Compute(content));
        content.CopyTo(data, 16);
        return data;
    }
}

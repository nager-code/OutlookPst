using System.Text;
using OutlookPst.Eml;
using OutlookPst.Messaging;

namespace OutlookPst.Tests;

/// <summary>
/// The limits the EML converter puts on one message, so a single mail cannot cost unbounded memory: a cap on the
/// recipients and attachments it keeps (S10), and a budget on the bytes it unpacks from nested winmail.dat (S16).
/// </summary>
public sealed class ConverterLimitsTests
{
    [Fact]
    public void More_recipients_than_the_cap_are_kept_only_in_the_transport_headers()
    {
        int n = EmlMapper.MaxRecipients + 500;
        var to = string.Join(", ", Enumerable.Range(0, n).Select(i => $"r{i}@example.com"));
        byte[] eml = Encoding.ASCII.GetBytes($"From: a@example.com\r\nTo: {to}\r\nSubject: fan-out\r\n\r\nbody\r\n");

        var msg = EmlMapper.ToMessageItem(eml);

        // The structured recipient rows are capped, so the writer does not build a row per address of a mail that
        // names a million of them; the full list is still in the transport headers, so nothing is lost.
        Assert.Equal(EmlMapper.MaxRecipients, msg.Recipients.Count);
        Assert.Contains("r0@example.com", msg.TransportHeaders, StringComparison.Ordinal);
        Assert.Contains($"r{n - 1}@example.com", msg.TransportHeaders, StringComparison.Ordinal);
    }

    [Fact]
    public void More_mime_parts_than_the_cap_are_not_all_turned_into_attachments()
    {
        int n = EmlMapper.MaxAttachments + 50;
        var eml = new StringBuilder("From: a@example.com\r\nSubject: parts\r\nMIME-Version: 1.0\r\n");
        eml.Append("Content-Type: multipart/mixed; boundary=\"b\"\r\n\r\n");
        for (int i = 0; i < n; i++)
            eml.Append($"--b\r\nContent-Type: application/octet-stream\r\nContent-Disposition: attachment; filename=\"f{i}.bin\"\r\n\r\nX\r\n");
        eml.Append("--b--\r\n");

        var msg = EmlMapper.ToMessageItem(Encoding.ASCII.GetBytes(eml.ToString()));

        // A mail with more parts than the cap is still converted; the writer does not build a table of 170,000 rows
        // from one mail, which is what cost gigabytes before.
        Assert.Equal(EmlMapper.MaxAttachments, msg.Attachments.Count);
    }

    [Fact]
    public void A_winmail_dat_nested_inside_itself_is_not_unpacked_past_the_budget()
    {
        // Each level's winmail.dat carries the same 8 MiB bottom, so unpacking it at every level would decode
        // (levels x 8 MiB). The budget stops once about 128 MiB have been decoded, keeping the deeper part packed,
        // so the 8 MiB bottom is never reached. Depth 18 is below the attached-message depth limit (32), so it is
        // the budget, not that limit, that stops the descent.
        const int bottom = 8 << 20;
        byte[] eml = TnefMail(NestedTnef(depth: 18, bottomAttachmentBytes: bottom));

        var msg = EmlMapper.ToMessageItem(eml);

        Assert.True(ContainsRawTnef(msg), "a winmail.dat should have been left packed once the budget was spent");
        Assert.False(ContainsBottomAttachment(msg), "the 8 MiB bottom attachment should not have been reached");
    }

    private static bool ContainsRawTnef(MessageItem msg) =>
        msg.Attachments.Any(a =>
            (a.MimeType != null && a.MimeType.Contains("tnef", StringComparison.OrdinalIgnoreCase))
            || (a.Content != null && a.Content.Length > 1 << 20))
        || msg.Attachments.Any(a => a.EmbeddedMessage != null && ContainsRawTnef(a.EmbeddedMessage));

    private static bool ContainsBottomAttachment(MessageItem msg) =>
        msg.Attachments.Any(a => a.FileName.Contains("big.bin", StringComparison.OrdinalIgnoreCase))
        || msg.Attachments.Any(a => a.EmbeddedMessage != null && ContainsBottomAttachment(a.EmbeddedMessage));

    // ---------------------------------------------------------------------------------------------------------------
    // A TNEF stream built by hand, so a winmail.dat can be nested inside winmail.dat however deep (MimeKit's writer
    // does not expose that). Ported from the security probe for the converters.

    private const uint AttTnefVersion = 0x00089006, AttMessageClass = 0x00078008, AttSubject = 0x00018004,
        AttRenderData = 0x00069002, AttAttachment = 0x00069005, AttAttachData = 0x0006800F, AttAttachTitle = 0x00018010;

    private sealed class TnefBuilder
    {
        private readonly MemoryStream _ms = new();

        public TnefBuilder()
        {
            _ms.Write(BitConverter.GetBytes(0x223E9F78u));
            _ms.Write(BitConverter.GetBytes((ushort)0x1234));
        }

        public TnefBuilder Attr(byte level, uint id, byte[] data)
        {
            _ms.WriteByte(level);
            _ms.Write(BitConverter.GetBytes(id));
            _ms.Write(BitConverter.GetBytes((uint)data.Length));
            _ms.Write(data);
            ushort sum = 0;
            foreach (byte b in data) sum += b;
            _ms.Write(BitConverter.GetBytes(sum));
            return this;
        }

        public TnefBuilder Standard(string subject = "tnef")
        {
            Attr(1, AttTnefVersion, BitConverter.GetBytes(0x00010000));
            Attr(1, AttMessageClass, Encoding.ASCII.GetBytes("IPM.Microsoft Mail.Note\0"));
            Attr(1, AttSubject, Encoding.ASCII.GetBytes(subject + "\0"));
            return this;
        }

        public TnefBuilder RenderData() => Attr(2, AttRenderData, Render());

        public byte[] ToArray() => _ms.ToArray();
    }

    private static byte[] Render()
    {
        var render = new byte[14];
        BitConverter.GetBytes((ushort)1).CopyTo(render, 0);
        BitConverter.GetBytes(-1).CopyTo(render, 2);
        return render;
    }

    private static byte[] U32(uint v) => BitConverter.GetBytes(v);

    // A TNEF whose one attachment is a message (PR_ATTACH_METHOD 5) whose PR_ATTACH_DATA_OBJ is a TNEF that does the
    // same, depth times. Written outside in, with the lengths worked out first, so building costs O(size).
    private static byte[] NestedTnef(int depth, int bottomAttachmentBytes = 0)
    {
        byte[] iidMessage = new Guid("00020307-0000-0000-C000-000000000046").ToByteArray();
        byte[] head = new TnefBuilder().Standard("level").RenderData().ToArray();
        var bottom = new TnefBuilder().Standard("bottom");
        if (bottomAttachmentBytes > 0)
            bottom.RenderData().Attr(2, AttAttachTitle, Encoding.ASCII.GetBytes("big.bin\0")).Attr(2, AttAttachData, new byte[bottomAttachmentBytes]);
        byte[] innermost = bottom.ToArray();
        var sizes = new long[depth + 1];
        sizes[0] = innermost.Length;
        for (int k = 1; k <= depth; k++)
        {
            long inner = sizes[k - 1];
            long data = 4 + 8 + 4 + 4 + 4 + 16 + inner + (4 - (16 + inner) % 4) % 4;
            sizes[k] = head.Length + 1 + 4 + 4 + data + 2;
        }
        var ms = new MemoryStream((int)sizes[depth]);
        var pads = new Stack<int>();
        for (int k = depth; k >= 1; k--)
        {
            long inner = sizes[k - 1];
            int pad = (int)((4 - (16 + inner) % 4) % 4);
            long data = 4 + 8 + 4 + 4 + 4 + 16 + inner + pad;
            ms.Write(head);
            ms.WriteByte(2);
            ms.Write(U32(AttAttachment));
            ms.Write(U32((uint)data));
            ms.Write(U32(2));
            ms.Write(U32(0x37050003)); ms.Write(U32(5));          // PR_ATTACH_METHOD = ATTACH_EMBEDDED_MSG
            ms.Write(U32(0x3701000D)); ms.Write(U32(1));          // PR_ATTACH_DATA_OBJ, one value
            ms.Write(U32((uint)(16 + inner)));
            ms.Write(iidMessage);
            pads.Push(pad);
        }
        ms.Write(innermost);
        while (pads.Count > 0)
        {
            ms.Write(new byte[pads.Pop()]);
            ms.Write(new byte[2]); // checksum: wrong, which the reader does not mind
        }
        return ms.ToArray();
    }

    private static byte[] TnefMail(byte[] tnef) => Encoding.ASCII.GetBytes(
        "From: a@example.com\r\nTo: b@example.com\r\nSubject: winmail\r\nMIME-Version: 1.0\r\n"
        + "Content-Type: multipart/mixed; boundary=\"b\"\r\n\r\n--b\r\nContent-Type: text/plain\r\n\r\nouter body\r\n"
        + "--b\r\nContent-Type: application/ms-tnef; name=\"winmail.dat\"\r\nContent-Disposition: attachment; filename=\"winmail.dat\"\r\n"
        + "Content-Transfer-Encoding: base64\r\n\r\n" + Convert.ToBase64String(tnef, Base64FormattingOptions.InsertLineBreaks) + "\r\n--b--\r\n");
}

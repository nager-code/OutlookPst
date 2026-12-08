using System.Text;
using MimeKit.Tnef;
using OutlookPst.Eml;

namespace OutlookPst.Tests;

/// <summary>
/// The conversion of MIME mails, including the places adapted to MimeKit 5 (TNEF, signed mails).
/// </summary>
public sealed class EmlMapperTests
{
    [Fact]
    public void Winmail_dat_is_unpacked_into_body_and_attachments()
    {
        var tnef = Convert.ToBase64String(Tnef("Bericht für März.txt", "Numbers for March"u8.ToArray(), "Grüße inside TNEF"), Base64FormattingOptions.InsertLineBreaks);
        var eml = Mime($"""
            From: bob@example.com
            Subject: From Outlook
            MIME-Version: 1.0
            Content-Type: application/ms-tnef; name="winmail.dat"
            Content-Disposition: attachment; filename="winmail.dat"
            Content-Transfer-Encoding: base64

            {tnef}
            """);

        var item = EmlMapper.ToMessageItem(eml);

        var attachment = Assert.Single(item.Attachments);
        Assert.Equal("Bericht für März.txt", attachment.FileName);
        Assert.Equal("Numbers for March", Encoding.ASCII.GetString(attachment.Content));
        Assert.Contains("Grüße inside TNEF", item.Body, StringComparison.Ordinal);
    }

    [Fact]
    public void Signed_mail_keeps_its_text_and_the_signed_content()
    {
        var eml = Mime("""
            From: bob@example.com
            Subject: Signed
            MIME-Version: 1.0
            Content-Type: multipart/signed; protocol="application/pkcs7-signature"; micalg=sha-256; boundary="s1"

            --s1
            Content-Type: text/plain; charset=utf-8

            Readable text
            --s1
            Content-Type: application/pkcs7-signature; name="smime.p7s"
            Content-Transfer-Encoding: base64

            AAECAwQ=
            --s1--
            """);

        var item = EmlMapper.ToMessageItem(eml);

        Assert.Equal("IPM.Note.SMIME.MultipartSigned", item.MessageClass);
        Assert.Contains("Readable text", item.Body, StringComparison.Ordinal);
        var signed = Assert.Single(item.Attachments);
        Assert.Equal("smime.p7m", signed.FileName);
        Assert.Contains("multipart/signed", Encoding.ASCII.GetString(signed.Content), StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void An_html_mail_with_an_attachment_arrives_in_the_store()
    {
        using var dir = new OutlookPst.Tests.Support.TempDirectory();
        var path = dir.File("eml.pst");
        var eml = Mime("""
            From: Alice <alice@example.com>
            To: Erica <erica@example.com>
            Subject: Offer
            Date: Sat, 14 Mar 2026 09:15:00 +0000
            Message-ID: <offer-1@example.com>
            MIME-Version: 1.0
            Content-Type: multipart/mixed; boundary="m1"

            --m1
            Content-Type: text/html; charset=utf-8

            <html><body><p>Our offer is attached.</p></body></html>
            --m1
            Content-Type: text/plain; name="offer.txt"
            Content-Disposition: attachment; filename="offer.txt"

            Price: 100
            --m1--
            """);
        using (var session = OutlookPst.Pst.Create(path))
        {
            session.AddEml("Inbox", eml);
            Assert.Empty(session.Complete().Failures);
        }

        var mail = Assert.Single(OutlookPst.Tests.Support.XstSnapshot.Read(path).In("Inbox"));
        Assert.Equal("Offer", mail.Subject);
        Assert.Equal("Alice", mail.From);
        var attachment = Assert.Single(mail.Attachments);
        Assert.Equal("offer.txt", attachment.FileName);
        Assert.StartsWith("Price: 100", Encoding.ASCII.GetString(attachment.Content), StringComparison.Ordinal);
    }

    private static byte[] Mime(string text) => Encoding.ASCII.GetBytes(text.ReplaceLineEndings("\r\n"));

    /// <summary>A small TNEF stream (winmail.dat) with a body and one file.</summary>
    private static byte[] Tnef(string fileName, byte[] content, string body)
    {
        // Outlook writes winmail.dat in a Windows codepage. Only writing it needs the codepages registered;
        // MimeKit reads it without them, as the app does.
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        using var stream = new MemoryStream();
        using (var writer = new TnefWriter(stream, 1252, 0x1234, true))
        {
            writer.WriteAttribute(TnefAttributeTag.MessageClass, "IPM.Microsoft Mail.Note");
            writer.WriteAttribute(TnefAttributeTag.Body, body);
            // attAttachRendData starts an attachment: type 1 (a file), position -1, no rendering, no flags
            var render = new byte[14];
            BitConverter.GetBytes((ushort)1).CopyTo(render, 0);
            BitConverter.GetBytes(-1).CopyTo(render, 2);
            writer.WriteAttribute(TnefAttributeTag.AttachRenderData, render);
            writer.WriteAttribute(TnefAttributeTag.AttachTitle, fileName);
            writer.WriteAttribute(TnefAttributeTag.AttachData, content);
            writer.Flush();
        }
        return stream.ToArray();
    }
}

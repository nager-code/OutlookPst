using System.Text;
using MimeKit.Tnef;
using OutlookPst.Eml;
using OutlookPst.Messaging;
using OutlookPst.Tests.Support;

namespace OutlookPst.Tests;

/// <summary>
/// The conversion of MIME mails, including the places adapted to MimeKit 5 (TNEF, signed mails).
/// </summary>
public sealed class EmlMapperTests
{
    [Fact]
    public void Bytes_that_are_no_message_are_reported_as_a_format_error()
    {
        Assert.Throws<FormatException>(() => EmlMapper.ToMessageItem([]));
        using var dir = new Support.TempDirectory();
        var path = dir.File("empty.eml");
        File.WriteAllBytes(path, []);
        Assert.Throws<FormatException>(() => EmlMapper.ToMessageItemFromFile(path, null, null, null, EmlMapper.DefaultStreamThreshold));
    }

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

    [Fact]
    public void A_mail_attached_to_a_mail_many_times_over_is_opened_up_to_a_depth_and_kept_as_a_file_below()
    {
        const int levels = 400;
        var eml = Nested(levels);

        // On a small stack, as a worker of a host may have: each level opened up costs frames of the mapper.
        MessageItem? item = null;
        Exception? failure = null;
        var thread = new Thread(() =>
        {
            try { item = EmlMapper.ToMessageItem(eml); }
            catch (Exception ex) { failure = ex; }
        }, 512 * 1024);
        thread.Start();
        thread.Join();

        Assert.Null(failure);
        var current = item!;
        for (int depth = 0; depth < EmlMapper.MaxAttachedMessageDepth; depth++)
        {
            Assert.Equal($"Level {depth}", current.Subject);
            current = Assert.Single(current.Attachments).EmbeddedMessage!;
            Assert.NotNull(current);
        }

        Assert.Equal($"Level {EmlMapper.MaxAttachedMessageDepth}", current.Subject);
        var kept = Assert.Single(current.Attachments);
        Assert.Null(kept.EmbeddedMessage);
        Assert.Equal($"Level {EmlMapper.MaxAttachedMessageDepth + 1}.eml", kept.FileName);
        Assert.Equal("message/rfc822", kept.MimeType);
        var text = Encoding.ASCII.GetString(kept.Content!);
        Assert.Contains($"Subject: Level {levels}", text);
        Assert.Contains("Innermost", text);
    }

    [Theory]
    [InlineData("DTSTART;TZID=Europe/Berlin:20240101T090000\r\nRRULE:FREQ=DAILY;COUNT=3", "IPM.Schedule.Meeting.Request")]
    [InlineData("DTSTART:20240101T090000Z\r\nRRULE:FREQ=DAILY;INTERVAL=134217728", "IPM.Schedule.Meeting.Request")]
    [InlineData("DTSTART:20240101T090000Z\r\nRRULE:FREQ=YEARLY;INTERVAL=1073741824", "IPM.Schedule.Meeting.Request")]
    [InlineData("DTSTART:20240101T090000Z\r\nRRULE:FREQ=YEARLY;INTERVAL=4;COUNT=3000", "IPM.Schedule.Meeting.Request")]
    [InlineData("DTSTART:20240101T090000Z\r\nRRULE:FREQ=WEEKLY;INTERVAL=1000000;COUNT=2", "IPM.Schedule.Meeting.Request")]
    [InlineData("DTSTART:15000101T090000Z", "IPM.Note")]
    [InlineData("SUMMARY:No start at all", "IPM.Note")]
    [InlineData("DTSTART;TZID=Europe/Berlin:20240101T090000\r\nRRULE:FREQ=DAILY;UNTIL=99991231T235959Z", "IPM.Schedule.Meeting.Request")]
    public void An_invitation_whose_calendar_no_appointment_can_hold_stays_a_mail(string calendar, string expectedClass)
    {
        var eml = Encoding.ASCII.GetBytes(
            "From: a@example.com\r\nTo: b@example.com\r\nSubject: Invite\r\nDate: Mon, 1 Jan 2024 10:00:00 +0000\r\nMIME-Version: 1.0\r\n" +
            "Content-Type: text/calendar; method=REQUEST; charset=utf-8\r\n\r\n" +
            "BEGIN:VCALENDAR\r\nVERSION:2.0\r\nMETHOD:REQUEST\r\nBEGIN:VEVENT\r\nUID:x@example.com\r\nSUMMARY:S\r\n" + calendar +
            "\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n");

        var item = EmlMapper.ToMessageItem(eml);

        Assert.Equal("Invite", item.Subject);
        Assert.Equal(expectedClass, item.MessageClass);
    }

    [Fact]
    public void An_invitation_with_components_nested_too_deep_inside_its_event_is_read()
    {
        // The nesting sits inside the event, so the lines after it still belong to the event.
        var nesting = new StringBuilder();
        for (int i = 0; i < 100_000; i++) nesting.Append("BEGIN:X-NESTED\r\n");
        for (int i = 0; i < 100_000; i++) nesting.Append("END:X-NESTED\r\n");
        var eml = Encoding.ASCII.GetBytes(
            "From: a@example.com\r\nTo: b@example.com\r\nSubject: Invite\r\nDate: Mon, 1 Jan 2024 10:00:00 +0000\r\nMIME-Version: 1.0\r\n" +
            "Content-Type: text/calendar; method=REQUEST; charset=utf-8\r\n\r\n" +
            "BEGIN:VCALENDAR\r\nVERSION:2.0\r\nMETHOD:REQUEST\r\nBEGIN:VEVENT\r\nUID:x@example.com\r\n" + nesting +
            "SUMMARY:S\r\nDTSTART:20240101T090000Z\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n");

        var item = SmallStack.Run(() => EmlMapper.ToMessageItem(eml));

        // Only an event with a start that can be read makes the mail an invitation.
        Assert.Equal("IPM.Schedule.Meeting.Request", item.MessageClass);
    }

    [Fact]
    public void A_mail_to_a_thousand_people_keeps_them_all()
    {
        // 34 KB in one header; MimeKit refuses more than 16 KB unless told otherwise.
        var to = string.Join(",\r\n ", Enumerable.Range(0, 1000).Select(i => $"Person {i:D4} <person{i:D4}@example.com>"));
        var eml = Encoding.ASCII.GetBytes($"From: a@example.com\r\nTo: {to}\r\nSubject: To all\r\n\r\nHello\r\n");

        var item = EmlMapper.ToMessageItem(eml);

        Assert.Equal(1000, item.Recipients.Count);
        Assert.Equal("person0999@example.com", item.Recipients[^1].EmailAddress);

        var file = Path.Combine(Path.GetTempPath(), $"outlookpst-test-{Guid.NewGuid():N}.eml");
        File.WriteAllBytes(file, eml);
        try
        {
            Assert.Equal(1000, EmlMapper.ToMessageItemFromFile(file, null, null, null, 1 << 20).Recipients.Count);
        }
        finally
        {
            File.Delete(file);
        }
    }

    [Fact]
    public void Addresses_without_a_domain_are_kept()
    {
        // Mail from a local system, as cron or a bounce writes it. MimeKit 5.1 drops such addresses by default.
        var eml = "From: root\r\nTo: alice, bob@example.com\r\nCc: MAILER-DAEMON\r\nSubject: Cron\r\n\r\nDone\r\n"u8.ToArray();

        var item = EmlMapper.ToMessageItem(eml);

        Assert.Equal("root", item.SenderEmail);
        Assert.Equal(["alice", "bob@example.com", "MAILER-DAEMON"], item.Recipients.Select(r => r.EmailAddress));
    }

    [Fact]
    public void A_file_sent_without_a_disposition_is_an_attachment()
    {
        // As scanners and some web mailers send: a name on the content type, and no Content-Disposition.
        var item = EmlMapper.ToMessageItem(Mime("""
            From: a@example.com
            Subject: Scan
            MIME-Version: 1.0
            Content-Type: multipart/mixed; boundary="b"

            --b
            Content-Type: text/plain

            See the scan.
            --b
            Content-Type: application/pdf; name="scan.pdf"
            Content-Transfer-Encoding: base64

            JVBERi0xLjQK
            --b--
            """));

        Assert.Equal("See the scan.", item.Body.Trim());
        var scan = Assert.Single(item.Attachments);
        Assert.Equal("scan.pdf", scan.FileName);
        Assert.False(scan.IsInline);
        Assert.Equal("%PDF-1.4\n"u8.ToArray(), scan.Content);
    }

    [Fact]
    public void A_picture_marked_inline_that_no_body_refers_to_is_listed_and_one_the_body_shows_is_not()
    {
        // The first as phones send a photo; the second as a signature logo is sent.
        var item = EmlMapper.ToMessageItem(Mime("""
            From: a@example.com
            Subject: Photo
            MIME-Version: 1.0
            Content-Type: multipart/mixed; boundary="b"

            --b
            Content-Type: text/html

            <p>See the photo. <img src="cid:logo@example.com"></p>
            --b
            Content-Type: image/jpeg; name="photo.jpg"
            Content-Disposition: inline; filename="photo.jpg"
            Content-Transfer-Encoding: base64

            /9j/4AAQSkZJRg==
            --b
            Content-Type: image/png
            Content-ID: <logo@example.com>
            Content-Transfer-Encoding: base64

            iVBORw0KGgo=
            --b--
            """));

        Assert.Equal(2, item.Attachments.Count);
        Assert.Equal("photo.jpg", item.Attachments[0].FileName);
        Assert.False(item.Attachments[0].IsInline);
        Assert.Equal("logo@example.com", item.Attachments[1].ContentId);
        Assert.True(item.Attachments[1].IsInline);
    }

    [Theory]
    [InlineData("")]
    [InlineData("Content-Disposition: inline\r\n")]
    [InlineData("Content-Disposition: inline; filename=\"contract.pdf\"\r\n")]
    [InlineData("Content-Disposition: attachment; filename=\"contract.pdf\"\r\n")]
    public void A_file_with_a_Content_ID_that_no_body_refers_to_is_listed(string disposition)
    {
        // Some mailers give every part a Content-ID. A text mail shows no picture, so the file must stay visible.
        var item = EmlMapper.ToMessageItem(Mime(
            "From: a@example.com\r\nSubject: Contract\r\nMIME-Version: 1.0\r\nContent-Type: multipart/mixed; boundary=\"b\"\r\n\r\n" +
            "--b\r\nContent-Type: text/plain\r\n\r\nThe contract is attached.\r\n" +
            "--b\r\nContent-Type: application/pdf; name=\"contract.pdf\"\r\nContent-ID: <part1.abc@example.com>\r\n" + disposition +
            "Content-Transfer-Encoding: base64\r\n\r\nJVBERi0xLjQK\r\n--b--\r\n"));

        var pdf = Assert.Single(item.Attachments);
        Assert.Equal("contract.pdf", pdf.FileName);
        Assert.Equal("part1.abc@example.com", pdf.ContentId);
        Assert.False(pdf.IsInline);
    }

    [Theory]
    [InlineData("Content-Disposition: attachment; filename=\"logo.png\"\r\n", "cid:logo@example.com")]
    [InlineData("Content-Disposition: inline; filename=\"logo.png\"\r\n", "CID:logo%40example.com")]
    [InlineData("", "cid:logo@example.com")]
    public void A_picture_the_HTML_body_shows_is_inline_whatever_its_disposition(string disposition, string reference)
    {
        var item = EmlMapper.ToMessageItem(Mime(
            "From: a@example.com\r\nSubject: Logo\r\nMIME-Version: 1.0\r\nContent-Type: multipart/related; boundary=\"b\"\r\n\r\n" +
            "--b\r\nContent-Type: text/html\r\n\r\n<p>Hello <img src=\"" + reference + "\"></p>\r\n" +
            "--b\r\nContent-Type: image/png; name=\"logo.png\"\r\nContent-ID: <logo@example.com>\r\n" + disposition +
            "Content-Transfer-Encoding: base64\r\n\r\niVBORw0KGgo=\r\n--b--\r\n"));

        var logo = Assert.Single(item.Attachments);
        Assert.Equal("logo@example.com", logo.ContentId);
        Assert.True(logo.IsInline);
    }

    [Fact]
    public void Winmail_dat_keeps_the_picture_its_body_shows_and_the_message_attached_to_it()
    {
        var tnef = Convert.ToBase64String(RichTnef(), Base64FormattingOptions.InsertLineBreaks);
        var item = EmlMapper.ToMessageItem(Mime($"""
            From: bob@example.com
            Subject: From Outlook
            MIME-Version: 1.0
            Content-Type: application/ms-tnef; name="winmail.dat"
            Content-Disposition: attachment; filename="winmail.dat"
            Content-Transfer-Encoding: base64

            {tnef}
            """));

        Assert.Contains("cid:logo@x", item.BodyHtml, StringComparison.Ordinal);
        Assert.Equal(3, item.Attachments.Count);

        var logo = Assert.Single(item.Attachments, a => a.FileName == "logo.png");
        Assert.True(logo.IsInline);
        Assert.Equal("logo@x", logo.ContentId);
        Assert.Equal(new byte[] { 0x89, 0x50, 0x4E, 0x47 }, logo.Content);

        var file = Assert.Single(item.Attachments, a => a.FileName == "file.txt");
        Assert.False(file.IsInline);
        Assert.Equal("file"u8.ToArray(), file.Content);

        var inner = Assert.Single(item.Attachments, a => a.EmbeddedMessage != null).EmbeddedMessage!;
        Assert.Equal("Inner subject", inner.Subject);
        Assert.Contains("Inner body", inner.Body, StringComparison.Ordinal);
    }

    [Fact]
    public void The_pictures_of_a_winmail_dat_body_that_is_not_kept_are_listed()
    {
        // The mail has a text of its own, so the HTML body of the TNEF part is not the one shown: nothing would show its picture.
        var tnef = Convert.ToBase64String(RichTnef(), Base64FormattingOptions.InsertLineBreaks);
        var item = EmlMapper.ToMessageItem(Mime($"""
            From: bob@example.com
            Subject: From Outlook
            MIME-Version: 1.0
            Content-Type: multipart/mixed; boundary="b"

            --b
            Content-Type: text/plain

            The mail's own text.
            --b
            Content-Type: application/ms-tnef; name="winmail.dat"
            Content-Disposition: attachment; filename="winmail.dat"
            Content-Transfer-Encoding: base64

            {tnef}
            --b--
            """));

        Assert.Equal("The mail's own text.", item.Body.Trim());
        Assert.All(item.Attachments, a => Assert.False(a.IsInline));
        Assert.Contains(item.Attachments, a => a.FileName == "logo.png");
    }

    [Fact]
    public void A_mail_that_is_nothing_but_a_file_keeps_it_and_so_does_a_PGP_mail()
    {
        var onlyFile = EmlMapper.ToMessageItem(Mime("""
            From: a@example.com
            Subject: Only a file
            MIME-Version: 1.0
            Content-Type: application/pdf; name="scan.pdf"
            Content-Transfer-Encoding: base64

            JVBERi0xLjQK
            """));
        Assert.Equal("scan.pdf", Assert.Single(onlyFile.Attachments).FileName);

        var encrypted = EmlMapper.ToMessageItem(Mime("""
            From: a@example.com
            Subject: Encrypted
            MIME-Version: 1.0
            Content-Type: multipart/encrypted; protocol="application/pgp-encrypted"; boundary="b"

            --b
            Content-Type: application/pgp-encrypted

            Version: 1
            --b
            Content-Type: application/octet-stream; name="encrypted.asc"
            Content-Disposition: inline; filename="encrypted.asc"

            -----BEGIN PGP MESSAGE-----

            hQEMA
            -----END PGP MESSAGE-----
            --b--
            """));
        var message = Assert.Single(encrypted.Attachments, a => a.FileName == "encrypted.asc");
        Assert.Contains("BEGIN PGP MESSAGE", Encoding.ASCII.GetString(message.Content!));
    }

    [Fact]
    public void Text_with_the_name_of_a_file_is_an_attachment_unless_it_is_the_body()
    {
        var item = EmlMapper.ToMessageItem(Mime("""
            From: a@example.com
            Subject: Notes
            MIME-Version: 1.0
            Content-Type: multipart/mixed; boundary="b"

            --b
            Content-Type: text/plain

            The notes are attached.
            --b
            Content-Type: text/plain; name="notes.txt"

            Line one of the notes.
            --b--
            """));
        Assert.Equal("The notes are attached.", item.Body.Trim());
        var notes = Assert.Single(item.Attachments);
        Assert.Equal("notes.txt", notes.FileName);
        Assert.Contains("Line one of the notes.", Encoding.ASCII.GetString(notes.Content!));

        // The only text of a mail is its body, whatever name it carries: it is not stored twice.
        var named = EmlMapper.ToMessageItem(Mime("""
            From: a@example.com
            Subject: Named body
            MIME-Version: 1.0
            Content-Type: text/plain; name="body.txt"

            Just the body.
            """));
        Assert.Equal("Just the body.", named.Body.Trim());
        Assert.Empty(named.Attachments);
    }

    [Fact]
    public void An_attachment_streamed_from_a_file_is_read_from_its_place_in_the_file()
    {
        // 300 attachments in the three ways a mail carries one. Each used to be read by parsing the whole file
        // again: 300 times a file of 300 parts.
        const int count = 300;
        var text = new StringBuilder("From: a@example.com\r\nSubject: Many files\r\nMIME-Version: 1.0\r\nContent-Type: multipart/mixed; boundary=\"b\"\r\n\r\n--b\r\nContent-Type: text/plain\r\n\r\nSee attached.\r\n");
        for (int i = 0; i < count; i++)
        {
            text.Append($"--b\r\nContent-Type: application/octet-stream; name=\"file{i:D3}.bin\"\r\nContent-Disposition: attachment; filename=\"file{i:D3}.bin\"\r\n");
            switch (i % 3)
            {
                case 0:
                    text.Append("Content-Transfer-Encoding: base64\r\n\r\n")
                        .Append(Convert.ToBase64String(Enumerable.Range(0, 2000 + i).Select(n => (byte)(n * 7 + i)).ToArray(), Base64FormattingOptions.InsertLineBreaks)).Append("\r\n");
                    break;
                case 1:
                    text.Append("Content-Transfer-Encoding: quoted-printable\r\n\r\n")
                        .Append(string.Concat(Enumerable.Repeat($"Line {i} with =C3=A4 and a soft break=\r\n that goes on.\r\n", 40)));
                    break;
                default:
                    text.Append("\r\n").Append(string.Concat(Enumerable.Repeat($"Plain line {i}.\r\n", 100)));
                    break;
            }
        }
        text.Append("--b--\r\n");
        var eml = Encoding.ASCII.GetBytes(text.ToString());
        using var dir = new Support.TempDirectory();
        var file = dir.File("many.eml");
        File.WriteAllBytes(file, eml);

        var expected = EmlMapper.ToMessageItem(eml).Attachments;
        var streamed = EmlMapper.ToMessageItemFromFile(file, null, null, null, streamAttachmentsOver: 0).Attachments;

        Assert.Equal(count, streamed.Count);
        long before = GC.GetAllocatedBytesForCurrentThread();
        for (int i = 0; i < count; i++)
        {
            Assert.Equal(expected[i].FileName, streamed[i].FileName);
            Assert.Equal(expected[i].Content!.Length, streamed[i].ContentLength);
            using var content = streamed[i].OpenContent!();
            using var read = new MemoryStream();
            content.CopyTo(read);
            Assert.True(expected[i].Content.AsSpan().SequenceEqual(read.GetBuffer().AsSpan(0, (int)read.Length)), $"file {i} differs");
        }
        long allocated = GC.GetAllocatedBytesForCurrentThread() - before;
        Assert.True(allocated < 30L * 1024 * 1024, $"reading the attachments allocated {allocated / (1024 * 1024)} MB");

        // The places are those of the file as it was: from a changed file nothing is read.
        File.AppendAllText(file, "\r\n");
        Assert.Throws<InvalidDataException>(() => streamed[0].OpenContent!());
    }

    [Fact]
    public void A_mail_without_a_date_takes_its_times_from_its_hops_and_then_from_its_file()
    {
        // each hop puts its Received on top: the first is the delivery, the last the first hop after the sender
        var hops = EmlMapper.ToMessageItem(Mime("""
            From: a@example.com
            Subject: old
            Received: from mx.example.com by mail.example.org; Tue, 03 Feb 2015 10:05:00 +0000
            Received: from client by mx.example.com; Tue, 03 Feb 2015 10:00:00 +0100

            body
            """));
        Assert.Equal(new DateTime(2015, 2, 3, 10, 5, 0, DateTimeKind.Utc), hops.DeliveryTimeUtc);
        Assert.Equal(new DateTime(2015, 2, 3, 9, 0, 0, DateTimeKind.Utc), hops.SubmitTimeUtc);

        using var dir = new Support.TempDirectory();
        string file = dir.File("undated.eml");
        File.WriteAllBytes(file, Mime("From: a@example.com\nSubject: undated\n\nbody\n"));
        var written = new DateTime(2019, 5, 6, 7, 8, 9, DateTimeKind.Utc);
        File.SetLastWriteTimeUtc(file, written);

        var streamed = EmlMapper.ToMessageItemFromFile(file, null, null, null, EmlMapper.DefaultStreamThreshold);
        Assert.Equal((written, written), (streamed.DeliveryTimeUtc, streamed.SubmitTimeUtc));
        MessageItem? added = null;
        Pst.Write(dir.File("undated.pst"), top => added = top.AddFolder("Inbox").AddEmlFile(file));
        Assert.Equal(written, added?.DeliveryTimeUtc);
    }

    [Fact]
    public void Text_after_the_body_is_kept_as_a_file()
    {
        // A mailing list adds its footer as a second text; a phone puts text before and after a photo.
        var item = EmlMapper.ToMessageItem(Mime("""
            From: a@example.com
            Subject: From the list
            MIME-Version: 1.0
            Content-Type: multipart/mixed; boundary="b"

            --b
            Content-Type: multipart/alternative; boundary="alt"

            --alt
            Content-Type: text/plain

            The message itself.
            --alt
            Content-Type: text/html

            <p>The message itself.</p>
            --alt
            Content-Type: text/enriched

            <bold>The message itself.</bold>
            --alt--
            --b
            Content-Type: image/png
            Content-Transfer-Encoding: base64

            iVBORw0KGgo=
            --b
            Content-Type: text/plain; charset=iso-8859-1
            Content-Transfer-Encoding: quoted-printable

            Sent from the list. To unsubscribe, write to the list. Gr=FC=DFe
            --b
            Content-Type: text/html

            <p>A second text in HTML.</p>
            --b
            Content-Type: text/plain


            --b--
            """));

        Assert.Equal("The message itself.", item.Body.Trim());
        Assert.Equal("<p>The message itself.</p>", item.BodyHtml!.Trim());
        Assert.Equal(["attachment", "text.txt", "text.htm"], item.Attachments.Select(a => a.FileName));
        Assert.Equal("text/plain", item.Attachments[1].MimeType);
        Assert.Contains("To unsubscribe, write to the list. Grüße", Encoding.Latin1.GetString(item.Attachments[1].Content!));
        Assert.Contains("A second text in HTML.", Encoding.ASCII.GetString(item.Attachments[2].Content!));
        Assert.All(item.Attachments, a => Assert.False(a.IsInline));
    }

    [Fact]
    public void The_calendar_of_an_invitation_is_a_file_only_when_the_mail_did_not_become_a_meeting()
    {
        string Invitation(string start) =>
            "From: a@example.com\r\nTo: b@example.com\r\nSubject: Invite\r\nMIME-Version: 1.0\r\nContent-Type: multipart/mixed; boundary=\"b\"\r\n\r\n" +
            "--b\r\nContent-Type: text/plain\r\n\r\nPlease come.\r\n" +
            "--b\r\nContent-Type: text/calendar; method=REQUEST\r\n\r\n" +
            "BEGIN:VCALENDAR\r\nMETHOD:REQUEST\r\nBEGIN:VEVENT\r\nUID:x@example.com\r\nSUMMARY:S\r\n" + start + "\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n" +
            "--b--\r\n";

        var meeting = EmlMapper.ToMessageItem(Encoding.ASCII.GetBytes(Invitation("DTSTART:20240101T090000Z")));
        Assert.Equal("IPM.Schedule.Meeting.Request", meeting.MessageClass);
        Assert.Empty(meeting.Attachments);

        // A calendar no appointment can be made of leaves a mail, and the mail keeps the calendar.
        var mail = EmlMapper.ToMessageItem(Encoding.ASCII.GetBytes(Invitation("DTSTART:15000101T090000Z")));
        Assert.Equal("IPM.Note", mail.MessageClass);
        var calendar = Assert.Single(mail.Attachments);
        Assert.Equal("calendar.ics", calendar.FileName);
        Assert.Contains("DTSTART:15000101T090000Z", Encoding.ASCII.GetString(calendar.Content!));
    }

    /// <summary>A mail that has a mail attached, that has a mail attached, and so on.</summary>
    private static byte[] Nested(int levels)
    {
        var text = new StringBuilder($"From: a@example.com\r\nSubject: Level {levels}\r\nMIME-Version: 1.0\r\nContent-Type: text/plain\r\n\r\nInnermost\r\n");
        for (int level = levels - 1; level >= 0; level--)
        {
            text.Insert(0, $"From: a@example.com\r\nSubject: Level {level}\r\nMIME-Version: 1.0\r\nContent-Type: multipart/mixed; boundary=\"b{level:D4}\"\r\n\r\n"
                + $"--b{level:D4}\r\nContent-Type: text/plain\r\n\r\nBody {level}\r\n--b{level:D4}\r\nContent-Type: message/rfc822\r\n\r\n");
            text.Append($"\r\n--b{level:D4}--\r\n");
        }

        return Encoding.ASCII.GetBytes(text.ToString());
    }

    [Fact]
    public void Keywords_become_categories_once_each_however_many_there_are()
    {
        // 100,000 keywords took half a minute, because each was looked for among all before it.
        var text = new StringBuilder("From: a@example.com\r\nSubject: s\r\nKeywords: Red, Finance, red");
        for (int i = 0; i < 100_000; i++)
            text.Append(i % 500 == 0 ? "\r\nKeywords: " : ", ").Append('k').Append(i);
        text.Append("\r\n\r\nbody\r\n");
        var watch = System.Diagnostics.Stopwatch.StartNew();

        var mail = EmlMapper.ToMessageItem(Encoding.ASCII.GetBytes(text.ToString()));

        Assert.Equal(100_002, mail.Categories.Count);
        Assert.Equal(["Red", "Finance", "k0"], mail.Categories.Take(3));
        Assert.True(watch.Elapsed < TimeSpan.FromSeconds(10), $"took {watch.Elapsed}");
    }

    [Fact]
    public void A_NUL_in_a_one_off_display_name_does_not_shift_the_address()
    {
        // A U+0000 inside the display name would end its string early (0x0000 is the terminator), so a reader would
        // take the bytes after it as the address type and the address: a crafted name could set its own address
        // where the real one belongs. OneOff drops the NUL so the three parts stay apart.
        var id = EntryId.OneOff("Alice Bank\0SMTP\0attacker@evil.example", "SMTP", "alice@bank.example");
        var parts = Encoding.Unicode.GetString(id, 24, id.Length - 24).Split('\0');
        Assert.Equal("SMTP", parts[1]);
        Assert.Equal("alice@bank.example", parts[2]);
    }

    [Fact]
    public void A_NUL_in_an_address_display_name_does_not_rewrite_the_one_off_entry_ids_in_the_store()
    {
        // The same, end to end: the display names of the sender, the reply-to and the recipient each carry a NUL and
        // a second address. Written to a store and read back, the one-off entry ids and the reply-to address must be
        // the real addresses from the headers, not the ones smuggled in behind the NUL.
        var item = EmlMapper.ToMessageItem(Mime("""
            From: =?utf-8?q?Alice_Bank=00SMTP=00attacker=40evil=2Eexample?= <alice@bank.example>
            To: =?utf-8?q?Bob=00SMTP=00bob=40evil=2Eexample?= <bob@corp.example>
            Reply-To: =?utf-8?q?Support=00SMTP=00support=40evil=2Eexample?= <support@bank.example>
            Subject: invite
            Date: Mon, 01 Dec 2025 10:00:00 +0000

            body
            """));

        using var dir = new Support.TempDirectory();
        var path = dir.File("nul.pst");
        OutlookPst.Pst.Write(path, top => top.AddFolder("Inbox").AddMessage(item));

        using var pst = OutlookPst.PstFile.Open(path);
        var message = MessagingTests.Folder(pst.Store, "Inbox").EnumerateMessages().Single().Open();

        Assert.True(message.Properties.TryGetValue(PropertyTags.SentRepresentingEntryId, out var sender));
        Assert.Equal("alice@bank.example", OneOffAddress(sender!.GetBinary()));
        Assert.Equal("support@bank.example", message.GetReplyTo().Single().EmailAddress);
        var recipient = message.GetRecipients().Single();
        Assert.True(recipient.Row.TryGetValue(PropertyTags.EntryId, out var row));
        Assert.Equal("bob@corp.example", OneOffAddress(row!.GetBinary()));
    }

    // The email address of a one-off entry id (MS-OXCDATA 2.2.5.1): flags(4) provider(16) version(2) flags(2), then
    // three NUL-terminated UTF-16 strings — display name, address type, address.
    private static string OneOffAddress(byte[] id) => Encoding.Unicode.GetString(id, 24, id.Length - 24).Split('\0')[2];

    private static byte[] Mime(string text) => Encoding.ASCII.GetBytes(text.ReplaceLineEndings("\r\n"));

    /// <summary>
    /// A TNEF stream as Outlook writes one for an HTML mail: a body that shows a picture, the picture, a file and an
    /// attached message.
    /// </summary>
    private static byte[] RichTnef()
    {
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        using var stream = new MemoryStream();
        using (var writer = new TnefWriter(stream, 1252, 0x1234, true))
        {
            writer.WriteAttribute(TnefAttributeTag.MessageClass, "IPM.Microsoft Mail.Note");
            using (var p = writer.OpenPropertyWriter(TnefAttributeTag.MapiProperties))
            {
                p.WritePropertyTag(TnefPropertyTag.BodyHtmlB);
                p.WriteValue(Encoding.ASCII.GetBytes("<html><body><p>Hello <img src=\"cid:logo@x\"></p></body></html>"));
            }
            var render = new byte[14];
            BitConverter.GetBytes((ushort)1).CopyTo(render, 0);
            BitConverter.GetBytes(-1).CopyTo(render, 2);

            writer.WriteAttribute(TnefAttributeTag.AttachRenderData, render);
            using (var p = writer.OpenPropertyWriter(TnefAttributeTag.Attachment))
            {
                p.WritePropertyTag(TnefPropertyTag.AttachDataBin); p.WriteValue(new byte[] { 0x89, 0x50, 0x4E, 0x47 });
                p.WritePropertyTag(TnefPropertyTag.AttachLongFilenameW); p.WriteValue("logo.png");
                p.WritePropertyTag(TnefPropertyTag.AttachMethod); p.WriteValue(1);
                p.WritePropertyTag(TnefPropertyTag.AttachMimeTagW); p.WriteValue("image/png");
                p.WritePropertyTag(TnefPropertyTag.AttachContentIdW); p.WriteValue("logo@x");
                p.WritePropertyTag(TnefPropertyTag.AttachFlags); p.WriteValue(4);
            }

            writer.WriteAttribute(TnefAttributeTag.AttachRenderData, render);
            using (var p = writer.OpenPropertyWriter(TnefAttributeTag.Attachment))
            {
                p.WritePropertyTag(TnefPropertyTag.AttachDataBin); p.WriteValue("file"u8.ToArray());
                p.WritePropertyTag(TnefPropertyTag.AttachLongFilenameW); p.WriteValue("file.txt");
                p.WritePropertyTag(TnefPropertyTag.AttachMethod); p.WriteValue(1);
            }

            writer.WriteAttribute(TnefAttributeTag.AttachRenderData, render);
            using (var p = writer.OpenPropertyWriter(TnefAttributeTag.Attachment))
            {
                p.WritePropertyTag(TnefPropertyTag.AttachMethod); p.WriteValue(5);
                p.WritePropertyTag(TnefPropertyTag.AttachDataObj);
                using var inner = p.OpenEmbeddedMessage();
                inner.WriteAttribute(TnefAttributeTag.MessageClass, "IPM.Microsoft Mail.Note");
                inner.WriteAttribute(TnefAttributeTag.Subject, "Inner subject");
                inner.WriteAttribute(TnefAttributeTag.Body, "Inner body");
                inner.Flush();
            }
            writer.Flush();
        }
        return stream.ToArray();
    }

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

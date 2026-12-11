using System.Text;
using OutlookPst.Foundation;
using OutlookPst.Inspection;
using OutlookPst.Ltp;
using OutlookPst.Messaging;
using OutlookPst.Ndb;
using OutlookPst.Tests.Support;

namespace OutlookPst.Tests;

/// <summary>
/// What attackers have put in mails and mailboxes, as in docs/security-review-2026-12-known-patterns.md: names of
/// attachments that lead out of a folder or hide their end (K1, K2), and what Outlook acts on by itself, which the
/// report notes (K3).
/// </summary>
public sealed class ContentAttackTests : IDisposable
{
    private const string RemoteSound = @"\\203.0.113.7\share\ding.wav";
    private const string RemoteFile = @"\\203.0.113.7\share\invoice.exe";

    private readonly TempDirectory _dir = new();

    public void Dispose() => _dir.Dispose();

    [Theory]
    [InlineData("../../../.ssh/authorized_keys", "authorized_keys")]
    [InlineData(@"..\..\..\Windows\x.exe", "x.exe")]
    [InlineData(@"C:\Users\Public\x.exe", "x.exe")]
    [InlineData("Rechnung\u202Efdp.exe", "Rechnungfdp.exe")]
    [InlineData("report.pdf\0.exe", "report.pdf.exe")]
    [InlineData("a\u2066b\u2069\u200Ec\r\n.txt", "abc.txt")]
    [InlineData("  Bericht für März.txt ", "Bericht für März.txt")]
    [InlineData("C:x.exe", "C:x.exe")]
    [InlineData("..", "")]
    [InlineData("folder/", "")]
    [InlineData(null, "")]
    public void A_name_keeps_the_last_part_of_a_path_and_nothing_that_hides_or_turns_it(string? name, string expected)
    {
        Assert.Equal(expected, AttachmentNames.Clean(name));
        Assert.False(AttachmentNames.IsSuspicious(expected));
    }

    [Theory]
    [InlineData("../x", true)]
    [InlineData(@"a\b", true)]
    [InlineData("Rechnung\u202Efdp.exe", true)]
    [InlineData("a\u2067b", true)]
    [InlineData("a\0b", true)]
    [InlineData("Re: Termin 10:30.ics", false)]
    [InlineData("Bericht für März.pdf", false)]
    [InlineData("", false)]
    public void A_name_with_a_path_or_what_hides_or_turns_it_is_suspicious(string name, bool suspicious)
    {
        Assert.Equal(suspicious, AttachmentNames.IsSuspicious(name));
    }

    [Theory]
    [InlineData("report.pdf", "report.pdf")]
    [InlineData("C:x.exe", "C_x.exe")]
    [InlineData("a<b>c|d?e*f\"g", "a_b_c_d_e_f_g")]
    [InlineData("../../evil.sh", ".._.._evil.sh")]
    [InlineData("Rechnung\u202Efdp.exe", "Rechnungfdp.exe")]
    [InlineData("name. . ", "name")]
    [InlineData("CON", "_CON")]
    [InlineData("nul.txt", "_nul.txt")]
    [InlineData("com1.log", "_com1.log")]
    [InlineData("LPT\u00B9", "_LPT\u00B9")]
    [InlineData("COM10", "COM10")]
    [InlineData("console.txt", "console.txt")]
    [InlineData("...", "attachment")]
    [InlineData("", "attachment")]
    [InlineData(null, "attachment")]
    public void A_name_to_save_under_is_one_Windows_and_Unix_take_in_any_folder(string? name, string expected)
    {
        Assert.Equal(expected, AttachmentNames.ForSaving(name));
    }

    [Fact]
    public void A_long_name_to_save_under_is_shortened_before_its_extension_and_not_inside_a_character()
    {
        string pdf = AttachmentNames.ForSaving(new string('a', 300) + ".pdf");
        Assert.Equal(AttachmentNames.MaxLength, pdf.Length);
        Assert.EndsWith("a.pdf", pdf, StringComparison.Ordinal);

        // The cut falls between the two halves of the first emoji: it goes before it.
        string emoji = AttachmentNames.ForSaving(new string('a', 250) + "\U0001F600\U0001F600.txt");
        Assert.Equal(new string('a', 250) + ".txt", emoji);
        new UTF8Encoding(false, throwOnInvalidBytes: true).GetBytes(emoji);
    }

    [Fact]
    public void Names_of_attachments_from_a_mail_lose_their_path_and_what_hides_or_turns_them_in_the_store()
    {
        // RFC 2183 (2.3): a mail program takes only the last part of a path from the name of a file. The names are
        // those that led converters to write outside their folder (CVE-2025-64712, CVE-2026-29780; ytnef
        // X41-2017-002 through winmail.dat) and that hide the end of a name (MITRE ATT&CK T1036.002).
        var tnef = Convert.ToBase64String(Tnef(@"..\..\..\Windows\x.exe", "tnef"u8.ToArray()), Base64FormattingOptions.InsertLineBreaks);
        var eml = Encoding.ASCII.GetBytes($"""
            From: bob@example.com
            Subject: Names
            MIME-Version: 1.0
            Content-Type: multipart/mixed; boundary="b"

            --b
            Content-Type: text/plain

            Hello
            --b
            Content-Type: application/octet-stream
            Content-Disposition: attachment; filename="../../../.ssh/authorized_keys"

            key
            --b
            Content-Type: application/octet-stream
            Content-Disposition: attachment; filename*=utf-8''..%2F..%2Fevil.sh

            sh
            --b
            Content-Type: application/octet-stream
            Content-Disposition: attachment; filename*=utf-8''Rechnung%E2%80%AEfdp.exe

            exe
            --b
            Content-Type: application/octet-stream
            Content-Disposition: attachment; filename*=utf-8''report.pdf%00.exe

            nul
            --b
            Content-Type: application/ms-tnef; name="winmail.dat"
            Content-Disposition: attachment; filename="winmail.dat"
            Content-Transfer-Encoding: base64

            {tnef}
            --b--
            """.ReplaceLineEndings("\r\n"));
        var item = OutlookPst.Eml.EmlMapper.ToMessageItem(eml);
        var path = _dir.File("names.pst");
        Pst.Write(path, top => top.AddFolder("Mail").AddMessage(item));

        using var pst = PstFile.Open(path);
        var folder = pst.Store.IpmSubtree!.GetFolders().Single(f => f.Name == "Mail");
        var message = pst.Store.GetMessage(folder.EnumerateMessages().Single().Nid);
        var attachments = message.GetAttachments();
        Assert.Equal(
            new[] { "Rechnungfdp.exe", "authorized_keys", "evil.sh", "report.pdf.exe", "x.exe" },
            attachments.Select(a => a.FileName!).Order(StringComparer.Ordinal));
        Assert.All(attachments, a => Assert.Equal(a.FileName, a.DisplayName));
        Assert.All(attachments, a => Assert.Equal(a.FileName, a.SafeFileName));
        Assert.Equal(PstReportVerdict.Consistent, PstReport.Create(path).Verdict);
    }

    [Fact]
    public void An_attached_message_keeps_the_slash_of_its_subject_and_loses_what_hides()
    {
        var path = _dir.File("attached.pst");
        var inner = new MessageItem { Subject = "Re: Termin 10/12" };
        Pst.Write(path, top => top.AddFolder("Mail").AddMessage(new MessageItem
        {
            Subject = "Outer",
            Attachments = { new AttachmentItem { FileName = "Re: Termin 10/12\u202E", EmbeddedMessage = inner } },
        }));

        using var pst = PstFile.Open(path);
        var folder = pst.Store.IpmSubtree!.GetFolders().Single(f => f.Name == "Mail");
        var attachment = Assert.Single(pst.Store.GetMessage(folder.EnumerateMessages().Single().Nid).GetAttachments());
        Assert.Equal("Re: Termin 10/12", attachment.DisplayName);
        Assert.Null(attachment.FileName);
        Assert.Equal("Re_ Termin 10_12", attachment.SafeFileName);
    }

    [Fact]
    public void What_Outlook_acts_on_by_itself_is_noted_in_the_report()
    {
        var path = WriteMailboxWithAttacks();

        var report = PstReport.Create(path);

        Assert.Equal(PstReportVerdict.Anomalies, report.Verdict);
        // What the content gives is these findings and no more. The file is put together by Synth, which leaves the
        // allocation maps for Outlook to rebuild (maps-not-valid) and nothing else to note.
        Assert.Equal(
            ["attachment-by-reference", "attachment-name", "folder-forms", "folder-home-page", "folder-rules", "reminder-sound-remote"],
            report.Findings.Where(f => f.Area == PstFindingArea.Content).Select(f => f.Code).Distinct().Order(StringComparer.Ordinal));
        Assert.Empty(report.Findings
            .Where(f => f.Severity >= PstFindingSeverity.Notice && f.Area != PstFindingArea.Content && f.Code != "maps-not-valid")
            .Select(f => $"{f.Code}: {f.Message}"));

        // CVE-2023-23397: only the reminder whose sound lies on another machine, not the one with a local sound.
        var sound = Assert.Single(report.Findings, f => f.Code == "reminder-sound-remote");
        Assert.Equal(PstFindingSeverity.Warning, sound.Severity);
        Assert.Contains(RemoteSound, sound.Message, StringComparison.Ordinal);
        Assert.Contains("CVE-2023-23397", sound.Meaning, StringComparison.Ordinal);

        // CVE-2017-11774, and rules and forms (MITRE ATT&CK T1137.003, .004, .005).
        var homePage = Assert.Single(report.Findings, f => f.Code == "folder-home-page");
        Assert.Equal(PstFindingSeverity.Notice, homePage.Severity);
        Assert.Contains("Top of Personal Folders/Post", homePage.Message, StringComparison.Ordinal);
        Assert.Contains("2 rules", Assert.Single(report.Findings, f => f.Code == "folder-rules").Message, StringComparison.Ordinal);
        Assert.Contains("1 description", Assert.Single(report.Findings, f => f.Code == "folder-forms").Message, StringComparison.Ordinal);

        // A file on another machine in place of the content, and names that lead out of a folder or turn around.
        var reference = Assert.Single(report.Findings, f => f.Code == "attachment-by-reference");
        Assert.Contains(RemoteFile, reference.Message, StringComparison.Ordinal);
        Assert.Contains("on another machine", reference.Message, StringComparison.Ordinal);
        var names = report.Findings.Where(f => f.Code == "attachment-name").Select(f => f.Message).ToList();
        Assert.Equal(2, names.Count);
        Assert.Contains(names, m => m.Contains("../../../.ssh/authorized_keys", StringComparison.Ordinal));
        Assert.Contains(names, m => m.Contains("Rechnung\u202Efdp.exe", StringComparison.Ordinal));
        // The text of the report shows the override as \u202E, not as what it does.
        Assert.DoesNotContain('\u202E', report.ToString());

        // Outlook itself gives a cloud attachment a URL to the web: that is no finding.
        Assert.DoesNotContain(report.Findings, f => f.Message.Contains("sharepoint", StringComparison.Ordinal));
    }

    [Fact]
    public void A_name_from_the_file_is_kept_as_it_is_and_a_safe_one_is_given_to_save_it_under()
    {
        var path = WriteMailboxWithAttacks();

        using var pst = PstFile.Open(path);
        var folder = pst.Store.IpmSubtree!.GetFolders().Single(f => f.Name == "Post");
        var mail = folder.EnumerateMessages().Single(m => m.Subject == "Mail");
        var attachments = pst.Store.GetMessage(mail.Nid).GetAttachments();
        var traversal = attachments.Single(a => a.FileName == "../../../.ssh/authorized_keys");
        Assert.Equal("authorized_keys", traversal.SafeFileName);
        var turned = attachments.Single(a => a.FileName == "Rechnung\u202Efdp.exe");
        Assert.Equal("Rechnungfdp.exe", turned.SafeFileName);
        var reference = attachments.Single(a => a.Method == PstAttachMethod.ByReference);
        Assert.Equal(RemoteFile, reference.Properties.Get(0x370D).GetString());
    }

    [Fact]
    public void A_report_without_reading_the_messages_notes_the_folders_only()
    {
        var path = WriteMailboxWithAttacks();

        var report = PstReport.Create(path, new PstReportOptions { ReadMessages = false });

        Assert.Contains(report.Findings, f => f.Code == "folder-home-page");
        Assert.DoesNotContain(report.Findings, f => f.Code is "reminder-sound-remote" or "attachment-by-reference" or "attachment-name");
    }

    // A mailbox as attackers left them: a folder with a home page, rules and a form among its associated messages, a
    // reminder that plays its sound from another machine (and one that plays a local sound), and a mail whose
    // attachments refer to a file on another machine, lead out of a folder and turn their end around (and one that
    // is a link to the cloud, as Outlook makes them). The writer keeps no such names, so they are put in afterwards.
    private string WriteMailboxWithAttacks()
    {
        var path = _dir.File("attacks.pst");
        var source = _dir.File("attacks-source.pst");
        var content = "x"u8.ToArray();
        Pst.Write(source, top =>
        {
            var post = top.AddFolder("Post");
            var remote = new MessageItem { Subject = "Remote sound", MessageClass = "IPM.Appointment" };
            remote.NamedProperties.Add(NamedProperty.Text(PropertySets.Common, 0x851F, RemoteSound));
            remote.NamedProperties.Add(NamedProperty.Bool(PropertySets.Common, 0x851C, true));
            remote.NamedProperties.Add(NamedProperty.Bool(PropertySets.Common, 0x851E, true));
            post.AddMessage(remote);
            var local = new MessageItem { Subject = "Local sound", MessageClass = "IPM.Appointment" };
            local.NamedProperties.Add(NamedProperty.Text(PropertySets.Common, 0x851F, @"C:\Windows\Media\Alarm01.wav"));
            post.AddMessage(local);
            post.AddMessage(new MessageItem
            {
                Subject = "Mail",
                Attachments =
                {
                    new AttachmentItem { FileName = "reference.txt", Content = content },
                    new AttachmentItem { FileName = "traversal.txt", Content = content },
                    new AttachmentItem { FileName = "turned.txt", Content = content },
                    new AttachmentItem { FileName = "cloud.docx", Content = content },
                },
            });
        });

        var s = Synth.From(source, PstFormat.Unicode);
        using (var pst = PstFile.Open(source))
        {
            var folder = pst.Store.IpmSubtree!.GetFolders().Single(f => f.Name == "Post");
            ChangeProperties(s, pst, folder.Nid, Property.Binary(0x36DF, new byte[48]));

            var faiNid = new Nid(NidType.AssocContentsTable, folder.Nid.Index);
            var faiEntry = s.Nodes[faiNid.Value];
            uint classTag = TableContextBuilder.Tag(PropertyTags.MessageClass, PropertyType.String);
            var fai = new TableContextBuilder().AddColumn(PropertyTags.MessageClass, PropertyType.String);
            string[] classes = ["IPM.Rule.Version2.Message", "ipm.extendedrule.message", "IPM.Microsoft.FolderDesign.FormsDescription", "IPM.Microsoft.FolderDesign.NamedView"];
            for (int i = 0; i < classes.Length; i++)
                fai.AddRow(new Nid(NidType.AssocMessage, (uint)(0x4000 + i)).Value, new Dictionary<uint, byte[]> { [classTag] = Encoding.Unicode.GetBytes(classes[i]) });
            var (faiData, faiSub) = s.AddLtp(fai.Build());
            s.Blocks.Remove(faiEntry.DataBid.Value);
            s.SetNode(faiNid.Value, faiData, faiSub, faiEntry.ParentNid.Value);

            var mail = folder.EnumerateMessages().Single(m => m.Subject == "Mail").Nid;
            ChangeSubnodes(s, pst, mail, new Dictionary<Nid, Property[]>
            {
                [new Nid(NidType.Attachment, 0)] =
                [
                    Property.Int32(PropertyTags.AttachMethod, (int)PstAttachMethod.ByReference),
                    Property.Unicode(0x370D, RemoteFile),
                ],
                [new Nid(NidType.Attachment, 1)] = [Property.Unicode(PropertyTags.AttachLongFilename, "../../../.ssh/authorized_keys")],
                [new Nid(NidType.Attachment, 2)] = [Property.Unicode(PropertyTags.AttachLongFilename, "Rechnung\u202Efdp.exe")],
                [new Nid(NidType.Attachment, 3)] =
                [
                    Property.Int32(PropertyTags.AttachMethod, (int)PstAttachMethod.ByWebReference),
                    Property.Unicode(0x370D, "https://contoso.sharepoint.com/sites/team/Shared%20Documents/cloud.docx"),
                ],
            });
        }
        File.WriteAllBytes(path, s.Write());
        return path;
    }

    // Puts the property context of a node anew: with the properties it has, changed and added to as given. The block
    // it took is taken out, so that no block is left that nothing uses.
    private static void ChangeProperties(Synth s, PstFile pst, Nid nid, params Property[] changes)
    {
        var entry = s.Nodes[nid.Value];
        Assert.Equal(0UL, entry.SubnodeBid.Value);
        ulong data = Rebuild(s, pst.Nodes.OpenNode(entry), changes);
        s.Blocks.Remove(entry.DataBid.Value);
        s.SetNode(nid.Value, data, 0, entry.ParentNid.Value);
    }

    // The same for subnodes of a node, such as the attachments of a message, all at once: the list of the subnodes
    // is written anew.
    private static void ChangeSubnodes(Synth s, PstFile pst, Nid nid, Dictionary<Nid, Property[]> changes)
    {
        var entry = s.Nodes[nid.Value];
        var node = pst.Nodes.OpenNode(entry);
        var subnodes = pst.Nodes.ReadSubnodes(entry.SubnodeBid);
        var list = new List<(uint Nid, ulong Data, ulong Sub)>();
        foreach (var sub in subnodes.Values)
        {
            if (!changes.TryGetValue(sub.Nid, out var change))
            {
                list.Add((sub.Nid.Value, sub.BidData.Value, sub.BidSub.Value));
                continue;
            }
            Assert.Equal(0UL, sub.BidSub.Value);
            list.Add((sub.Nid.Value, Rebuild(s, node.GetSubnode(sub.Nid), change), 0UL));
            s.Blocks.Remove(sub.BidData.Value);
        }
        s.Blocks.Remove(entry.SubnodeBid.Value);
        s.SetNode(nid.Value, entry.DataBid.Value, s.AddSubnodes(list), entry.ParentNid.Value);
    }

    private static ulong Rebuild(Synth s, Node target, Property[] changes)
    {
        var properties = new SortedDictionary<ushort, Property>();
        foreach (var value in PropertyContext.Read(target).Values)
            properties[value.Id] = new Property(value.Id, value.Type, value.GetRawBytes());
        foreach (var change in changes) properties[change.PropId] = change;
        var builder = new PropertyContextBuilder();
        foreach (var property in properties.Values) builder.Add(property);
        var (data, sub) = s.AddLtp(builder.Build());
        Assert.Equal(0UL, sub);
        return data;
    }

    /// <summary>A small TNEF stream (winmail.dat) with one file.</summary>
    private static byte[] Tnef(string fileName, byte[] content)
    {
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        using var stream = new MemoryStream();
        using (var writer = new MimeKit.Tnef.TnefWriter(stream, 1252, 0x1234, true))
        {
            writer.WriteAttribute(MimeKit.Tnef.TnefAttributeTag.MessageClass, "IPM.Microsoft Mail.Note");
            var render = new byte[14];
            BitConverter.GetBytes((ushort)1).CopyTo(render, 0);
            BitConverter.GetBytes(-1).CopyTo(render, 2);
            writer.WriteAttribute(MimeKit.Tnef.TnefAttributeTag.AttachRenderData, render);
            writer.WriteAttribute(MimeKit.Tnef.TnefAttributeTag.AttachTitle, fileName);
            writer.WriteAttribute(MimeKit.Tnef.TnefAttributeTag.AttachData, content);
            writer.Flush();
        }
        return stream.ToArray();
    }
}

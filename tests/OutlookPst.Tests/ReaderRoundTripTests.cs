using System.Buffers.Binary;
using System.Security.Cryptography;
using OutlookPst.Foundation;
using OutlookPst.Ltp;
using OutlookPst.Messaging;
using OutlookPst.Ndb;
using OutlookPst.Tests.Support;

namespace OutlookPst.Tests;

/// <summary>Files written by OutlookPst, read back with its reader and compared with what went in and with XstReader.</summary>
public sealed class ReaderRoundTripTests : IDisposable
{
    private readonly TempDirectory _dir = new();

    public void Dispose() => _dir.Dispose();

    [Fact]
    public void The_reader_sees_the_store_XstReader_sees()
    {
        var path = _dir.File("mixed.pst");
        SampleStores.WriteMixed(path);

        using var pst = PstFile.Open(path);
        var read = ReaderSnapshot.Read(pst);

        var expected = XstSnapshot.Read(path).Folders;
        SnapshotAssert.Equal(expected, read);
        SnapshotAssert.Equal(expected, ApiSnapshot.Read(pst));
        Assert.Equal(["Invoice März", "Newsletter"], read["Inbox"].Select(m => m.Subject));
        Assert.Equal("Fwd: Original question", Assert.Single(read["Inbox/Projects"]).Subject);
    }

    [Fact]
    public void The_header_store_and_folders_read_back()
    {
        var path = _dir.File("mixed.pst");
        SampleStores.WriteMixed(path);

        using var pst = PstFile.Open(path);
        Assert.Equal(PstFormat.Unicode, pst.Format);
        Assert.Equal(BlockEncoding.None, pst.Encoding);
        Assert.False(pst.IsOst);
        Assert.Equal("Personal Folders", pst.ReadPropertyContext(Nid.MessageStore).Get(PropertyTags.DisplayName).GetString());

        var root = pst.ReadTableContext(new Nid(NidType.HierarchyTable, Nid.RootFolder.Index));
        var top = root.Rows.Select(r => new Nid(r.RowId)).Single(n => Name(pst, n) == "Top of Personal Folders");
        var folders = pst.ReadTableContext(new Nid(NidType.HierarchyTable, top.Index)).Rows
            .Select(r => (Name: r.TryGetValue(PropertyTags.DisplayName, out var v) ? v.GetString() : null, Folder: Name(pst, new Nid(r.RowId))))
            .ToList();
        Assert.Subset(folders.Select(f => f.Folder).ToHashSet(), new HashSet<string>(["Archive", "Calendar", "Contacts", "Inbox", "Sent Items"]));
        Assert.All(folders, f => Assert.Equal(f.Folder, f.Name));
    }

    [Fact]
    public void Message_properties_have_their_types_and_values()
    {
        var path = _dir.File("mixed.pst");
        SampleStores.WriteMixed(path);

        using var pst = PstFile.Open(path);
        var message = PropertyContext.Read(FindMessage(pst, "Inbox", "Invoice März"));

        var subject = message.Get(PropertyTags.Subject);
        Assert.Equal(PropertyType.String, subject.Type);
        Assert.Equal("Invoice März", subject.GetString());
        Assert.Equal("Dear Erica,\r\nthe invoice for March is attached.\r\nGrüße", message.Get(PropertyTags.Body).GetString());
        Assert.Equal(SampleStores.March, message.Get(PropertyTags.MessageDeliveryTime).GetDateTime());
        Assert.Equal(DateTimeKind.Utc, message.Get(PropertyTags.MessageDeliveryTime).GetDateTime().Kind);
        Assert.Equal(0, message.Get(PropertyTags.MessageFlags).GetInt32() & (int)PstMessageFlags.Read);
        Assert.Equal("IPM.Note", message.Get(PropertyTags.MessageClass).GetString());
        Assert.Equal(message.Values.Select(v => v.Id).Distinct().Count(), message.Count);
        Assert.Throws<InvalidOperationException>(() => subject.GetInt32());
        Assert.False(message.TryGetValue(0x6FFF, out _));
        Assert.Throws<KeyNotFoundException>(() => message.Get(0x6FFF));
    }

    [Fact]
    public void Recipients_are_the_rows_of_the_recipient_table()
    {
        var path = _dir.File("mixed.pst");
        SampleStores.WriteMixed(path);

        using var pst = PstFile.Open(path);
        var message = FindMessage(pst, "Inbox", "Invoice März");
        var recipients = TableContext.Read(message.GetSubnode(new Nid(0x692))).Rows
            .Select(r => (
                Name: r.TryGetValue(PropertyTags.DisplayName, out var n) ? n.GetString() : null,
                Address: r.TryGetValue(PropertyTags.EmailAddress, out var a) ? a.GetString() : null,
                Type: r.TryGetValue(PropertyTags.RecipientType, out var t) ? t.GetInt32() : -1))
            .ToList();

        Assert.Equal(
            [("Erica", "erica@example.com", (int)PstRecipientType.To), ("Bob", "bob@example.com", (int)PstRecipientType.Cc)],
            recipients);
    }

    [Fact]
    public void Attachments_and_an_attached_mail_read_back()
    {
        var path = _dir.File("mixed.pst");
        SampleStores.WriteMixed(path);

        using var pst = PstFile.Open(path);
        var invoice = FindMessage(pst, "Inbox", "Invoice März");
        var files = Attachments(invoice).Select(a => (
            Name: a.Get(PropertyTags.AttachLongFilename).GetString(),
            Content: a.Get(PropertyTags.AttachDataBinary).GetBinary())).ToList();
        Assert.Equal(["invoice.pdf", "empty.txt"], files.Select(f => f.Name));
        Assert.Equal(SampleStores.Bytes(100_000, seed: 1), files[0].Content);
        Assert.Empty(files[1].Content);

        var forward = FindMessage(pst, "Inbox/Projects", "Fwd: Original question");
        var attachment = Assert.Single(Attachments(forward));
        Assert.Equal(5, attachment.Get(PropertyTags.AttachMethod).GetInt32());
        var data = attachment.Get(PropertyTags.AttachDataBinary);
        Assert.Equal(PropertyType.Object, data.Type);
        var embedded = data.GetObjectNode();
        Assert.True(embedded.IsSubnode);
        Assert.Equal("Original question", PropertyContext.Read(embedded).Get(PropertyTags.Subject).GetString());
        var inner = Assert.Single(Attachments(embedded));
        Assert.Equal("inner"u8.ToArray(), inner.Get(PropertyTags.AttachDataBinary).GetBinary());
    }

    [Fact]
    public void Categories_are_found_through_the_named_property_map()
    {
        var path = _dir.File("mixed.pst");
        SampleStores.WriteMixed(path);

        using var pst = PstFile.Open(path);
        var keywords = PropertyName.FromName(PropertySets.PublicStrings, "Keywords");
        Assert.True(pst.NamedProperties.TryGetId(keywords, out ushort id));
        Assert.True(id >= 0x8000);
        Assert.True(pst.NamedProperties.TryGetName(id, out var name));
        Assert.Equal(keywords, name);

        var categories = PropertyContext.Read(FindMessage(pst, "Inbox", "Invoice März")).Get(id);
        Assert.Equal(PropertyType.MultipleString, categories.Type);
        Assert.Equal(["Finance", "Blue category"], categories.GetStringArray());
        Assert.All(pst.NamedProperties.Entries, e => Assert.True(e.Key >= 0x8000));
    }

    [Fact]
    public void A_folder_of_many_messages_keeps_its_rows_in_subnode_blocks()
    {
        var path = _dir.File("large.pst");
        SampleStores.WriteLarge(path);

        using var pst = PstFile.Open(path);
        var folder = FindFolder(pst, "Bulk");
        var contents = pst.ReadTableContext(new Nid(NidType.ContentsTable, folder.Index));
        Assert.Equal(SampleStores.ManyMessages, contents.RowCount);
        Assert.NotEmpty(contents.Node.SubnodeIds);
        Assert.True(contents.RowCount * contents.RowSize > pst.Nodes.Layout.MaxBlockDataSize, "The rows must not fit one block.");

        var subjects = contents.Rows.Select(r => r.TryGetValue(PropertyTags.Subject, out var s) ? s.GetString() : null).Order().ToList();
        Assert.Equal(Enumerable.Range(0, SampleStores.ManyMessages).Select(i => $"Message {i:D4}"), subjects);

        foreach (var row in contents.Rows.Where(r => r.Index % 97 == 0))
        {
            Assert.True(contents.TryFindRow(row.RowId, out var found));
            Assert.Equal(row.Index, found.Index);
            var message = pst.ReadPropertyContext(new Nid(row.RowId));
            Assert.Equal(row.TryGetValue(PropertyTags.Subject, out var s) ? s.GetString() : null, message.Get(PropertyTags.Subject).GetString());
        }
        Assert.False(contents.TryFindRow(0xFFFFFFF0, out _));
        Assert.Throws<ArgumentOutOfRangeException>(() => contents.GetRow(contents.RowCount));
    }

    [Fact]
    public void A_message_with_more_subnodes_than_one_block_holds_uses_a_subnode_index()
    {
        var path = _dir.File("large.pst");
        SampleStores.WriteLarge(path);

        using var pst = PstFile.Open(path);
        var message = FindMessage(pst, "Big", "Many attachments");
        byte[] subnodeRoot = pst.Nodes.ReadBlock(message.SubnodeBid);
        Assert.Equal(2, subnodeRoot[0]); // btype: subnode block
        Assert.Equal(1, subnodeRoot[1]); // cLevel: SIBLOCK

        var attachments = Attachments(message).ToList();
        Assert.Equal(SampleStores.ManyAttachments, attachments.Count);
        for (int i = 0; i < attachments.Count; i++)
        {
            Assert.Equal($"part{i:D3}.bin", attachments[i].Get(PropertyTags.AttachLongFilename).GetString());
            Assert.Equal(SampleStores.Bytes(64 + i, seed: i), attachments[i].Get(PropertyTags.AttachDataBinary).GetBinary());
        }
    }

    [Fact]
    public void An_attachment_above_one_XBLOCK_streams_from_a_two_level_data_tree()
    {
        var path = _dir.File("large.pst");
        SampleStores.WriteLarge(path);

        using var pst = PstFile.Open(path);
        var value = Assert.Single(Attachments(FindMessage(pst, "Big", "Large attachment"))).Get(PropertyTags.AttachDataBinary);
        Assert.True(value.IsInSubnode);
        Assert.Equal(SampleStores.LargeAttachmentLength, value.Length);

        using (var stream = value.OpenRead())
        {
            Assert.True(stream.CanSeek);
            Assert.Equal(SampleStores.LargeContentHash, Convert.ToHexString(SHA256.HashData(stream)));

            var expected = SampleStores.LargeContent();
            var buffer = new byte[20_000];
            foreach (long offset in new long[] { 0, 8_175, 8_176, 5_000_000, SampleStores.LargeAttachmentLength - 20_000 })
            {
                stream.Position = offset;
                stream.ReadExactly(buffer);
                Assert.True(expected.AsSpan((int)offset, buffer.Length).SequenceEqual(buffer), $"Bytes at {offset} differ.");
            }
            stream.Position = SampleStores.LargeAttachmentLength;
            Assert.Equal(0, stream.Read(buffer));
        }
        Assert.Equal(SampleStores.LargeContent(), value.GetBinary());
    }

    [Fact]
    public void A_heap_over_many_blocks_reads_back()
    {
        var path = _dir.File("large.pst");
        SampleStores.WriteLarge(path);

        using var pst = PstFile.Open(path);
        var node = FindMessage(pst, "Big", "Many properties");
        Assert.True(node.ReadData().BlockCount > 1);
        var message = PropertyContext.Read(node);
        for (int i = 0; i < SampleStores.ManyProperties; i++)
        {
            var value = message.Get((ushort)(SampleStores.FirstCustomProperty + i));
            Assert.False(value.IsInSubnode);
            Assert.Equal(SampleStores.Bytes(SampleStores.PropertySize, seed: 1000 + i), value.GetBinary());
        }
    }

    [Fact]
    public void A_large_store_reads_like_XstReader_reads_it()
    {
        var path = _dir.File("large.pst");
        SampleStores.WriteLarge(path);

        using var pst = PstFile.Open(path);
        var expected = XstSnapshot.Read(path).Folders;
        SnapshotAssert.Equal(expected, ReaderSnapshot.Read(pst));
        SnapshotAssert.Equal(expected, ApiSnapshot.Read(pst));
    }

    [Fact]
    public void A_value_above_the_length_limit_is_refused_but_streams()
    {
        var path = _dir.File("large.pst");
        SampleStores.WriteLarge(path);

        using var pst = PstFile.Open(path, new PstReadOptions { MaxValueLength = 1024 * 1024 });
        var value = Assert.Single(Attachments(FindMessage(pst, "Big", "Large attachment"))).Get(PropertyTags.AttachDataBinary);
        var ex = Assert.Throws<PstValueTooLargeException>(() => value.GetBinary());
        Assert.Equal(SampleStores.LargeAttachmentLength, ex.Length);
        Assert.Equal(1024 * 1024, ex.Limit);

        using var stream = value.OpenRead();
        Assert.Equal(SampleStores.LargeContentHash, Convert.ToHexString(SHA256.HashData(stream)));
    }

    [Fact]
    public void A_stream_reads_like_the_file()
    {
        var path = _dir.File("mixed.pst");
        SampleStores.WriteMixed(path);

        List<string> fromPath;
        using (var pst = PstFile.Open(path))
            fromPath = PstWalker.Walk(pst);

        var stream = new MemoryStream(File.ReadAllBytes(path));
        using (var pst = PstFile.Open(stream, leaveOpen: true))
            Assert.Equal(fromPath, PstWalker.Walk(pst));
        Assert.True(stream.CanRead, "leaveOpen keeps the stream open.");

        using (var pst = PstFile.Open(stream))
            Assert.Equal(fromPath, PstWalker.Walk(pst));
        Assert.False(stream.CanRead, "The stream is closed with the file.");
    }

    [Fact]
    public void The_node_and_block_trees_are_consistent()
    {
        var path = _dir.File("large.pst");
        SampleStores.WriteLarge(path);

        using var pst = PstFile.Open(path);
        var nodes = pst.Nodes.EnumerateNodes().ToList();
        Assert.Equal(nodes.Select(n => n.Nid.Value).Order(), nodes.Select(n => n.Nid.Value));
        Assert.All(nodes, n =>
        {
            Assert.True(pst.Nodes.TryFindNode(n.Nid, out var found));
            Assert.Equal(n.DataBid, found.DataBid);
        });

        var blocks = pst.Nodes.EnumerateBlocks().ToList();
        Assert.Equal(blocks.Select(b => b.Bid.Value).Order(), blocks.Select(b => b.Bid.Value));
        Assert.All(blocks.Where((_, i) => i % 50 == 0), b =>
        {
            Assert.True(pst.Nodes.TryFindBlock(b.Bid, out var found));
            Assert.Equal(b.Offset, found.Offset);
            Assert.Equal(b.Size, pst.Nodes.ReadBlock(b).Length);
        });

        Assert.False(pst.Nodes.TryFindNode(new Nid(0x7FFFFFE4), out _));
        Assert.Throws<KeyNotFoundException>(() => pst.GetNode(new Nid(0x7FFFFFE4)));
        Assert.False(pst.Nodes.TryFindBlock(new Bid(0x7FFFFFFFFFFFFFF0), out _));
    }

    internal static string Name(PstFile pst, Nid folder) =>
        pst.ReadPropertyContext(folder).TryGetValue(PropertyTags.DisplayName, out var name) ? name.GetString() : string.Empty;

    /// <summary>The folder at a path below the top of the store, e.g. "Inbox/Projects".</summary>
    internal static Nid FindFolder(PstFile pst, string path)
    {
        var folder = Children(pst, Nid.RootFolder).Single(n => Name(pst, n) == "Top of Personal Folders");
        foreach (var part in path.Split('/'))
            folder = Children(pst, folder).Single(n => Name(pst, n) == part);
        return folder;
    }

    internal static Node FindMessage(PstFile pst, string folderPath, string subject)
    {
        var folder = FindFolder(pst, folderPath);
        var contents = pst.ReadTableContext(new Nid(NidType.ContentsTable, folder.Index));
        var row = contents.Rows.Single(r => r.TryGetValue(PropertyTags.Subject, out var s) && s.GetString() == subject);
        return pst.GetNode(new Nid(row.RowId));
    }

    internal static IEnumerable<PropertyContext> Attachments(Node message) =>
        TableContext.Read(message.GetSubnode(new Nid(0x671))).Rows.Select(r => PropertyContext.Read(message.GetSubnode(new Nid(r.RowId))));

    private static IEnumerable<Nid> Children(PstFile pst, Nid folder) =>
        pst.ReadTableContext(new Nid(NidType.HierarchyTable, folder.Index)).Rows.Select(r => new Nid(r.RowId));
}

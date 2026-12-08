using OutlookPst.Foundation;
using OutlookPst.Ltp;
using OutlookPst.Messaging;
using OutlookPst.Ndb;
using OutlookPst.Tests.Support;

namespace OutlookPst.Tests;

/// <summary>
/// Files written by Outlook: mailboxes of the public Enron corpus (FERC release, converted to PST by EDRM) and two
/// test files of java-libpst. They are downloaded on first use (see <see cref="TestFiles"/>).
/// </summary>
public sealed class RealFileTests
{
    public static TheoryData<string> SmallMailboxes => ["south", "harris", "pereira"];

    [Theory]
    [MemberData(nameof(SmallMailboxes))]
    public async Task An_Enron_mailbox_reads_like_XstReader_reads_it(string mailbox)
    {
        var path = await Mailbox(mailbox);

        using var pst = PstFile.Open(path);
        Assert.Equal(PstFormat.Unicode, pst.Format);
        Assert.Equal(BlockEncoding.Permute, pst.Encoding);
        var read = ReaderSnapshot.Read(pst);
        Assert.NotEmpty(read.Values.SelectMany(m => m));

        SnapshotAssert.Equal(XstSnapshot.Read(path).Folders, read);
    }

    [Theory]
    [MemberData(nameof(SmallMailboxes))]
    public async Task The_messaging_API_reads_an_Enron_mailbox_like_XstReader_reads_it(string mailbox)
    {
        var path = await Mailbox(mailbox);

        using var pst = PstFile.Open(path);
        var store = pst.Store;
        Assert.Equal("Top of Personal Folders", store.IpmSubtree?.Name);
        Assert.Equal("Deleted Items", store.GetSpecialFolder(SpecialFolder.DeletedItems)?.Name);
        SnapshotAssert.Equal(XstSnapshot.Read(path).Folders, ApiSnapshot.Read(pst));
        AssertDetails(path, pst);
        Assert.Equal(0, ApiWalker.Walk(pst).Damaged);
    }

    [Fact]
    public async Task The_largest_Enron_mailbox_has_the_recipients_and_bodies_XstReader_finds()
    {
        var path = await TestFiles.EnronLay();

        using var pst = PstFile.Open(path);
        var details = AssertDetails(path, pst);
        Assert.True(details.Values.SelectMany(m => m).Sum(m => m.Recipients.Count) > 50_000);
        Assert.True(details.Values.SelectMany(m => m).Count(m => m.BodyFormat == "Rtf") > 20);
    }

    [Fact]
    public async Task The_HTML_bodies_of_an_OST_read_like_XstReader_reads_them()
    {
        var path = await TestFiles.Ost2013();

        using var pst = PstFile.Open(path);
        var store = pst.Store;
        // The store of an OST names its folders with entry IDs of Exchange, not of the file: only the Inbox, which
        // the receive folder table names by node, is known.
        Assert.Null(store.IpmSubtree);
        Assert.Equal("Inbox", store.GetSpecialFolder(SpecialFolder.Inbox)?.Name);
        Assert.Equal("IPM_SUBTREE", store.GetSpecialFolder(SpecialFolder.Inbox)?.Parent?.Name);
        Assert.Equal(0, ApiWalker.Walk(pst).Damaged);
        var details = AssertDetails(path, pst);
        var html = details.Values.SelectMany(m => m).Where(m => m.BodyFormat == "Html").Select(m => m.Body).ToList();
        Assert.Equal(3, html.Count);
        Assert.All(html, body => Assert.False(string.IsNullOrWhiteSpace(body)));
    }

    [Fact]
    public async Task The_items_of_an_Outlook_file_read_through_the_messaging_API()
    {
        var path = await TestFiles.DistributionList();

        using var pst = PstFile.Open(path);
        Assert.Equal(0, ApiWalker.Walk(pst).Damaged);
        var details = AssertDetails(path, pst);
        var rtf = Assert.Single(details.Values.SelectMany(m => m), m => m.BodyFormat == "Rtf");
        Assert.StartsWith("{\\rtf1", rtf.Body);

        var store = pst.Store;
        var items = new List<PstMessage>();
        void Walk(PstFolder folder)
        {
            items.AddRange(folder.EnumerateMessages().Select(s => s.Open()));
            foreach (var child in folder.GetFolders()) Walk(child);
        }
        Walk(store.RootFolder);
        var contact = items.First(m => m.MessageClass == "IPM.Contact");
        // PidLidEmail1EmailAddress, three after PidLidEmail1DisplayName.
        Assert.True(contact.TryGetNamedValue(PropertyName.FromLid(PropertySets.Address, ItemsLids.Email1DisplayName + 3), out var email));
        Assert.Equal("contact1@rjohnson.id.au", email.GetString());
        Assert.Contains(items, m => m.MessageClass == "IPM.DistList");
        Assert.NotNull(store.GetSpecialFolder(SpecialFolder.Contacts));
        Assert.NotNull(store.GetSpecialFolder(SpecialFolder.Calendar));
    }

    [Theory]
    [MemberData(nameof(SmallMailboxes))]
    public async Task Every_node_of_an_Enron_mailbox_reads_with_checksums_verified(string mailbox)
    {
        using var pst = PstFile.Open(await Mailbox(mailbox), new PstReadOptions { VerifyChecksums = true });
        var lines = PstWalker.Walk(pst);
        Assert.True(lines.Count > 10_000, $"Only {lines.Count} values read.");
    }

    [Fact]
    public async Task The_largest_Enron_mailbox_has_the_folders_and_subjects_XstReader_finds()
    {
        var path = await TestFiles.EnronLay();

        using var pst = PstFile.Open(path);
        var read = ReaderSnapshot.Read(pst);
        var expected = XstSnapshot.Read(path);

        Assert.Equal(expected.Folders.Keys.Order(StringComparer.Ordinal), read.Keys.Order(StringComparer.Ordinal));
        foreach (var (folder, messages) in expected.Folders)
            Assert.Equal(messages.Select(m => m.Subject), read[folder].Select(m => m.Subject));
        Assert.True(read.Values.Sum(m => m.Count) > 14_000);
        Assert.True(read.Values.SelectMany(m => m).Sum(m => m.Attachments.Count) > 1_000);
    }

    [Fact]
    public async Task An_OST_with_4K_pages_and_compressed_blocks_reads_to_the_end()
    {
        using var pst = PstFile.Open(await TestFiles.Ost2013());
        Assert.Equal(PstFormat.Unicode4K, pst.Format);
        Assert.True(pst.IsOst);
        Assert.Equal(36, pst.Header.Version);
        Assert.Contains(pst.Nodes.EnumerateBlocks(), b => b.IsCompressed);

        var lines = PstWalker.Walk(pst);
        Assert.True(lines.Count > 1_000, $"Only {lines.Count} values read.");

        var folders = new List<string>();
        void Walk(Nid folder, string prefix)
        {
            if (!pst.Nodes.TryGetNode(new Nid(NidType.HierarchyTable, folder.Index), out var hierarchy))
                return;
            foreach (var row in TableContext.Read(hierarchy).Rows)
            {
                var child = new Nid(row.RowId);
                var name = pst.ReadPropertyContext(child).Get(PropertyTags.DisplayName).GetString();
                folders.Add(prefix + name);
                Walk(child, prefix + name + "/");
            }
        }
        Walk(Nid.RootFolder, string.Empty);
        Assert.Contains("Root - Mailbox/IPM_SUBTREE/Inbox", folders);
        Assert.Contains("Root - Mailbox/IPM_SUBTREE/Inbox/Testing/Sampler", folders);
        Assert.Contains("Root - Mailbox/IPM_SUBTREE/Sent Items", folders);
    }

    [Fact]
    public async Task A_contact_group_written_by_Outlook_has_the_folders_and_subjects_XstReader_finds()
    {
        var path = await TestFiles.DistributionList();

        using var pst = PstFile.Open(path);
        PstWalker.Walk(pst);
        var read = ReaderSnapshot.Read(pst);
        // XstReader takes the sender of a contact from the contents table, which has no such column here; the
        // contact itself names "Unknown". So only the folders and subjects are compared.
        var expected = XstSnapshot.Read(path).Folders;
        Assert.Equal(expected.Keys.Order(StringComparer.Ordinal), read.Keys.Order(StringComparer.Ordinal));
        foreach (var (folder, messages) in expected)
            Assert.Equal(messages.Select(m => m.Subject), read[folder].Select(m => m.Subject));

        var classes = pst.Nodes.EnumerateNodes()
            .Where(n => n.Nid.Type == NidType.NormalMessage)
            .Select(n => pst.ReadPropertyContext(n.Nid).TryGetValue(PropertyTags.MessageClass, out var c) ? c.GetString() : null)
            .ToList();
        Assert.Contains("IPM.DistList", classes);
        Assert.Contains("IPM.Contact", classes);
    }

    [Fact]
    public async Task The_named_properties_of_an_Outlook_file_resolve_both_ways()
    {
        using var pst = PstFile.Open(await TestFiles.DistributionList());
        var map = pst.NamedProperties;
        Assert.True(map.Count > 50, $"Only {map.Count} named properties.");
        foreach (var (id, name) in map.Entries)
        {
            Assert.True(map.TryGetId(name, out ushort back), $"{name} has no ID.");
            Assert.Equal(id, back);
        }
        // PidLidEmail1DisplayName, a property of every contact.
        Assert.True(map.TryGetId(PropertyName.FromLid(PropertySets.Address, 0x8080), out _));
    }

    [Fact]
    public async Task Reading_in_parallel_gives_what_reading_in_sequence_gives()
    {
        using var pst = PstFile.Open(await TestFiles.EnronSouth());
        var expected = PstWalker.Walk(pst);

        var results = new List<string>[8];
        Parallel.For(0, results.Length, new ParallelOptions { MaxDegreeOfParallelism = 8 }, i => results[i] = PstWalker.Walk(pst));

        Assert.All(results, r => Assert.Equal(expected, r));
    }

    [Fact]
    public async Task Reading_a_stream_in_parallel_gives_what_reading_in_sequence_gives()
    {
        var bytes = await File.ReadAllBytesAsync(await TestFiles.DistributionList(), TestContext.Current.CancellationToken);
        using var pst = PstFile.Open(new MemoryStream(bytes));
        var expected = PstWalker.Walk(pst);

        var results = new List<string>[8];
        Parallel.For(0, results.Length, new ParallelOptions { MaxDegreeOfParallelism = 8 }, i => results[i] = PstWalker.Walk(pst));

        Assert.All(results, r => Assert.Equal(expected, r));
    }

    /// <summary>The recipients and bodies the messaging API reads are those XstReader reads, in the format it picks.</summary>
    private static Dictionary<string, List<MessageDetails>> AssertDetails(string path, PstFile pst)
    {
        var expected = XstSnapshot.Details(path);
        var read = ApiSnapshot.Details(pst, (folder, index) =>
            expected.TryGetValue(folder, out var messages) && index < messages.Count ? messages[index].BodyFormat : null);
        SnapshotAssert.Equal(expected, read);
        return read;
    }

    private static Task<string> Mailbox(string name) => name switch
    {
        "south" => TestFiles.EnronSouth(),
        "harris" => TestFiles.EnronHarris(),
        "pereira" => TestFiles.EnronPereira(),
        _ => throw new ArgumentOutOfRangeException(nameof(name)),
    };
}

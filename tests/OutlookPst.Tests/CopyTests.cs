using System.Diagnostics;
using OutlookPst.Foundation;
using OutlookPst.Ltp;
using OutlookPst.Messaging;
using OutlookPst.Ndb;
using OutlookPst.Tests.Support;

namespace OutlookPst.Tests;

/// <summary>
/// A file copied as it is, with messages and folders left out and others added: what is not touched stays byte for
/// byte, the folders that change agree with themselves again, and other readers read the result.
/// </summary>
public sealed class CopyTests : IDisposable
{
    private static readonly Guid AppProperties = new("6e4f3d1a-2b8c-4f7e-9a51-0c3d2e1f4a5b");

    private readonly TempDirectory _dir = new();

    public void Dispose() => _dir.Dispose();

    public static TheoryData<string> RealFiles => ["south", "harris", "pereira", "dist-list", .. TestFiles.SmallNames.Where(n => !n.StartsWith("ansi"))];

    [Theory]
    [MemberData(nameof(RealFiles))]
    public async Task An_unchanged_copy_of_an_Outlook_file_holds_every_node_as_it_was(string name)
    {
        var path = await RealFile(name);
        var copy = Copy(path);

        using var source = PstFile.Open(path);
        using var result = PstFile.Open(copy);
        Assert.Empty(NodeComparison.Differences(source, result));
        Assert.Equal(StoreConsistency.Problems(source), StoreConsistency.Problems(result));
        SnapshotAssert.Equal(ApiSnapshot.Read(source), ApiSnapshot.Read(result));
        SnapshotAssert.Equal(XstSnapshot.Read(path).Folders, XstSnapshot.Read(copy).Folders);
    }

    [Fact]
    public void An_unchanged_copy_of_a_large_store_holds_every_node_as_it_was()
    {
        var path = _dir.File("large.pst");
        SampleStores.WriteLarge(path);
        var copy = Copy(path);

        using var source = PstFile.Open(path);
        using var result = PstFile.Open(copy);
        Assert.Empty(NodeComparison.Differences(source, result));
        Assert.Empty(StoreConsistency.Problems(result));
    }

    [Fact]
    public void A_message_nested_as_deep_as_the_writer_goes_is_copied_and_read_to_the_bottom()
    {
        // Each message attached to a message takes two lists of subnodes, the attachment's and the message's.
        var path = _dir.File("nested.pst");
        Pst.Write(path, top => top.AddFolder("Inbox").AddMessage(StoreWriterTests.Nested(PstConstants.MaxAttachedMessageDepth)));
        var copy = Copy(path);

        using var source = PstFile.Open(path);
        using var result = PstFile.Open(copy);
        Assert.Empty(NodeComparison.Differences(source, result));
        var current = result.Store.IpmSubtree!.GetFolders().Single(f => f.Name == "Inbox").EnumerateMessages().Single().Open();
        for (int depth = 0; depth < PstConstants.MaxAttachedMessageDepth; depth++)
        {
            Assert.Equal($"Level {depth}", current.Subject);
            current = Assert.Single(current.GetAttachments()).OpenMessage();
        }
        Assert.Equal("Innermost", current.GetBodyText());
        Assert.Empty(current.GetAttachments());
    }

    [Fact]
    public void Messages_left_out_are_gone_and_only_their_folder_is_written_anew()
    {
        var path = Mixed();
        Nid invoice = MessageNid(path, "Inbox", "Invoice März");
        var copy = Copy(path, leaveOut: [invoice]);

        using var source = PstFile.Open(path);
        using var result = PstFile.Open(copy);
        var inbox = Folder(result, "Inbox");
        Assert.Equal(["Newsletter"], inbox.EnumerateMessages().Select(m => m.Subject));
        Assert.Equal(1, inbox.ContentCount);
        Assert.Equal(0, inbox.UnreadCount);
        Assert.False(result.Nodes.TryFindNode(invoice, out _));
        Assert.Empty(StoreConsistency.Problems(result));

        // The Inbox and the hierarchy table of the folder above it are written anew; everything else is copied.
        var top = result.Store.IpmSubtree!;
        var rewritten = new HashSet<uint>
        {
            inbox.Nid.Value, new Nid(NidType.ContentsTable, inbox.Nid.Index).Value,
            new Nid(NidType.HierarchyTable, top.Nid.Index).Value,
        };
        Assert.Equal([$"{invoice} is missing"], NodeComparison.Differences(source, result, nid => rewritten.Contains(nid.Value)));
        var xst = XstSnapshot.Read(copy);
        Assert.Equal(["Newsletter"], xst.SubjectsIn("Inbox"));
        Assert.Equal(["Fwd: Original question"], xst.SubjectsIn("Inbox/Projects"));
    }

    [Fact]
    public void A_folder_left_out_goes_with_its_subfolders_and_messages()
    {
        var path = Mixed();
        Nid projects;
        Nid forward;
        using (var pst = PstFile.Open(path))
        {
            var folder = Folder(pst, "Inbox", "Projects");
            projects = folder.Nid;
            forward = folder.EnumerateMessages().Single().Nid;
        }
        var copy = Copy(path, leaveOut: [projects]);

        using var result = PstFile.Open(copy);
        var inbox = Folder(result, "Inbox");
        Assert.Empty(inbox.GetFolders());
        Assert.False(inbox.HasSubfolders);
        Assert.Equal(2, inbox.ContentCount);
        Assert.False(result.Nodes.TryFindNode(projects, out _));
        Assert.False(result.Nodes.TryFindNode(forward, out _));
        Assert.False(result.Nodes.TryFindNode(new Nid(NidType.ContentsTable, projects.Index), out _));
        Assert.Empty(StoreConsistency.Problems(result));
        Assert.DoesNotContain("Inbox/Projects", XstSnapshot.Read(copy).Folders.Keys);
    }

    [Fact]
    public void The_folders_Outlook_needs_cannot_be_left_out()
    {
        var path = Mixed();
        var target = _dir.File("refused.pst");
        using var source = PstFile.Open(path);
        var store = source.Store;
        var refused = new[]
        {
            store.IpmSubtree!.Nid, Nid.RootFolder, store.GetSpecialFolder(SpecialFolder.Inbox)!.Nid,
            store.GetSpecialFolder(SpecialFolder.SentItems)!.Nid, store.GetSpecialFolder(SpecialFolder.DeletedItems)!.Nid,
            new Nid(NidType.NormalMessage, 0x7FFFFF),
            new Nid(NidType.Attachment, 1),
        };
        foreach (var nid in refused)
        {
            var options = new PstCopyOptions();
            options.LeaveOut.Add(nid);
            Assert.Throws<ArgumentException>(() => PstExportSession.CreateCopy(source, target, options));
            Assert.False(File.Exists(target), $"Leaving out {nid} left a file behind.");
        }
    }

    [Fact]
    public void A_message_attached_as_deep_as_the_writer_goes_is_copied()
    {
        // Each message attached in a message is two lists of subnodes below it: one of its attachment, one its own.
        var path = _dir.File("nested.pst");
        using (var session = Pst.Create(path))
        {
            var innermost = StoreWriterTests.Nested(PstConstants.MaxAttachedMessageDepth);
            var deepest = innermost;
            while (deepest.Attachments.Count > 0) deepest = deepest.Attachments[0].EmbeddedMessage!;
            deepest.Attachments.Add(new AttachmentItem { FileName = "large.bin", Content = new byte[20_000] });
            session.AddMessage("Inbox", innermost, "IPF.Note");
            Assert.Empty(session.Complete().Failures);
        }

        var copy = _dir.File("nested-copy.pst");
        using (var source = PstFile.Open(path))
        using (var session = PstExportSession.CreateCopy(source, copy))
            Assert.Empty(session.Complete().Failures);

        using var result = PstFile.Open(copy);
        var message = Assert.Single(Folder(result, "Inbox").EnumerateMessages()).Open();
        for (int depth = 0; depth < PstConstants.MaxAttachedMessageDepth; depth++)
            message = Assert.Single(message.GetAttachments()).OpenMessage();
        Assert.Equal($"Level {PstConstants.MaxAttachedMessageDepth}", message.Subject);
        Assert.Equal(20_000, Assert.Single(message.GetAttachments()).GetContent().Length);
    }

    [Fact]
    public void Folder_names_with_the_separator_of_paths_in_them_are_copied_and_kept_apart()
    {
        // A name of a file can hold the character that separates the names of a path built from names.
        var source = _dir.File("odd-names.pst");
        using (var session = Pst.Create(source))
        {
            session.SetSpecialFolder("Odd\u001FInbox", SpecialFolder.Inbox);
            session.AddMessage("A/B\u001FC", StoreWriterTests.Mail("In B-C", read: true));
            Assert.Empty(session.Complete().Failures);
        }

        var copy = _dir.File("odd-names-copy.pst");
        using (var pst = PstFile.Open(source))
        using (var session = PstExportSession.CreateCopy(pst, copy))
        {
            session.AddMessage(FolderPath.FromNames("A", "B", "C"), StoreWriterTests.Mail("In C", read: true));
            Assert.Empty(session.Complete().Failures);
        }

        using var result = PstFile.Open(copy);
        Assert.Equal("Odd\u001FInbox", result.Store.GetSpecialFolder(SpecialFolder.Inbox)!.Name);
        Assert.Equal(["In B-C"], Folder(result, "A", "B\u001FC").EnumerateMessages().Select(m => m.Subject));
        Assert.Equal(["In C"], Folder(result, "A", "B", "C").EnumerateMessages().Select(m => m.Subject));
    }

    [Fact]
    public void Items_added_to_a_copy_land_in_its_folders_by_name()
    {
        var path = Mixed();
        var copy = _dir.File("copy.pst");
        using (var source = PstFile.Open(path))
        using (var session = PstExportSession.CreateCopy(source, copy))
        {
            session.AddMessage("Inbox", StoreWriterTests.Mail("New in the Inbox", read: false));
            session.AddMessage("Archive", StoreWriterTests.Mail("Archived", read: true));
            session.AddMessage(FolderPath.FromNames("Inbox", "Projects", "2027"), StoreWriterTests.Mail("Plan", read: true));
            session.AddContact("Contacts", new ContactItem { DisplayName = "Max Muster", Email = "max@example.com" });
            Assert.Empty(session.Complete().Failures);
        }

        using var result = PstFile.Open(copy);
        Assert.Equal("Personal Folders", result.Store.DisplayName);
        var inbox = Folder(result, "Inbox");
        Assert.Equal(SpecialFolder.Inbox, inbox.SpecialFolder);
        Assert.Equal(["Invoice März", "New in the Inbox", "Newsletter"], inbox.EnumerateMessages().Select(m => m.Subject).Order());
        Assert.Equal(2, inbox.UnreadCount);
        Assert.Equal(["Archived"], Folder(result, "Archive").EnumerateMessages().Select(m => m.Subject));
        Assert.Equal(["Plan"], Folder(result, "Inbox", "Projects", "2027").EnumerateMessages().Select(m => m.Subject));
        Assert.Equal(["Erica Mustermann", "Max Muster"], Folder(result, "Contacts").EnumerateMessages().Select(m => m.Subject).Order());
        Assert.Equal(["Finance", "Blue category"], Message(result, "Invoice März").Categories);
        Assert.Empty(StoreConsistency.Problems(result));

        var xst = XstSnapshot.Read(copy);
        Assert.Equal(["Invoice März", "New in the Inbox", "Newsletter"], xst.SubjectsIn("Inbox"));
        Assert.Equal(["Plan"], xst.SubjectsIn("Inbox/Projects/2027"));
        Assert.Equal(["Re: Plan 2027"], xst.SubjectsIn("Sent Items"));
    }

    [Fact]
    public void Named_properties_keep_their_meaning_and_new_names_are_added_to_the_map()
    {
        var path = Mixed();
        var copy = _dir.File("copy.pst");
        using (var source = PstFile.Open(path))
        using (var session = PstExportSession.CreateCopy(source, copy))
        {
            var mail = StoreWriterTests.Mail("Tagged", read: true);
            mail.Categories.Add("Red category");
            mail.NamedProperties.Add(NamedProperty.Text(AppProperties, 0x0001, "id-42"));
            session.AddMessage("Inbox", mail);
            Assert.Empty(session.Complete().Failures);
        }

        using var result = PstFile.Open(copy);
        using var original = PstFile.Open(path);
        foreach (var (id, name) in original.NamedProperties.Entries)
        {
            Assert.True(result.NamedProperties.TryGetName(id, out var kept));
            Assert.Equal(name, kept);
        }
        Assert.Equal(original.NamedProperties.Count + 1, result.NamedProperties.Count);
        var tagged = Message(result, "Tagged");
        Assert.Equal(["Red category"], tagged.Categories);
        Assert.True(tagged.TryGetNamedValue(PropertyName.FromLid(AppProperties, 0x0001), out var value));
        Assert.Equal("id-42", value.GetString());
        Assert.Equal(["Finance", "Blue category"], Message(result, "Invoice März").Categories);
        Assert.Empty(StoreConsistency.Problems(result));
    }

    [Fact]
    public void Roles_given_on_a_copy_are_written_to_the_store_and_the_old_ones_stay()
    {
        var path = Mixed();
        var copy = _dir.File("copy.pst");
        using (var source = PstFile.Open(path))
        using (var session = PstExportSession.CreateCopy(source, copy))
        {
            session.SetSpecialFolder("Archive", SpecialFolder.Drafts);
            session.SetSpecialFolder("Posteingang", SpecialFolder.Inbox);
            session.AddMessage("Posteingang", StoreWriterTests.Mail("Delivered", read: false));
            Assert.Empty(session.Complete().Failures);
        }

        using var result = PstFile.Open(copy);
        var store = result.Store;
        Assert.Equal("Posteingang", store.GetSpecialFolder(SpecialFolder.Inbox)?.Name);
        Assert.Equal("Archive", store.GetSpecialFolder(SpecialFolder.Drafts)?.Name);
        Assert.Equal("Sent Items", store.GetSpecialFolder(SpecialFolder.SentItems)?.Name);
        Assert.Null(store.GetSpecialFolder(SpecialFolder.Calendar));
        Assert.Equal("Deleted Items", store.GetSpecialFolder(SpecialFolder.DeletedItems)?.Name);
        Assert.Equal(2, Folder(result, "Inbox").ContentCount);
        Assert.Empty(StoreConsistency.Problems(result));
    }

    [Fact]
    public void Giving_the_folders_the_roles_they_have_changes_nothing()
    {
        var path = Mixed();
        var copy = _dir.File("copy.pst");
        using (var source = PstFile.Open(path))
        using (var session = PstExportSession.CreateCopy(source, copy))
        {
            session.SetSpecialFolder("Inbox", SpecialFolder.Inbox);
            session.SetSpecialFolder("Sent Items", SpecialFolder.SentItems);
            session.EnsureFolder("Calendar", "IPF.Appointment");
            session.EnsureFolder("Contacts", "IPF.Contact");
            Assert.Empty(session.Complete().Failures);
        }

        using var source2 = PstFile.Open(path);
        using var result = PstFile.Open(copy);
        Assert.Empty(NodeComparison.Differences(source2, result));
    }

    [Fact]
    public void A_copy_updated_again_and_again_keeps_what_each_run_added()
    {
        var path = Mixed();
        var current = path;
        for (int run = 1; run <= 3; run++)
        {
            var next = _dir.File($"run{run}.pst");
            using (var source = PstFile.Open(current))
            {
                var options = new PstCopyOptions();
                // Each run replaces the contacts it wrote before.
                foreach (var contact in Folder(source, "Contacts").EnumerateMessages())
                    options.LeaveOut.Add(contact.Nid);
                using var session = PstExportSession.CreateCopy(source, next, options);
                session.AddMessage("Inbox", StoreWriterTests.Mail($"Run {run}", read: run % 2 == 0));
                session.AddContact("Contacts", new ContactItem { DisplayName = $"Contact {run}", Email = $"c{run}@example.com" });
                Assert.Empty(session.Complete().Failures);
            }
            current = next;
        }

        using var result = PstFile.Open(current);
        var inbox = Folder(result, "Inbox");
        Assert.Equal(["Invoice März", "Newsletter", "Run 1", "Run 2", "Run 3"], inbox.EnumerateMessages().Select(m => m.Subject).Order());
        Assert.Equal(3, inbox.UnreadCount);
        Assert.Equal(["Contact 3"], Folder(result, "Contacts").EnumerateMessages().Select(m => m.Subject));
        Assert.Empty(StoreConsistency.Problems(result));
        Assert.Equal(["Contact 3"], XstSnapshot.Read(current).SubjectsIn("Contacts"));
    }

    [Fact]
    public void A_large_folder_loses_and_gains_rows()
    {
        var path = _dir.File("large.pst");
        SampleStores.WriteLarge(path);
        List<Nid> bulk;
        using (var pst = PstFile.Open(path))
            bulk = Folder(pst, "Bulk").EnumerateMessages().Select(m => m.Nid).ToList();
        var copy = _dir.File("copy.pst");
        using (var source = PstFile.Open(path))
        {
            var options = new PstCopyOptions();
            foreach (var nid in bulk.Where((_, i) => i % 3 == 0)) options.LeaveOut.Add(nid);
            using var session = PstExportSession.CreateCopy(source, copy, options);
            for (int i = 0; i < 500; i++)
                session.AddMessage("Bulk", StoreWriterTests.Mail($"Added {i:D3}", read: i % 2 == 0));
            Assert.Empty(session.Complete().Failures);
        }

        using var result = PstFile.Open(copy);
        int kept = bulk.Count - (bulk.Count + 2) / 3;
        var folder = Folder(result, "Bulk");
        Assert.Equal(kept + 500, folder.ContentCount);
        Assert.Equal(kept + 500, folder.EnumerateMessages().Count());
        Assert.Empty(StoreConsistency.Problems(result));
        Assert.Equal(kept + 500, XstSnapshot.Read(copy).In("Bulk").Count);
    }

    [Fact]
    public async Task A_message_left_out_also_leaves_the_search_folders_that_list_it()
    {
        var path = await TestFiles.EnronHarris();
        Nid left;
        int searchRows;
        using (var pst = PstFile.Open(path))
        {
            var search = pst.ReadTableContext(new Nid(0x730));
            Assert.Equal(TableContext.WideClientSignature, pst.Nodes.ReadData(pst.Nodes.GetNode(new Nid(0x730)).DataBid).ReadBlock(0)[3]);
            searchRows = search.RowCount;
            left = new Nid(search.GetRow(5).RowId);
            Assert.True(pst.Nodes.TryFindNode(left, out var message));
            Assert.Equal(NidType.NormalMessage, left.Type);
            Assert.NotEqual(0x723u, message.ParentNid.Value);
        }
        var copy = Copy(path, leaveOut: [left]);

        using var source = PstFile.Open(path);
        using var result = PstFile.Open(copy);
        var rows = result.ReadTableContext(new Nid(0x730));
        Assert.Equal(searchRows - 1, rows.RowCount);
        Assert.False(rows.TryFindRow(left.Value, out _));
        Assert.Equal(searchRows - 1, result.ReadPropertyContext(new Nid(0x723)).Get(PropertyTags.ContentCount).GetInt32());
        Assert.Equal(source.ReadTableContext(new Nid(0x730)).Columns.Select(c => c.Tag), rows.Columns.Select(c => c.Tag));
        // The file lists a message in the search folder that it no longer has, which stays so; a count in a hierarchy
        // table that is one off is right again, as the row is written anew for the folder that lost the message.
        var before = StoreConsistency.Problems(source);
        var after = StoreConsistency.Problems(result);
        Assert.Contains(after, p => p.Contains("lists 204404"));
        Assert.Subset(before.ToHashSet(), after.ToHashSet());
        Assert.Equal(XstSnapshot.Read(path).Folders.Values.Sum(m => m.Count) - 1, XstSnapshot.Read(copy).Folders.Values.Sum(m => m.Count));
    }

    [Fact]
    public async Task Calendars_contacts_and_distribution_lists_of_an_Outlook_file_stay_when_mails_are_left_out()
    {
        var path = await TestFiles.DistributionList();
        var options = new List<Nid>();
        using (var pst = PstFile.Open(path))
            foreach (var folder in AllFolders(pst.Store.IpmSubtree!))
                foreach (var message in folder.EnumerateMessages())
                    if (message.MessageClass == "IPM.Note")
                        options.Add(message.Nid);
        var copy = Copy(path, leaveOut: options);

        using var source = PstFile.Open(path);
        using var result = PstFile.Open(copy);
        var before = AllFolders(source.Store.IpmSubtree!).SelectMany(f => f.EnumerateMessages()).Where(m => m.MessageClass != "IPM.Note")
            .Select(m => (m.MessageClass, m.Subject)).Order().ToList();
        var after = AllFolders(result.Store.IpmSubtree!).SelectMany(f => f.EnumerateMessages()).Select(m => (m.MessageClass, m.Subject)).Order().ToList();
        Assert.NotEmpty(before);
        Assert.Equal(before, after);
        Assert.Equal(StoreConsistency.Problems(source), StoreConsistency.Problems(result));
    }

    [Fact]
    public async Task A_folder_left_out_of_an_Outlook_file_is_taken_off_its_search_lists()
    {
        var path = await TestFiles.DistributionList();
        Nid? left = null;
        string? name = null;
        string? copy = null;
        using (var pst = PstFile.Open(path))
        {
            // The first folder below the top that holds no role and is not above one.
            foreach (var folder in AllFolders(pst.Store.IpmSubtree!).Skip(1))
            {
                try
                {
                    copy = Copy(path, leaveOut: [folder.Nid]);
                    (left, name) = (folder.Nid, folder.Name);
                    break;
                }
                catch (ArgumentException)
                {
                }
            }
        }
        Assert.NotNull(left);
        uint index = left.Value.Index;

        using var source = PstFile.Open(path);
        using var result = PstFile.Open(copy!);
        Assert.False(result.Nodes.TryFindNode(left.Value, out _));
        var domain = source.Nodes.ReadData(source.Nodes.GetNode(new Nid(0x261)).DataBid).ToArray();
        Assert.Contains(Enumerable.Range(0, domain.Length / 4), i => new Nid(BitConverter.ToUInt32(domain, i * 4)).Index == index);
        var after = result.Nodes.ReadData(result.Nodes.GetNode(new Nid(0x261)).DataBid).ToArray();
        Assert.Equal(domain.Length - 4, after.Length);
        Assert.DoesNotContain(Enumerable.Range(0, after.Length / 4), i => new Nid(BitConverter.ToUInt32(after, i * 4)).Index == index);
        Assert.Equal(StoreConsistency.Problems(source), StoreConsistency.Problems(result));
        Assert.DoesNotContain(name, XstSnapshot.Read(copy!).Folders.Keys);
    }

    [Fact]
    public void Only_a_Unicode_PST_is_copied()
    {
        var path = Mixed();
        var ansi = _dir.File("ansi.pst");
        NdbRewriter.Rewrite(path, ansi, PstFormat.Ansi, BlockEncoding.None);
        var target = _dir.File("ansi-copy.pst");
        using var source = PstFile.Open(ansi);
        Assert.Throws<NotSupportedException>(() => PstExportSession.CreateCopy(source, target));
        Assert.False(File.Exists(target));
    }

    [Fact]
    public async Task An_OST_is_not_copied()
    {
        var path = await TestFiles.Ost2013();
        var target = _dir.File("ost-copy.pst");
        using var source = PstFile.Open(path);
        Assert.Throws<NotSupportedException>(() => PstExportSession.CreateCopy(source, target));
        Assert.False(File.Exists(target));
    }

    [Fact]
    public void A_copy_is_not_written_over_its_source()
    {
        var path = Mixed();
        long length = new FileInfo(path).Length;
        using (var source = PstFile.Open(path))
            Assert.Throws<ArgumentException>(() => PstExportSession.CreateCopy(source, Path.Combine(_dir.Path, ".", "mixed.pst")));
        Assert.Equal(length, new FileInfo(path).Length);
        using var again = PstFile.Open(path);
        Assert.Empty(StoreConsistency.Problems(again));
    }

    [Fact]
    public void A_copy_is_not_written_over_its_source_through_a_symbolic_link()
    {
        var path = Mixed();
        var bytes = File.ReadAllBytes(path);
        var link = _dir.File("link.pst");
        var folder = _dir.File("linked-folder");
        try
        {
            File.CreateSymbolicLink(link, path);
            Directory.CreateSymbolicLink(folder, _dir.Path);
        }
        catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
        {
            Assert.Skip($"Symbolic links cannot be made here: {ex.Message}");
        }

        using (var source = PstFile.Open(path))
        {
            Assert.Throws<ArgumentException>(() => PstExportSession.CreateCopy(source, link));
            Assert.Throws<ArgumentException>(() => PstExportSession.CreateCopy(source, Path.Combine(folder, "mixed.pst")));
        }
        Assert.Equal(bytes, File.ReadAllBytes(path));
        Assert.True(File.Exists(link));
    }

    [Fact]
    public void A_copy_is_not_written_over_its_source_through_a_hard_link()
    {
        // Two names of one file that no path comparison tells apart: the open source keeps the copy from taking it.
        var path = Mixed();
        var bytes = File.ReadAllBytes(path);
        var link = _dir.File("hard-link.pst");
        var make = OperatingSystem.IsWindows()
            ? new ProcessStartInfo("cmd.exe", ["/c", "mklink", "/H", link, path])
            : new ProcessStartInfo("ln", [path, link]);
        make.RedirectStandardOutput = make.RedirectStandardError = true;
        using (var process = Process.Start(make)!)
        {
            process.WaitForExit();
            if (process.ExitCode != 0) Assert.Skip($"A hard link cannot be made here: {process.StandardError.ReadToEnd()}");
        }

        using (var source = PstFile.Open(path))
            Assert.Throws<IOException>(() => PstExportSession.CreateCopy(source, link));
        Assert.Equal(bytes, File.ReadAllBytes(path));
        Assert.True(File.Exists(link));
        using var again = PstFile.Open(path);
        Assert.Empty(StoreConsistency.Problems(again));
    }

    [Fact]
    public void A_copy_leaves_a_file_another_program_has_open_as_it_is()
    {
        var path = Mixed();
        var target = _dir.File("open-elsewhere.pst");
        File.WriteAllBytes(target, [1, 2, 3]);
        using (var other = new FileStream(target, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
        using (var source = PstFile.Open(path))
            Assert.Throws<IOException>(() => PstExportSession.CreateCopy(source, target));
        Assert.Equal([1, 2, 3], File.ReadAllBytes(target));
    }

    [Fact]
    public void A_copy_replaces_a_file_that_is_there()
    {
        var path = Mixed();
        var target = _dir.File("replaced.pst");
        File.WriteAllBytes(target, new byte[1 << 20]);
        using (var source = PstFile.Open(path))
        using (var session = PstExportSession.CreateCopy(source, target))
            session.Complete();
        using var copy = PstFile.Open(target);
        Assert.Empty(StoreConsistency.Problems(copy));
        Assert.True(new FileInfo(target).Length < 1 << 20);
    }

    [Fact]
    public void A_damaged_source_is_refused_and_leaves_no_file()
    {
        var path = Mixed();
        var bytes = File.ReadAllBytes(path);
        BlockEntry block;
        using (var pst = PstFile.Open(path))
        {
            var message = Folder(pst, "Sent Items").EnumerateMessages().Single().Nid;
            block = pst.Nodes.ReadData(pst.Nodes.GetNode(message).DataBid).GetBlockEntry(0);
        }
        bytes[block.Offset + 10] ^= 0xFF;
        var damaged = _dir.File("damaged.pst");
        File.WriteAllBytes(damaged, bytes);

        var target = _dir.File("damaged-copy.pst");
        using var source = PstFile.Open(damaged);
        Assert.Throws<PstFormatException>(() => PstExportSession.CreateCopy(source, target));
        Assert.False(File.Exists(target));
    }

    [Fact]
    public void A_damaged_message_can_be_skipped_and_is_left_out_as_if_named()
    {
        // An attachment of the invoice is damaged: the message itself is written before that shows, and undone.
        var path = Mixed();
        Nid invoice = MessageNid(path, "Inbox", "Invoice März");
        var bytes = File.ReadAllBytes(path);
        using (var pst = PstFile.Open(path))
        {
            var message = pst.Nodes.GetNode(invoice);
            var largest = pst.Nodes.ReadSubnodes(message.SubnodeBid).Values
                .Select(e => pst.Nodes.ReadData(e.BidData)).MaxBy(d => d.BlockCount)!;
            var block = largest.GetBlockEntry(largest.BlockCount - 1);
            bytes[block.Offset + 10] ^= 0xFF;
        }
        var damaged = _dir.File("damaged.pst");
        File.WriteAllBytes(damaged, bytes);

        var skipped = new List<Nid>();
        var copy = _dir.File("skipped.pst");
        var named = _dir.File("named.pst");
        using (var source = PstFile.Open(damaged))
        {
            var options = new PstCopyOptions { DamagedMessage = (nid, ex) => skipped.Add(nid) };
            using (var session = PstExportSession.CreateCopy(source, copy, options))
                session.Complete();
            var leaveOut = new PstCopyOptions();
            leaveOut.LeaveOut.Add(invoice);
            using (var session = PstExportSession.CreateCopy(source, named, leaveOut))
                session.Complete();
        }

        Assert.Equal([invoice], skipped);
        using var result = PstFile.Open(copy);
        var inbox = Folder(result, "Inbox");
        Assert.Equal(["Newsletter"], inbox.EnumerateMessages().Select(m => m.Subject));
        Assert.Equal(0, inbox.UnreadCount);
        Assert.Empty(StoreConsistency.Problems(result));
        // Nothing of the invoice is left behind: the file is the one written when it is named.
        Assert.Equal(File.ReadAllBytes(named), File.ReadAllBytes(copy));

        // Without the callback the damage stops the copy.
        var target = _dir.File("stopped.pst");
        using (var source = PstFile.Open(damaged))
            Assert.Throws<PstFormatException>(() => PstExportSession.CreateCopy(source, target));
        Assert.False(File.Exists(target));
    }

    [Fact]
    public void A_copy_can_be_given_another_name()
    {
        var path = Mixed();
        var copy = _dir.File("renamed.pst");
        using (var source = PstFile.Open(path))
        {
            var options = new PstCopyOptions { StoreDisplayName = "Archiv 2026" };
            using var session = PstExportSession.CreateCopy(source, copy, options);
            session.Complete();
        }
        using var result = PstFile.Open(copy);
        Assert.Equal("Archiv 2026", result.Store.DisplayName);
        Assert.Empty(StoreConsistency.Problems(result));
    }

    [Fact]
    public void A_copy_reports_how_far_it_is_and_can_be_cancelled()
    {
        var path = _dir.File("large.pst");
        SampleStores.WriteLarge(path);
        var reports = new List<PstCopyProgress>();
        using (var source = PstFile.Open(path))
        {
            var options = new PstCopyOptions { Progress = new Recorder<PstCopyProgress>(reports.Add) };
            using var session = PstExportSession.CreateCopy(source, _dir.File("large-copy.pst"), options);
            session.Complete();
        }
        Assert.True(reports.Count > 2);
        Assert.All(reports, r => Assert.Equal(reports[^1].NodeCount, r.NodeCount));
        Assert.Equal(reports[^1].NodeCount, reports[^1].NodesCopied);
        Assert.Equal(reports.Select(r => r.NodesCopied).Order(), reports.Select(r => r.NodesCopied));

        // Cancelled half way: nothing is left of the copy.
        var target = _dir.File("cancelled.pst");
        using var cancel = new CancellationTokenSource();
        using (var source = PstFile.Open(path))
        {
            var options = new PstCopyOptions
            {
                CancellationToken = cancel.Token,
                Progress = new Recorder<PstCopyProgress>(r => { if (r.NodesCopied * 2 >= r.NodeCount) cancel.Cancel(); }),
            };
            Assert.ThrowsAny<OperationCanceledException>(() => PstExportSession.CreateCopy(source, target, options));
        }
        Assert.False(File.Exists(target));

        // Cancelled when the messages are copied and the folders are not yet written: nothing is left either.
        using var late = new CancellationTokenSource();
        using (var source = PstFile.Open(path))
        {
            using var session = PstExportSession.CreateCopy(source, target, new PstCopyOptions { CancellationToken = late.Token });
            Assert.True(File.Exists(target));
            late.Cancel();
            Assert.ThrowsAny<OperationCanceledException>(() => session.Complete());
        }
        Assert.False(File.Exists(target));
    }

    // ----- helpers -----

    private sealed class Recorder<T>(Action<T> report) : IProgress<T>
    {
        public void Report(T value) => report(value);
    }

    private string Mixed()
    {
        var path = _dir.File("mixed.pst");
        if (!File.Exists(path)) SampleStores.WriteMixed(path);
        return path;
    }

    private string Copy(string path, IEnumerable<Nid>? leaveOut = null)
    {
        var copy = _dir.File(Path.GetFileNameWithoutExtension(path) + "-copy.pst");
        using var source = PstFile.Open(path);
        var options = new PstCopyOptions();
        foreach (var nid in leaveOut ?? []) options.LeaveOut.Add(nid);
        using var session = PstExportSession.CreateCopy(source, copy, options);
        Assert.Empty(session.Complete().Failures);
        return copy;
    }

    private static Task<string> RealFile(string name) => name switch
    {
        "south" => TestFiles.EnronSouth(),
        "harris" => TestFiles.EnronHarris(),
        "pereira" => TestFiles.EnronPereira(),
        "dist-list" => TestFiles.DistributionList(),
        _ => TestFiles.Small(name),
    };

    private static PstFolder Folder(PstFile pst, params string[] names)
    {
        var folder = pst.Store.IpmSubtree!;
        foreach (var name in names)
            folder = folder.GetFolders().Single(f => f.Name == name);
        return folder;
    }

    private static Nid MessageNid(string path, string folder, string subject)
    {
        using var pst = PstFile.Open(path);
        return Folder(pst, folder).EnumerateMessages().Single(m => m.Subject == subject).Nid;
    }

    private static PstMessage Message(PstFile pst, string subject) =>
        AllFolders(pst.Store.IpmSubtree!).SelectMany(f => f.EnumerateMessages()).Single(m => m.Subject == subject).Open();

    private static IEnumerable<PstFolder> AllFolders(PstFolder folder)
    {
        yield return folder;
        foreach (var child in folder.GetFolders())
            foreach (var inner in AllFolders(child))
                yield return inner;
    }
}

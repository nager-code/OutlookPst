using OutlookPst.Foundation;
using OutlookPst.Ltp;
using OutlookPst.Messaging;
using OutlookPst.Ndb;
using OutlookPst.Tests.Support;

namespace OutlookPst.Tests;

/// <summary>
/// Folders found by what they are rather than by what they are called: by their role
/// (<see cref="FolderPath.FromSpecialFolder"/>), whatever the language of the file, and by their node ID
/// (<see cref="FolderPath.FromNid"/>), wherever a change puts them. A file changed in place can be kept from getting
/// folders an item names by mistake (<see cref="PstUpdateOptions.CreateMissingFolders"/>).
/// </summary>
public sealed class FolderAddressTests : IDisposable
{
    private static readonly DateTime March = new(2026, 3, 2, 9, 0, 0, DateTimeKind.Utc);

    private readonly TempDirectory _dir = new();

    public void Dispose() => _dir.Dispose();

    [Fact]
    public void Items_go_to_the_folder_with_a_role_whatever_it_is_called()
    {
        var path = German();
        using (var session = PstExportSession.Update(path))
        {
            session.AddMessage(FolderPath.FromSpecialFolder(SpecialFolder.Inbox), Mail("Neu", read: false));
            session.AddMessage(FolderPath.FromSpecialFolder(SpecialFolder.Inbox, "Projekte", "2026/27"), Mail("Plan", read: true));
            session.AddMessage(FolderPath.FromSpecialFolder(SpecialFolder.DeletedItems), Mail("Weg", read: true));
            session.Add(FolderPath.FromSpecialFolder(SpecialFolder.Calendar),
                new AppointmentItem { Subject = "Termin", StartUtc = March, EndUtc = March.AddHours(1) });
            Assert.Empty(session.Complete().Failures);
        }

        using var pst = PstFile.Open(path);
        // No "Inbox", "Deleted Items" or "Calendar" next to the folders that have the roles.
        Assert.Equal(["Gelöschte Elemente", "Kalender", "Posteingang"], Names(pst.Store.IpmSubtree!));
        var inbox = pst.Store.GetSpecialFolder(SpecialFolder.Inbox)!;
        Assert.Equal("Posteingang", inbox.Name);
        Assert.Equal(["Alt", "Neu"], Subjects(inbox));
        Assert.Equal(1, inbox.UnreadCount);
        Assert.Equal(["Plan"], Subjects(Below(inbox, "Projekte", "2026/27")));
        Assert.Equal(["Weg"], Subjects(pst.Store.GetSpecialFolder(SpecialFolder.DeletedItems)!));
        Assert.Equal(["Termin"], Subjects(pst.Store.GetSpecialFolder(SpecialFolder.Calendar)!));
    }

    [Fact]
    public void A_role_no_folder_has_goes_to_the_folder_of_its_English_name_which_gets_the_role()
    {
        var path = _dir.File("new.pst");
        using (var session = PstExportSession.Create(path))
        {
            session.AddMessage(FolderPath.FromSpecialFolder(SpecialFolder.SentItems), Mail("Sent", read: true));
            session.AddMessage("Sent Items", Mail("Sent too", read: true));
            session.AddMessage(FolderPath.FromSpecialFolder(SpecialFolder.DeletedItems), Mail("Gone", read: true));
            // A role given to a folder before is where the path leads from then on.
            session.SetSpecialFolder("Entwürfe", SpecialFolder.Drafts);
            session.AddMessage(FolderPath.FromSpecialFolder(SpecialFolder.Drafts), Mail("Draft", read: true));
            Assert.Empty(session.Complete().Failures);
        }

        using var pst = PstFile.Open(path);
        Assert.Equal(["Deleted Items", "Entwürfe", "Sent Items"], Names(pst.Store.IpmSubtree!));
        var sent = pst.Store.GetSpecialFolder(SpecialFolder.SentItems)!;
        Assert.Equal("Sent Items", sent.Name);
        Assert.Equal(["Sent", "Sent too"], Subjects(sent));
        Assert.Equal(["Gone"], Subjects(pst.Store.GetSpecialFolder(SpecialFolder.DeletedItems)!));
        Assert.Equal(["Draft"], Subjects(pst.Store.GetSpecialFolder(SpecialFolder.Drafts)!));
    }

    [Fact]
    public void Deleted_items_go_to_the_folder_of_that_name_when_the_file_names_none()
    {
        // A new store has a deleted items folder from the start; a file that is changed may name none.
        var path = _dir.File("unnamed.pst");
        Pst.Write(path, top => top.AddFolder("Inbox").AddMessage(Mail("Old", read: true)));
        using (var file = PstExportSession.InPlaceFile.Open(path, handle => new UpdateTarget(handle, ownsHandle: false)))
        {
            Assert.True(file.File.Nodes.TryGetNode(Nid.MessageStore, out var node));
            var store = new PropertyContextBuilder();
            foreach (var value in PropertyContext.Read(node).Values)
                if (value.Id != PropertyTags.IpmWastebasketEntryId)
                    store.Add(new Property(value.Id, value.Type, value.GetRawBytes()));
            file.Updater.AddNode(Nid.MessageStore, DataTreeBuilder.BuildFromBlocks(file.Updater, store.Build().MainBlocks), new Bid(0), new Nid(0));
            file.Updater.Commit();
        }

        using (var session = PstExportSession.Update(path))
        {
            session.AddMessage(FolderPath.FromSpecialFolder(SpecialFolder.DeletedItems), Mail("Gone", read: true));
            Assert.Empty(session.Complete().Failures);
        }

        using var pst = PstFile.Open(path);
        Assert.Equal(["Deleted Items", "Inbox"], Names(pst.Store.IpmSubtree!));
        Assert.Equal(["Gone"], Subjects(pst.Store.GetSpecialFolder(SpecialFolder.DeletedItems)!));
        Assert.Empty(StoreConsistency.Problems(pst));
    }

    [Fact]
    public void A_folder_of_the_file_is_found_by_its_node_ID_after_it_is_renamed_and_moved()
    {
        var path = German(top => top.AddFolder("Archiv").AddFolder("2025"));
        Nid archive, inbox, top;
        using (var pst = PstFile.Open(path))
        {
            top = pst.Store.IpmSubtree!.Nid;
            archive = Below(pst.Store.IpmSubtree!, "Archiv").Nid;
            inbox = pst.Store.GetSpecialFolder(SpecialFolder.Inbox)!.Nid;
        }

        var options = new PstUpdateOptions();
        options.RenameFolder(archive, "Ablage");
        options.Move(archive, inbox);
        using (var session = PstExportSession.Update(path, options))
        {
            session.AddMessage(FolderPath.FromNid(archive), Mail("Abgelegt", read: true));
            session.AddMessage(FolderPath.FromNid(archive, "2025"), Mail("Vom letzten Jahr", read: true));
            session.AddMessage(FolderPath.FromNid(archive, "2026"), Mail("Von diesem Jahr", read: true));
            session.AddMessage(FolderPath.FromNid(top, "Oben"), Mail("Oben", read: true));
            Assert.Empty(session.Complete().Failures);
        }

        using var changed = PstFile.Open(path);
        Assert.Equal(["Gelöschte Elemente", "Kalender", "Oben", "Posteingang"], Names(changed.Store.IpmSubtree!));
        var moved = Below(changed.Store.IpmSubtree!, "Posteingang", "Ablage");
        Assert.Equal(archive, moved.Nid);
        Assert.Equal(["Abgelegt"], Subjects(moved));
        Assert.Equal(["2025", "2026"], Names(moved));
        Assert.Equal(["Vom letzten Jahr"], Subjects(Below(moved, "2025")));
        Assert.Equal(["Von diesem Jahr"], Subjects(Below(moved, "2026")));
        Assert.Equal(["Oben"], Subjects(Below(changed.Store.IpmSubtree!, "Oben")));
    }

    [Fact]
    public void A_node_ID_that_is_no_folder_of_the_file_is_refused_where_it_is_given()
    {
        var path = German();
        Nid message, root;
        using (var pst = PstFile.Open(path))
        {
            message = pst.Store.GetSpecialFolder(SpecialFolder.Inbox)!.EnumerateMessages().Single().Nid;
            root = pst.Store.RootFolder.Nid;
        }

        using (var session = PstExportSession.Update(path))
        {
            Assert.Throws<ArgumentException>("folderPath", () => session.AddMessage(FolderPath.FromNid(message), Mail("x", read: true)));
            Assert.Throws<ArgumentException>("folderPath", () => session.AddMessage(FolderPath.FromNid(root), Mail("x", read: true)));
            // Not in the task: in the call.
            Assert.Throws<ArgumentException>("folderPath", () =>
            {
                _ = session.AddMessageAsync(FolderPath.FromNid(new Nid(0x7FFFFFE2)), Mail("x", read: true),
                    cancellationToken: TestContext.Current.CancellationToken);
            });
            Assert.Throws<ArgumentException>("folderPath", () => session.EnsureFolder(FolderPath.FromNid(message, "Sub")));
            session.AddMessage("Posteingang", Mail("Still fine", read: true));
            Assert.Empty(session.Complete().Failures);
        }

        // A new file has no folders a caller knows the node IDs of.
        using var created = PstExportSession.Create(_dir.File("new.pst"));
        Assert.Throws<ArgumentException>("folderPath", () => created.AddMessage(FolderPath.FromNid(Nid.RootFolder), Mail("x", read: true)));
        created.Complete();
    }

    [Fact]
    public void A_file_changed_in_place_can_be_kept_from_getting_folders_an_item_names()
    {
        var path = German();
        PstExportResult result;
        using (var session = PstExportSession.Update(path, new PstUpdateOptions { CreateMissingFolders = false }))
        {
            session.AddMessage("Inbox", Mail("Lost", read: true));
            session.AddMessage(FolderPath.FromSpecialFolder(SpecialFolder.Journal), Mail("No journal", read: true));
            session.AddMessage("Posteingang/Projekte", Mail("No such folder", read: true));
            session.AddMessage(FolderPath.FromSpecialFolder(SpecialFolder.Inbox), Mail("Found", read: true));
            // Folders asked for are made all the same.
            session.EnsureFolder("Neu");
            session.AddMessage("neu", Mail("In the new folder", read: true));
            result = session.Complete();
        }

        Assert.Equal(["Lost", "No journal", "No such folder"], result.Failures.Select(f => f.Subject));
        Assert.All(result.Failures, f => Assert.Equal("folderPath", Assert.IsType<ArgumentException>(f.Error).ParamName));
        Assert.Contains("'<Journal>'", result.Failures[1].Error.Message, StringComparison.Ordinal);

        using var pst = PstFile.Open(path);
        Assert.Equal(["Gelöschte Elemente", "Kalender", "Neu", "Posteingang"], Names(pst.Store.IpmSubtree!));
        Assert.Equal(["Alt", "Found"], Subjects(pst.Store.GetSpecialFolder(SpecialFolder.Inbox)!));
        Assert.Empty(Names(pst.Store.GetSpecialFolder(SpecialFolder.Inbox)!));
        Assert.Equal(["In the new folder"], Subjects(Below(pst.Store.IpmSubtree!, "Neu")));
    }

    [Fact]
    public void A_missing_folder_stops_a_change_that_stops_on_an_item_error()
    {
        var path = German();
        byte[] before = File.ReadAllBytes(path);
        using (var session = PstExportSession.Update(path, new PstUpdateOptions { CreateMissingFolders = false }))
        {
            session.StopOnItemError = true;
            session.AddMessage("Inbox", Mail("Lost", read: true));
            Assert.Equal("folderPath", Assert.Throws<ArgumentException>(() => session.Complete()).ParamName);
        }
        Assert.Equal(before, File.ReadAllBytes(path));
    }

    [Fact]
    public void A_role_given_by_a_path_that_starts_at_a_role_goes_to_later_parts_by_the_path_it_had()
    {
        var path = _dir.File("split.pst");
        PstExportResult result;
        using (var session = Pst.CreateSplit(path, maxBytesPerFile: 1_000_000))
        {
            session.SetSpecialFolder("Eingang", SpecialFolder.Inbox);
            session.SetSpecialFolder(FolderPath.FromSpecialFolder(SpecialFolder.Inbox, "Entwürfe"), SpecialFolder.Drafts);
            // Given again, the Inbox role comes after the Drafts role in the list a later part goes by.
            session.SetSpecialFolder("Eingang", SpecialFolder.Inbox);
            session.AddMessage(FolderPath.FromSpecialFolder(SpecialFolder.Drafts), Mail("First part", read: true));
            Assert.NotNull(session.Checkpoint());
            session.AddMessage(FolderPath.FromSpecialFolder(SpecialFolder.Drafts), Mail("Second part", read: true));
            result = session.Complete();
        }

        Assert.Equal(2, result.Parts.Count);
        foreach (var (part, subject) in result.Parts.Zip(["First part", "Second part"]))
        {
            using var pst = PstFile.Open(part.Name);
            Assert.Equal(["Deleted Items", "Eingang"], Names(pst.Store.IpmSubtree!));
            var drafts = pst.Store.GetSpecialFolder(SpecialFolder.Drafts)!;
            Assert.Equal(Below(pst.Store.IpmSubtree!, "Eingang", "Entwürfe").Nid, drafts.Nid);
            Assert.Equal([subject], Subjects(drafts));
        }
    }

    [Fact]
    public void A_folder_of_a_copy_found_by_its_node_ID_is_found_by_its_path_in_the_parts_after_the_copy()
    {
        var source = _dir.File("mixed.pst");
        SampleStores.WriteMixed(source);
        PstExportResult result;
        using (var pst = PstFile.Open(source))
        {
            var projects = Below(pst.Store.IpmSubtree!, "Inbox", "Projects").Nid;
            using var session = PstExportSession.CreateCopyWithRegionLimit(pst, _dir.File("copy.pst"), null, regionLimit: 64);
            for (int i = 0; i < 40; i++)
            {
                var mail = Mail($"Added {i:D2}", read: true);
                mail.Attachments.Add(new AttachmentItem { FileName = "data.bin", Content = SampleStores.Bytes(1_000_000, seed: i) });
                session.AddMessage(FolderPath.FromNid(projects, "Added"), mail);
            }
            result = session.Complete();
        }

        Assert.Empty(result.Failures);
        Assert.True(result.Parts.Count > 1, $"Expected several parts, got {result.Parts.Count}");
        var added = new List<string>();
        foreach (var part in result.Parts)
        {
            using var pst = PstFile.Open(part.Name);
            Assert.Single(pst.Store.IpmSubtree!.GetFolders(), f => f.Name == "Inbox");
            added.AddRange(Subjects(Below(pst.Store.IpmSubtree!, "Inbox", "Projects", "Added")));
        }
        Assert.Equal(Enumerable.Range(0, 40).Select(i => $"Added {i:D2}"), added.Order());
    }

    [Fact]
    public void A_path_that_starts_at_a_role_or_node_ID_has_no_names_to_split()
    {
        Assert.Equal(["Inbox", "a/b"], FolderPath.Split(FolderPath.FromNames("Inbox", "a/b")));
        Assert.Throws<ArgumentException>("path", () => FolderPath.Split(FolderPath.FromSpecialFolder(SpecialFolder.Inbox, "a")));
        Assert.Throws<ArgumentException>("path", () => FolderPath.Split(FolderPath.FromNid(new Nid(0x8022))));
        Assert.Throws<ArgumentOutOfRangeException>("kind", () => FolderPath.FromSpecialFolder((SpecialFolder)99));
        Assert.Throws<ArgumentException>("names", () => FolderPath.FromSpecialFolder(SpecialFolder.Inbox, "a\u001Fb"));
    }

    // A file whose folders have German names: the Inbox, the deleted items folder and the calendar have their roles.
    private string German(Action<FolderItem>? more = null)
    {
        var path = _dir.File("de.pst");
        Pst.Write(path, top =>
        {
            var inbox = top.AddFolder("Posteingang");
            inbox.SpecialFolder = SpecialFolder.Inbox;
            inbox.AddMessage(Mail("Alt", read: true));
            top.AddFolder("Gelöschte Elemente").SpecialFolder = SpecialFolder.DeletedItems;
            top.AddFolder("Kalender").SpecialFolder = SpecialFolder.Calendar;
            more?.Invoke(top);
        });
        return path;
    }

    private static MessageItem Mail(string subject, bool read) => StoreWriterTests.Mail(subject, read);

    private static PstFolder Below(PstFolder folder, params string[] names)
    {
        foreach (var name in names)
            folder = folder.GetFolders().Single(f => f.Name == name);
        return folder;
    }

    private static string[] Names(PstFolder folder) => folder.GetFolders().Select(f => f.Name).Order(StringComparer.Ordinal).ToArray();

    private static string[] Subjects(PstFolder folder) =>
        folder.EnumerateMessages().Select(m => m.Subject ?? string.Empty).Order(StringComparer.Ordinal).ToArray();
}

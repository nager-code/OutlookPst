using Microsoft.Win32.SafeHandles;
using OutlookPst.Foundation;
using OutlookPst.Ltp;
using OutlookPst.Messaging;
using OutlookPst.Ndb;
using OutlookPst.Tests.Support;

namespace OutlookPst.Tests;

/// <summary>
/// A file changed in place: it holds what a copy with the same changes holds, node for node; its allocation maps,
/// reference counts and B-trees agree with themselves; other readers read it; and a change that stops at any write
/// leaves the file as it was or as it would be.
/// </summary>
public sealed class UpdateTests : IDisposable
{
    private static readonly Guid AppProperties = new("6e4f3d1a-2b8c-4f7e-9a51-0c3d2e1f4a5b");

    private readonly TempDirectory _dir = new();

    public void Dispose() => _dir.Dispose();

    // ----- what a change does -----

    [Fact]
    public void An_update_that_changes_nothing_writes_nothing()
    {
        var path = Mixed();
        byte[] before = File.ReadAllBytes(path);
        using (var session = PstExportSession.Update(path))
            session.Complete();
        Assert.Equal(before, File.ReadAllBytes(path));
    }

    [Fact]
    public void Counting_the_references_of_a_sound_file_changes_nothing_an_update_writes()
    {
        // A sound file counts every reference as it should: counted first, an update writes what it writes without.
        var path = Mixed();
        byte[] before = File.ReadAllBytes(path);
        var options = new PstUpdateOptions { VerifyReferenceCounts = true };
        using (var session = PstExportSession.Update(path, options))
            session.Complete();
        Assert.Equal(before, File.ReadAllBytes(path));

        Nid invoice = MessageNid(path, "Invoice März");
        byte[] Delete(string name, bool verify)
        {
            var work = _dir.File(name);
            File.Copy(path, work);
            var change = new PstUpdateOptions { VerifyReferenceCounts = verify };
            change.LeaveOut.Add(invoice);
            using (var session = PstExportSession.Update(work, change))
                Assert.Empty(session.Complete().Failures);
            return File.ReadAllBytes(work);
        }
        Assert.Equal(Delete("trusted.pst", verify: false), Delete("counted.pst", verify: true));
    }

    [Fact]
    public void A_message_left_out_is_deleted_and_only_its_folder_changes()
    {
        var path = Mixed();
        Nid invoice = MessageNid(path, "Invoice März");
        var updated = AssertSameAsCopy(path, o => o.LeaveOut.Add(invoice));

        using var pst = PstFile.Open(updated);
        var inbox = Folder(pst, "Inbox");
        Assert.Equal(["Newsletter"], inbox.EnumerateMessages().Select(m => m.Subject));
        Assert.Equal(0, inbox.UnreadCount);
        Assert.False(pst.Nodes.TryFindNode(invoice, out _));
        Assert.Equal(["Newsletter"], XstSnapshot.Read(updated).SubjectsIn("Inbox"));
    }

    [Fact]
    public void Items_added_in_place_land_in_the_folders_by_name()
    {
        var path = Mixed();
        var updated = AssertSameAsCopy(path, add: session =>
        {
            session.AddMessage("Inbox", StoreWriterTests.Mail("New in the Inbox", read: false));
            session.AddMessage(FolderPath.FromNames("Inbox", "Projects", "2027"), StoreWriterTests.Mail("Plan", read: true));
            session.AddContact("Contacts", new ContactItem { DisplayName = "Max Muster", Email = "max@example.com" });
        });

        using var pst = PstFile.Open(updated);
        var inbox = Folder(pst, "Inbox");
        Assert.Equal(["Invoice März", "Newsletter", "New in the Inbox"], inbox.EnumerateMessages().Select(m => m.Subject));
        Assert.Equal(2, inbox.UnreadCount);
        Assert.Equal(["Plan"], Folder(pst, "Inbox", "Projects", "2027").EnumerateMessages().Select(m => m.Subject));
        var xst = XstSnapshot.Read(updated);
        Assert.Equal(["Invoice März", "New in the Inbox", "Newsletter"], xst.SubjectsIn("Inbox"));
        Assert.Equal(["Plan"], xst.SubjectsIn("Inbox/Projects/2027"));
    }

    [Fact]
    public void A_message_moved_leaves_its_folder_for_the_other()
    {
        var path = Mixed();
        Nid invoice = MessageNid(path, "Invoice März");
        Nid archive = FolderNid(path, "Archive");
        var updated = AssertSameAsCopy(path, o => o.Move(invoice, archive));

        using var pst = PstFile.Open(updated);
        var inbox = Folder(pst, "Inbox");
        Assert.Equal(["Newsletter"], inbox.EnumerateMessages().Select(m => m.Subject));
        Assert.Equal(0, inbox.UnreadCount);
        var moved = Folder(pst, "Archive");
        var row = Assert.Single(moved.EnumerateMessages());
        Assert.Equal(invoice, row.Nid);
        Assert.Equal(1, moved.UnreadCount);
        var message = row.Open();
        Assert.Equal(["invoice.pdf", "empty.txt"], message.GetAttachments().Select(a => a.FileName));
        Assert.Equal(["Finance", "Blue category"], message.Categories);
        Assert.Equal(["Invoice März"], XstSnapshot.Read(updated).SubjectsIn("Archive"));
    }

    [Fact]
    public void A_folder_moved_takes_its_subfolders_and_messages_with_it()
    {
        var path = Mixed();
        Nid projects = FolderNid(path, "Inbox", "Projects");
        Nid archive = FolderNid(path, "Archive");
        var updated = AssertSameAsCopy(path, o => o.Move(projects, archive), session =>
            session.AddMessage(FolderPath.FromNames("Archive", "Projects"), StoreWriterTests.Mail("Added after the move", read: true)));

        using var pst = PstFile.Open(updated);
        Assert.Empty(Folder(pst, "Inbox").GetFolders());
        Assert.False(Folder(pst, "Inbox").HasSubfolders);
        Assert.True(Folder(pst, "Archive").HasSubfolders);
        var moved = Folder(pst, "Archive", "Projects");
        Assert.Equal(projects, moved.Nid);
        Assert.Equal(["Fwd: Original question", "Added after the move"], moved.EnumerateMessages().Select(m => m.Subject));
        Assert.Equal(archive, moved.Parent!.Nid);
        var xst = XstSnapshot.Read(updated);
        Assert.DoesNotContain("Inbox/Projects", xst.Folders.Keys);
        Assert.Equal(["Added after the move", "Fwd: Original question"], xst.SubjectsIn("Archive/Projects"));
    }

    [Fact]
    public void A_folder_renamed_is_found_by_its_new_name()
    {
        var path = Mixed();
        Nid archive = FolderNid(path, "Archive");
        var updated = AssertSameAsCopy(path, o => o.RenameFolder(archive, "Archiv 2026"), session =>
            session.AddMessage("Archiv 2026", StoreWriterTests.Mail("Filed", read: true)));

        using var pst = PstFile.Open(updated);
        var renamed = Folder(pst, "Archiv 2026");
        Assert.Equal(archive, renamed.Nid);
        Assert.Equal(["Filed"], renamed.EnumerateMessages().Select(m => m.Subject));
        Assert.DoesNotContain(pst.Store.IpmSubtree!.GetFolders(), f => f.Name == "Archive");
        Assert.Equal(["Filed"], XstSnapshot.Read(updated).SubjectsIn("Archiv 2026"));
    }

    [Fact]
    public void Messages_marked_as_read_or_unread_change_the_counts_of_their_folders()
    {
        var path = Mixed();
        Nid invoice = MessageNid(path, "Invoice März");
        Nid newsletter = MessageNid(path, "Newsletter");
        Nid plan = MessageNid(path, "Re: Plan 2027");
        var updated = AssertSameAsCopy(path, o =>
        {
            o.MarkAsRead(invoice);
            o.MarkAsRead(newsletter, read: false);
            o.MarkAsRead(plan, read: false);
        });

        using var pst = PstFile.Open(updated);
        var inbox = Folder(pst, "Inbox");
        Assert.Equal(1, inbox.UnreadCount);
        Assert.Equal([true, false], inbox.EnumerateMessages().Select(m => m.IsRead));
        Assert.Equal([true, false], inbox.EnumerateMessages().Select(m => m.Open().IsRead));
        Assert.Equal(1, Folder(pst, "Sent Items").UnreadCount);
        // Everything else about the messages stays: the attachments of the invoice are the same nodes.
        using var original = PstFile.Open(path);
        Assert.Equal(original.Nodes.ReadSubnodes(original.Nodes.GetNode(invoice).SubnodeBid).Keys.Select(n => n.Value).Order(),
            pst.Nodes.ReadSubnodes(pst.Nodes.GetNode(invoice).SubnodeBid).Keys.Select(n => n.Value).Order());
    }

    [Fact]
    public void Properties_set_and_removed_show_in_the_message_and_its_row()
    {
        var path = Mixed();
        Nid invoice = MessageNid(path, "Invoice März");
        Nid newsletter = MessageNid(path, "Newsletter");
        byte[] large = SampleStores.Bytes(40_000, seed: 7);
        var updated = AssertSameAsCopy(path, o =>
        {
            o.SetProperty(invoice, Property.Unicode(PropertyTags.Subject, "Rechnung März"));
            o.SetProperty(invoice, NamedProperty.Text(AppProperties, 0x0001, "id-42"));
            o.RemoveProperty(invoice, PropertyTags.DisplayCc);
            o.SetProperty(newsletter, Property.Binary(0x6610, large));
        });

        using var pst = PstFile.Open(updated);
        var row = Folder(pst, "Inbox").EnumerateMessages().First();
        Assert.Equal("Rechnung März", row.Subject);
        Assert.Null(row.DisplayCc);
        var message = row.Open();
        Assert.Equal("Rechnung März", message.Subject);
        Assert.Null(message.DisplayCc);
        Assert.Equal("Erica", message.DisplayTo);
        Assert.True(message.TryGetNamedValue(PropertyName.FromLid(AppProperties, 0x0001), out var named));
        Assert.Equal("id-42", named.GetString());
        Assert.Equal(["Finance", "Blue category"], message.Categories);
        Assert.Equal(SampleStores.Bytes(100_000, seed: 1), message.GetAttachments()[0].GetContent());
        var newsletterMessage = pst.Store.GetMessage(newsletter);
        Assert.True(newsletterMessage.Properties.TryGetValue(0x6610, out var value));
        Assert.Equal(large, value.GetRawBytes());
        Assert.Contains("<b>world</b>", newsletterMessage.GetBodyHtml());
        Assert.Equal(["Rechnung März", "Newsletter"], XstSnapshot.Read(updated).SubjectsIn("Inbox").Reverse());
    }

    [Fact]
    public void A_large_value_stays_in_its_subnode_or_goes_when_it_is_replaced()
    {
        var path = _dir.File("bodies.pst");
        string body = string.Concat(Enumerable.Repeat("A long line of text for a body that lives in a subnode. ", 600));
        Pst.Write(path, top =>
        {
            var inbox = top.AddFolder("Inbox");
            inbox.SpecialFolder = SpecialFolder.Inbox;
            foreach (var subject in new[] { "Kept body", "Short body" })
            {
                var mail = StoreWriterTests.Mail(subject, read: false);
                mail.Body = body;
                inbox.AddMessage(mail);
            }
        });
        Nid kept = MessageNid(path, "Kept body");
        Nid shortened = MessageNid(path, "Short body");
        var updated = AssertSameAsCopy(path, o =>
        {
            o.MarkAsRead(kept);
            o.SetProperty(shortened, Property.Unicode(PropertyTags.Body, "Now short."));
        });

        using var original = PstFile.Open(path);
        using var pst = PstFile.Open(updated);
        Assert.Equal(body, pst.Store.GetMessage(kept).GetBodyText());
        Assert.Equal("Now short.", pst.Store.GetMessage(shortened).GetBodyText());
        // The body of the message marked as read is the same subnode, block for block; the replaced one is gone.
        var before = original.Nodes.ReadSubnodes(original.Nodes.GetNode(kept).SubnodeBid);
        var after = pst.Nodes.ReadSubnodes(pst.Nodes.GetNode(kept).SubnodeBid);
        Assert.Equal(before.Keys.Select(n => n.Value).Order(), after.Keys.Select(n => n.Value).Order());
        Assert.All(before, b => Assert.Equal(b.Value.BidData, after[b.Key].BidData));
        Assert.DoesNotContain(pst.Nodes.ReadSubnodes(pst.Nodes.GetNode(shortened).SubnodeBid).Keys, n => n.Type == NidType.Ltp);
    }

    [Fact]
    public void Messages_moved_out_of_a_folder_that_is_deleted_stay()
    {
        var path = Mixed();
        Nid projects = FolderNid(path, "Inbox", "Projects");
        Nid forward = MessageNid(path, "Fwd: Original question");
        Nid archive = FolderNid(path, "Archive");
        var updated = AssertSameAsCopy(path, o =>
        {
            o.Move(forward, archive);
            o.LeaveOut.Add(projects);
        });

        using var pst = PstFile.Open(updated);
        Assert.False(pst.Nodes.TryFindNode(projects, out _));
        Assert.Equal(["Fwd: Original question"], Folder(pst, "Archive").EnumerateMessages().Select(m => m.Subject));
        Assert.Equal("Original question", Folder(pst, "Archive").EnumerateMessages().Single().Open().GetAttachments().Single().OpenMessage().Subject);
    }

    [Fact]
    public void Changes_the_file_cannot_take_are_refused_before_anything_is_written()
    {
        var path = Mixed();
        Nid inbox = FolderNid(path, "Inbox");
        Nid projects = FolderNid(path, "Inbox", "Projects");
        Nid archive = FolderNid(path, "Archive");
        Nid invoice = MessageNid(path, "Invoice März");
        byte[] before = File.ReadAllBytes(path);
        var refused = new List<Action<PstUpdateOptions>>
        {
            o => o.Move(inbox, archive),                           // Outlook needs the Inbox where it is
            o => o.Move(FolderNid(path, "Inbox"), projects),        // into a folder of its own
            o => o.Move(archive, inbox),                           // fine on its own ...
            o => o.RenameFolder(archive, "Inbox"),                 // ... a sibling has the name
            o => { o.Move(invoice, archive); o.LeaveOut.Add(invoice); },
            o => { o.Move(invoice, projects); o.LeaveOut.Add(projects); },
            o => o.Move(invoice, new Nid(NidType.NormalFolder, 0x7FFF)),
            o => o.MarkAsRead(new Nid(NidType.NormalMessage, 0x7FFFFF)),
        };
        refused.RemoveAt(2);
        foreach (var change in refused)
        {
            var options = new PstUpdateOptions();
            change(options);
            Assert.Throws<ArgumentException>(() => PstExportSession.Update(path, options));
            Assert.Equal(before, File.ReadAllBytes(path));
        }
        Assert.Throws<ArgumentException>(() => new PstUpdateOptions().Move(invoice, invoice));
        Assert.Throws<ArgumentException>(() => new PstUpdateOptions().RenameFolder(Nid.RootFolder, "Root"));
        Assert.Throws<ArgumentException>(() => new PstUpdateOptions().SetProperty(invoice, new Property(0x8001, PropertyType.Integer32, new byte[4])));
    }

    [Fact]
    public async Task Only_a_Unicode_PST_is_changed_in_place()
    {
        var ansi = _dir.File("ansi.pst");
        NdbRewriter.Rewrite(Mixed(), ansi, PstFormat.Ansi, BlockEncoding.None);
        var ost = _dir.File("offline.ost");
        File.Copy(await TestFiles.Ost2013(), ost);
        foreach (var file in new[] { ansi, ost })
        {
            byte[] before = File.ReadAllBytes(file);
            Assert.Throws<NotSupportedException>(() => PstExportSession.Update(file));
            Assert.Equal(before, File.ReadAllBytes(file));
        }
    }

    [Fact]
    public void A_session_disposed_without_Complete_leaves_the_file_as_it_was()
    {
        var path = Mixed();
        var work = _dir.File("abandoned.pst");
        File.Copy(path, work);
        var options = new PstUpdateOptions();
        options.LeaveOut.Add(MessageNid(path, "Invoice März"));
        options.Move(MessageNid(path, "Newsletter"), FolderNid(path, "Archive"));
        using (var session = PstExportSession.Update(work, options))
            session.AddMessage("Inbox", StoreWriterTests.Mail("Never written", read: false));

        AssertAsItWas(path, work);
    }

    [Fact]
    public void A_cancelled_change_leaves_the_file_as_it_was()
    {
        var path = Mixed();
        byte[] before = File.ReadAllBytes(path);
        using var cancel = new CancellationTokenSource();
        cancel.Cancel();
        var options = new PstUpdateOptions { CancellationToken = cancel.Token };
        options.LeaveOut.Add(MessageNid(path, "Invoice März"));
        Assert.ThrowsAny<OperationCanceledException>(() => PstExportSession.Update(path, options));
        Assert.Equal(before, File.ReadAllBytes(path));
    }

    [Fact]
    public void A_reader_that_has_the_file_open_keeps_reading_it_as_it_was()
    {
        var path = Mixed();
        using var reader = PstFile.Open(path);
        Assert.Equal(2, Folder(reader, "Inbox").EnumerateMessages().Count());
        var options = new PstUpdateOptions();
        options.LeaveOut.Add(MessageNid(path, "Invoice März"));
        using (var session = PstExportSession.Update(path, options))
            session.Complete();

        Assert.Equal("Dear Erica,\r\nthe invoice for March is attached.\r\nGrüße",
            reader.Store.GetMessage(MessageNid(reader, "Invoice März")).GetBodyText());
        using var after = PstFile.Open(path);
        Assert.Equal(["Newsletter"], Folder(after, "Inbox").EnumerateMessages().Select(m => m.Subject));
    }

    [Fact]
    public void An_item_that_cannot_be_written_is_left_out_and_the_rest_of_the_change_goes_in()
    {
        var path = Mixed();
        var work = _dir.File("failing-item.pst");
        File.Copy(path, work);
        var options = new PstUpdateOptions();
        options.MarkAsRead(MessageNid(path, "Invoice März"));
        PstExportResult result;
        using (var session = PstExportSession.Update(work, options))
        {
            session.AddMessage("Inbox", StoreWriterTests.Mail("Before", read: true));
            var broken = StoreWriterTests.Mail("Broken", read: false);
            broken.Attachments.Add(AttachmentItem.FromStream("big.bin", () => new FailingStream(), 300_000));
            session.AddMessage("Inbox", broken);
            session.AddMessage("Inbox", StoreWriterTests.Mail("After", read: true));
            result = session.Complete();
        }

        Assert.Equal("Broken", Assert.Single(result.Failures).Subject);
        using var original = PstFile.Open(path);
        using var pst = PstFile.Open(work);
        Assert.Equal(["Invoice März", "Newsletter", "Before", "After"], Folder(pst, "Inbox").EnumerateMessages().Select(m => m.Subject));
        Assert.Equal(0, Folder(pst, "Inbox").UnreadCount);
        Assert.Empty(NewProblems(original, pst));
        Assert.Empty(StoreConsistency.Problems(pst));
    }

    // A stream that gives some bytes and then fails, as a source that goes away half way does.
    private sealed class FailingStream : Stream
    {
        private int _read;

        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => _read; set => throw new NotSupportedException(); }

        public override int Read(byte[] buffer, int offset, int count)
        {
            if (_read > 100_000) throw new IOException("The source is gone.");
            int n = Math.Min(count, 8192);
            Array.Fill(buffer, (byte)'x', offset, n);
            _read += n;
            return n;
        }

        public override void Flush() { }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }

    [Fact]
    public void What_a_stopped_change_left_beyond_the_end_of_the_file_is_kept_until_the_next_change_goes_in()
    {
        var path = Mixed();
        var work = _dir.File("tail.pst");
        File.Copy(path, work);
        using (var stream = new FileStream(work, FileMode.Append)) stream.Write(SampleStores.Bytes(5000, seed: 5));
        byte[] before = File.ReadAllBytes(work);

        var refused = new PstUpdateOptions();
        refused.Move(FolderNid(path, "Inbox"), FolderNid(path, "Archive"));
        Assert.Throws<ArgumentException>(() => PstExportSession.Update(work, refused));
        Assert.Equal(before, File.ReadAllBytes(work));
        using (var session = PstExportSession.Update(work))
            session.AddMessage("Inbox", StoreWriterTests.Mail("Never written", read: true));
        Assert.Equal(before.Length, new FileInfo(work).Length);
        Assert.Equal(before.AsSpan(0, 564).ToArray(), File.ReadAllBytes(work).AsSpan(0, 564).ToArray());

        var options = new PstUpdateOptions();
        options.MarkAsRead(MessageNid(path, "Invoice März"));
        using (var session = PstExportSession.Update(work, options))
            session.Complete();
        using var original = PstFile.Open(path);
        using var pst = PstFile.Open(work);
        Assert.Equal((long)pst.Header.IbFileEof, new FileInfo(work).Length);
        Assert.Empty(NewProblems(original, pst));
    }

    // ----- what a change notes of the nodes that stay -----

    [Fact]
    public void A_node_that_stays_as_it_is_takes_next_to_nothing_to_note()
    {
        var path = _dir.File("noted.pst");
        File.Copy(Mixed(), path);
        using var file = PstExportSession.InPlaceFile.Open(path, handle => new UpdateTarget(handle, ownsHandle: false));
        var updater = file.Updater;
        var folder = new Nid(NidType.NormalFolder, 0x400);

        // The messages of a large file, which a change of something else keeps as they are.
        const int count = 100_000;
        updater.KeepNode(Message(0), folder); // what is set up once
        long before = GC.GetAllocatedBytesForCurrentThread();
        for (int i = 1; i < count; i++) updater.KeepNode(Message(i), folder);
        long allocated = GC.GetAllocatedBytesForCurrentThread() - before;
        Assert.True(allocated < count * 4L, $"Keeping {count} nodes took {allocated} bytes.");

        // With a mark made, what is noted is noted since that mark only.
        updater.CreateMark();
        before = GC.GetAllocatedBytesForCurrentThread();
        for (int round = 0; round < 50; round++)
        {
            updater.CreateMark();
            for (int i = 0; i < 2000; i++) updater.KeepNode(Message(count + round * 2000 + i), folder);
        }
        allocated = GC.GetAllocatedBytesForCurrentThread() - before;
        Assert.True(allocated < 400_000, $"Keeping 100000 nodes between 50 marks took {allocated} bytes.");
        updater.Abort();

        NodeEntry Message(int i) => new(new Nid(NidType.NormalMessage, (uint)(0x10000 + i)), new Bid((ulong)(i + 1) * 4), default, folder);
    }

    [Fact]
    public void Going_back_to_a_mark_takes_back_that_a_node_was_kept_and_only_the_last_mark_can_be_gone_back_to()
    {
        var path = _dir.File("marks.pst");
        File.Copy(Mixed(), path);
        Nid left;
        int messages;
        using (var file = PstExportSession.InPlaceFile.Open(path, handle => new UpdateTarget(handle, ownsHandle: false)))
        {
            var updater = file.Updater;
            var nodes = file.File.Nodes.EnumerateNodes().ToList();
            var message = nodes.First(n => n.Nid.Type == NidType.NormalMessage);
            left = message.Nid;
            messages = nodes.Count(n => n.Nid.Type == NidType.NormalMessage);
            foreach (var node in nodes)
                if (node.Nid != left) updater.KeepNode(node, node.ParentNid);

            var first = updater.CreateMark();
            var second = updater.CreateMark();
            Assert.Throws<InvalidOperationException>(() => updater.RollbackTo(first));

            // Kept and taken back: the node is one the change did not touch, and goes with those.
            updater.KeepNode(message, message.ParentNid);
            updater.RollbackTo(second);
            updater.RollbackTo(second); // nothing happened since
            updater.DeleteUntouched(nodes);
            updater.Commit();
        }

        using var pst = PstFile.Open(path);
        Assert.False(pst.Nodes.TryFindNode(left, out _));
        Assert.Equal(messages - 1, pst.Nodes.EnumerateNodes().Count(n => n.Nid.Type == NidType.NormalMessage));
        using var original = PstFile.Open(Mixed());
        Assert.Equal(NdbConsistency.Problems(original), NdbConsistency.Problems(pst));
    }

    // ----- growth, and the B-trees growing and shrinking -----

    [Fact]
    public void A_file_that_grows_over_many_regions_and_shrinks_again_stays_whole()
    {
        var path = Mixed();
        byte[] text = SampleStores.Bytes(1500, seed: 3);
        var grown = AssertSameAsCopy(path, add: session =>
        {
            for (int i = 0; i < 2500; i++)
            {
                var mail = StoreWriterTests.Mail($"Bulk {i:D4}", read: i % 3 == 0);
                mail.Body = Convert.ToBase64String(text) + i;
                session.AddMessage(i % 2 == 0 ? "Bulk" : FolderPath.FromNames("Bulk", "Half"), mail);
            }
        });
        long grownLength = new FileInfo(grown).Length;
        Assert.True(grownLength > new FileInfo(path).Length + 20 * 0x3E000, $"The file grew to {grownLength} bytes only.");

        // Most of it goes again: the B-trees lose most of their pages, the folders most of their rows.
        var leaveOut = new List<Nid>();
        var moves = new List<Nid>();
        Nid archive;
        using (var pst = PstFile.Open(grown))
        {
            archive = Folder(pst, "Archive").Nid;
            foreach (var row in Folder(pst, "Bulk").EnumerateMessages().Concat(Folder(pst, "Bulk", "Half").EnumerateMessages()))
            {
                int n = int.Parse(row.Subject!.AsSpan(5));
                if (n % 50 == 7) moves.Add(row.Nid);
                else if (n % 10 != 0) leaveOut.Add(row.Nid);
            }
        }
        var shrunk = AssertSameAsCopy(grown, o =>
        {
            foreach (var nid in leaveOut) o.LeaveOut.Add(nid);
            foreach (var nid in moves) o.Move(nid, archive);
        });

        using var result = PstFile.Open(shrunk);
        Assert.Equal(250, Folder(result, "Bulk").ContentCount + Folder(result, "Bulk", "Half").ContentCount);
        Assert.Equal(50, Folder(result, "Archive").ContentCount);
        // Space given up is free once the change is in the file, so the change itself goes to space that was free
        // before, or to a few regions more for the B-tree pages it writes anew; the file is never cut back.
        long shrunkLength = new FileInfo(shrunk).Length;
        Assert.InRange(shrunkLength, grownLength, grownLength + 4 * 0x3E000);
        Assert.True(result.Header.CbAMapFree > (ulong)(grownLength - new FileInfo(path).Length) / 2);

        // A later change takes the space given up before it grows the file.
        var again = AssertSameAsCopy(shrunk, add: session =>
        {
            for (int i = 0; i < 500; i++) session.AddMessage("Bulk", StoreWriterTests.Mail($"Again {i:D3}", read: true));
        });
        Assert.Equal(shrunkLength, new FileInfo(again).Length);
    }

    [Fact]
    public void Pages_whose_entries_are_wider_than_their_structure_are_changed_like_any_other()
    {
        // MS-PST lets cbEnt be larger than the entry it holds; the reader steps by it, and so does a change.
        var path = _dir.File("wide.pst");
        File.Copy(Mixed(), path);
        byte[] file = File.ReadAllBytes(path);
        int leaves, intermediates;
        using (var pst = PstFile.Open(path))
            (leaves, intermediates) = WidenEntries(file, pst);
        File.WriteAllBytes(path, file);
        Assert.True(leaves > 0 && intermediates > 0, $"{leaves} leaves and {intermediates} intermediate pages widened");
        using (var pst = PstFile.Open(path))
            Assert.Equal(["Invoice März", "Newsletter"], Folder(pst, "Inbox").EnumerateMessages().Select(m => m.Subject).Order());

        using (var session = PstExportSession.Update(path))
        {
            for (int i = 0; i < 40; i++) session.AddMessage("Inbox", StoreWriterTests.Mail($"Wide {i:D2}", read: true));
            Assert.Empty(session.Complete().Failures);
        }

        using (var pst = PstFile.Open(path))
        {
            Assert.Empty(StoreConsistency.Problems(pst));
            Assert.Empty(NdbConsistency.Problems(pst));
            Assert.Equal(42, Folder(pst, "Inbox").EnumerateMessages().Count());
        }
    }

    // Gives every B-tree page whose entries still fit wider entries: 8 bytes of padding after each.
    private static (int Leaves, int Intermediates) WidenEntries(byte[] file, PstFile pst)
    {
        int leaves = 0, intermediates = 0;
        foreach (var type in new[] { PageType.Nbt, PageType.Bbt })
        {
            var root = type == PageType.Nbt ? pst.Header.BrefNbt : pst.Header.BrefBbt;
            foreach (int page in pst.Nodes.EnumeratePages(root, type).Select(p => (int)p.Ib).ToList())
            {
                int count = file[page + 488], size = file[page + 490], level = file[page + 491];
                int wider = size + 8;
                if (count * wider > 488) continue;
                var entries = file.AsSpan(page, count * size).ToArray();
                file.AsSpan(page, 488).Clear();
                for (int i = 0; i < count; i++) entries.AsSpan(i * size, size).CopyTo(file.AsSpan(page + i * wider));
                file[page + 489] = (byte)(488 / wider);
                file[page + 490] = (byte)wider;
                System.Buffers.Binary.BinaryPrimitives.WriteUInt32LittleEndian(file.AsSpan(page + 500), Crc.Compute(file.AsSpan(page, 496)));
                if (level == 0) leaves++;
                else intermediates++;
            }
        }
        return (leaves, intermediates);
    }

    // ----- a folder with many messages -----

    [Fact]
    public void Messages_added_to_a_folder_with_many_go_to_the_end_of_its_table_and_the_table_stays_where_it_is()
    {
        var path = Many(1500);
        var table = new Nid(NidType.ContentsTable, FolderNid(path, "Bulk").Index);
        HashSet<ulong> heapBefore, rowsBefore;
        using (var pst = PstFile.Open(path)) (heapBefore, rowsBefore) = TableConsistency.Blocks(pst, table);
        Assert.True(heapBefore.Count >= 15 && rowsBefore.Count >= 20, $"The table has {heapBefore.Count} blocks of heap and {rowsBefore.Count} of rows.");

        var updated = AssertSameAsCopy(path, add: session =>
        {
            session.AddMessage("Bulk", StoreWriterTests.Mail("One more", read: false));
            session.AddMessage("Bulk", StoreWriterTests.Mail("And another", read: true));
            session.AddMessage("Inbox", StoreWriterTests.Mail("Elsewhere", read: true));
        });

        using var after = PstFile.Open(updated);
        var bulk = Folder(after, "Bulk");
        Assert.Equal(1502, bulk.ContentCount);
        Assert.Equal(["Message 1499", "One more", "And another"], bulk.EnumerateMessages().Skip(1499).Select(m => m.Subject));
        Assert.Empty(TableConsistency.Problems(after, table, asWeWrite: true));
        // Of the heap: the page the end of the index is in, the last page, and the first when it notes how full they are.
        var (heap, rows) = TableConsistency.Blocks(after, table);
        Assert.True(heap.Intersect(heapBefore).Count() >= heapBefore.Count - 3, $"Of {heapBefore.Count} blocks of the heap, {heap.Intersect(heapBefore).Count()} stayed.");
        Assert.Equal(rowsBefore.Count - 1, rows.Intersect(rowsBefore).Count());

        // And again, on the table as the first addition left it.
        var again = AssertSameAsCopy(updated, add: session =>
        {
            for (int i = 0; i < 300; i++) session.AddMessage("Bulk", StoreWriterTests.Mail($"Later {i:D3}", read: i % 2 == 0));
        });
        using var last = PstFile.Open(again);
        Assert.Equal(1802, Folder(last, "Bulk").ContentCount);
        Assert.Empty(TableConsistency.Problems(last, table, asWeWrite: true));
        Assert.True(TableConsistency.Blocks(last, table).Heap.Intersect(heap).Count() >= heap.Count - 3);
    }

    [Fact]
    public void The_table_of_a_folder_with_many_messages_stays_where_it_is_when_messages_leave_change_and_move_in()
    {
        var path = Many(1500);
        Nid bulk = FolderNid(path, "Bulk");
        var table = new Nid(NidType.ContentsTable, bulk.Index);
        HashSet<ulong> heapBefore, rowsBefore;
        using (var pst = PstFile.Open(path)) (heapBefore, rowsBefore) = TableConsistency.Blocks(pst, table);
        Assert.True(heapBefore.Count >= 15 && rowsBefore.Count >= 20, $"The table has {heapBefore.Count} blocks of heap and {rowsBefore.Count} of rows.");

        // What the folder lists after, and how many blocks of the heap and of the rows of its table were written.
        List<string?> After(string updated, int heapWritten, int rowsWritten)
        {
            using var pst = PstFile.Open(updated);
            Assert.Empty(TableConsistency.Problems(pst, table, asWeWrite: true));
            var (heap, rows) = TableConsistency.Blocks(pst, table);
            int heapStayed = heap.Intersect(heapBefore).Count(), rowsStayed = rows.Intersect(rowsBefore).Count();
            Assert.True(heapStayed >= heapBefore.Count - heapWritten, $"Of {heapBefore.Count} blocks of the heap, {heapStayed} stayed.");
            Assert.True(rowsStayed >= rowsBefore.Count - rowsWritten, $"Of {rowsBefore.Count} blocks of the rows, {rowsStayed} stayed.");
            var folder = Folder(pst, "Bulk");
            var subjects = folder.EnumerateMessages().Select(m => m.Subject).ToList();
            Assert.Equal(subjects.Count, folder.ContentCount);
            return subjects;
        }
        Nid first = MessageNid(path, "Message 0000"), early = MessageNid(path, "Message 0700"), late = MessageNid(path, "Message 1100"), alone = MessageNid(path, "Alone");

        // A message leaves the folder: the last one of the table takes the place of its row. The pages of the
        // heap that held its values and its record in the index are written, and two blocks of the rows.
        var subjects = After(AssertSameAsCopy(path, o => o.LeaveOut.Add(early)), heapWritten: 6, rowsWritten: 2);
        Assert.Equal(1499, subjects.Count);
        Assert.Equal(["Message 0699", "Message 1499", "Message 0701"], subjects.Skip(699).Take(3));
        Assert.Equal("Message 1498", subjects[^1]);

        // It leaves while another is added.
        subjects = After(AssertSameAsCopy(path, o => o.LeaveOut.Add(early), s => s.AddMessage("Bulk", StoreWriterTests.Mail("Instead", read: true))), heapWritten: 7, rowsWritten: 2);
        Assert.Equal(1500, subjects.Count);
        Assert.Equal(["Message 1499", "Message 0701"], subjects.Skip(700).Take(2));
        Assert.Equal("Instead", subjects[^1]);

        // A message is read: one block of the rows is written, and nothing of the heap.
        string read = AssertSameAsCopy(path, o => o.MarkAsRead(early));
        After(read, heapWritten: 0, rowsWritten: 1);
        using (var pst = PstFile.Open(read))
        {
            Assert.Equal(999, Folder(pst, "Bulk").UnreadCount);
            Assert.True(Folder(pst, "Bulk").EnumerateMessages().ElementAt(700).IsRead);
        }
        // It is marked as what it is already: the table is the one the file had.
        string same = AssertSameAsCopy(path, o => o.MarkAsRead(early, read: false));
        using (var before = PstFile.Open(path))
        using (var pst = PstFile.Open(same))
        {
            Assert.True(NodeComparison.Same(before, pst, table));
            var (heap, rows) = TableConsistency.Blocks(pst, table);
            Assert.True(heap.SetEquals(heapBefore) && rows.SetEquals(rowsBefore));
        }

        // A message gets another subject, and another loses the name of who sent it.
        subjects = After(AssertSameAsCopy(path, o =>
        {
            o.SetProperty(late, Property.Unicode(PropertyTags.Subject, "Another subject, longer than the one before"));
            o.RemoveProperty(early, PropertyTags.SentRepresentingName);
        }), heapWritten: 5, rowsWritten: 2);
        Assert.Equal(["Message 1099", "Another subject, longer than the one before", "Message 1101"], subjects.Skip(1099).Take(3));

        // A message moves in from another folder, and one moves out to it.
        subjects = After(AssertSameAsCopy(path, o => o.Move(alone, bulk)), heapWritten: 3, rowsWritten: 1);
        Assert.Equal(["Message 1499", "Alone"], subjects.Skip(1499));
        subjects = After(AssertSameAsCopy(path, o => o.Move(first, FolderNid(path, "Other"))), heapWritten: 6, rowsWritten: 2);
        Assert.Equal(["Message 1499", "Message 0001"], subjects.Take(2));

        // All of it at once, and again on the table as that left it.
        var gone = Enumerable.Range(0, 12).Select(i => MessageNid(path, $"Message {40 + i * 111:D4}")).ToList();
        void Everything(PstChangeOptions o)
        {
            foreach (var nid in gone) o.LeaveOut.Add(nid);
            o.Move(alone, bulk);
            o.MarkAsRead(late);
            o.SetProperty(first, Property.Unicode(PropertyTags.Subject, "First"));
        }
        static void More(PstExportSession s)
        {
            for (int i = 0; i < 5; i++) s.AddMessage("Bulk", StoreWriterTests.Mail($"More {i}", read: i > 2));
        }
        var once = AssertSameAsCopy(path, Everything, More);
        subjects = After(once, heapWritten: heapBefore.Count, rowsWritten: 2 * gone.Count + 4);
        Assert.Equal(1500 - gone.Count + 1 + 5, subjects.Count);
        Assert.Equal("First", subjects[0]);
        Assert.Equal(["Alone", "More 0", "More 1", "More 2", "More 3", "More 4"], subjects.Skip(subjects.Count - 6));

        using (var pst = PstFile.Open(once)) (heapBefore, rowsBefore) = TableConsistency.Blocks(pst, table);
        Nid moved = MessageNid(once, "Alone"), other = MessageNid(once, "Message 0300");
        subjects = After(AssertSameAsCopy(once, o =>
        {
            o.Move(moved, FolderNid(once, "Inbox"));
            o.LeaveOut.Add(other);
            o.MarkAsRead(MessageNid(once, "More 1"));
        }, More), heapWritten: 12, rowsWritten: 5);
        Assert.DoesNotContain("Alone", subjects);
        Assert.Equal(1500 - gone.Count + 5 - 1 + 5, subjects.Count);
    }

    [Fact]
    public void A_table_of_many_rows_is_written_anew_when_it_cannot_be_changed_where_it_is()
    {
        var path = Many(1500);
        var table = new Nid(NidType.ContentsTable, FolderNid(path, "Bulk").Index);
        HashSet<ulong> heapBefore;
        using (var pst = PstFile.Open(path)) heapBefore = TableConsistency.Blocks(pst, table).Heap;
        void AssertWrittenAnew(string updated, int messages)
        {
            using var pst = PstFile.Open(updated);
            Assert.Equal(messages, Folder(pst, "Bulk").ContentCount);
            Assert.Empty(TableConsistency.Problems(pst, table, asWeWrite: true));
            Assert.Empty(TableConsistency.Blocks(pst, table).Heap.Intersect(heapBefore));
        }

        // A value of a new row is too large for the heap of the table: the names of so many recipients take
        // more than an item of a heap holds, and need a subnode of their own.
        var crowd = StoreWriterTests.Mail("To many", read: true);
        crowd.DisplayTo = string.Join("; ", Enumerable.Range(0, 200).Select(i => $"Recipient number {i:D3}"));
        var withCrowd = AssertSameAsCopy(path, add: s => s.AddMessage("Bulk", crowd));
        AssertWrittenAnew(withCrowd, 1501);
        using (var read = PstFile.Open(withCrowd))
            Assert.True(Folder(read, "Bulk").EnumerateMessages().Last().DisplayTo!.Length > 1790);

        // From the table as the copy wrote it, the row with the large value goes with its subnode.
        Nid crowded = MessageNid(withCrowd, "To many");
        HashSet<ulong> heapWith;
        using (var pst = PstFile.Open(withCrowd))
        {
            heapWith = TableConsistency.Blocks(pst, table).Heap;
            Assert.Single(TableConsistency.ValueSubnodes(pst, table).Has);
        }
        var kept = _dir.File("with-crowd.pst");
        File.Copy(withCrowd, kept);
        var without = AssertSameAsCopy(kept, o => o.LeaveOut.Add(crowded));
        using (var pst = PstFile.Open(without))
        {
            Assert.Empty(TableConsistency.ValueSubnodes(pst, table).Has);
            Assert.True(TableConsistency.Blocks(pst, table).Heap.Intersect(heapWith).Count() >= heapWith.Count - 6);
            Assert.Equal(1500, Folder(pst, "Bulk").ContentCount);
        }

        // So is a value a row gets.
        Nid early = MessageNid(path, "Message 0700");
        var subject = new string('s', 2000);
        var withSubject = AssertSameAsCopy(path, o => o.SetProperty(early, Property.Unicode(PropertyTags.Subject, subject)));
        AssertWrittenAnew(withSubject, 1500);
        using (var read = PstFile.Open(withSubject))
            Assert.Equal(subject, Folder(read, "Bulk").EnumerateMessages().ElementAt(700).Subject);

        // Every message of the folder leaves it: a table without rows is laid out anew.
        var all = new List<Nid>();
        using (var pst = PstFile.Open(path)) all.AddRange(Folder(pst, "Bulk").EnumerateMessages().Select(m => m.Nid));
        AssertWrittenAnew(AssertSameAsCopy(path, o => { foreach (var nid in all) o.LeaveOut.Add(nid); }), 0);
    }

    [Fact]
    public void An_addition_to_a_folder_with_many_messages_that_stops_at_any_write_leaves_the_file_as_it_was_or_as_it_would_be()
    {
        var path = Many(500);
        var table = new Nid(NidType.ContentsTable, FolderNid(path, "Bulk").Index);
        static void Add(PstExportSession session) => session.AddMessage("Bulk", StoreWriterTests.Mail("One more", read: false));

        var done = _dir.File("done.pst");
        File.Copy(path, done);
        CrashingTarget? counter = null;
        using (var session = PstExportSession.Update(done, null, h => counter = new CrashingTarget(h, int.MaxValue, true)))
        {
            Add(session);
            session.Complete();
        }
        int operations = counter!.Operations;
        Assert.True(operations > 15, $"The change took {operations} operations only.");
        HashSet<ulong> heapBefore;
        using (var pst = PstFile.Open(path)) heapBefore = TableConsistency.Blocks(pst, table).Heap;
        using (var pst = PstFile.Open(done))
            Assert.True(TableConsistency.Blocks(pst, table).Heap.Intersect(heapBefore).Count() >= heapBefore.Count - 3, "The rows were added to the table where it is.");

        using var original = PstFile.Open(path);
        var originalProblems = NdbConsistency.Problems(original).ToHashSet();
        foreach (bool unflushedWritesLand in new[] { false, true })
        {
            for (int stop = 0; stop <= operations; stop++)
            {
                var work = _dir.File($"stopped-{stop}.pst");
                File.Copy(path, work);
                bool wentThrough = false;
                try
                {
                    using var session = PstExportSession.Update(work, null, h => new CrashingTarget(h, stop, unflushedWritesLand));
                    Add(session);
                    session.Complete();
                    wentThrough = true;
                }
                catch (IOException) when (stop < operations)
                {
                }

                using (var pst = PstFile.Open(work))
                {
                    // The new message has a search key of its own each time, so what the file would be is told by
                    // what it lists.
                    bool asItWas = NodeComparison.Differences(original, pst).Count == 0;
                    var subjects = Folder(pst, "Bulk").EnumerateMessages().Select(m => m.Subject).ToList();
                    bool asItWouldBe = subjects.Count == 501 && subjects[^1] == "One more";
                    Assert.True(asItWas || asItWouldBe, $"Stopped at operation {stop}, the file is neither as it was nor as it would be.");
                    // A change that stops once its new header is on the disk is made, and says so.
                    if (wentThrough)
                        Assert.True(asItWouldBe, $"Stopped at operation {stop}, the change went through, but the file is as it was.");
                    Assert.Empty(StoreConsistency.Problems(pst));
                    Assert.Empty(TableConsistency.Problems(pst, table, asWeWrite: true));
                    Assert.DoesNotContain(NdbConsistency.Problems(pst), p => !originalProblems.Contains(p));
                }

                // The next change takes the file as it is, and leaves it whole.
                using (var session = PstExportSession.Update(work))
                {
                    session.AddMessage("Bulk", StoreWriterTests.Mail("After the stop", read: true));
                    session.Complete();
                }
                using (var pst = PstFile.Open(work))
                {
                    Assert.Equal(0x02, pst.Header.AMapValid);
                    Assert.DoesNotContain(NdbConsistency.Problems(pst), p => !originalProblems.Contains(p));
                    Assert.Empty(StoreConsistency.Problems(pst));
                    Assert.Empty(TableConsistency.Problems(pst, table, asWeWrite: true));
                    Assert.Equal("After the stop", Folder(pst, "Bulk").EnumerateMessages().Last().Subject);
                }
                File.Delete(work);
            }
        }
    }

    [Fact]
    public void A_change_of_the_rows_of_a_folder_with_many_messages_that_stops_at_any_write_leaves_the_file_as_it_was_or_as_it_would_be()
    {
        var path = Many(500);
        Nid bulk = FolderNid(path, "Bulk");
        var table = new Nid(NidType.ContentsTable, bulk.Index);
        Nid gone = MessageNid(path, "Message 0100"), read = MessageNid(path, "Message 0200"), named = MessageNid(path, "Message 0300"), alone = MessageNid(path, "Alone");
        PstUpdateOptions Changes()
        {
            var options = new PstUpdateOptions();
            options.LeaveOut.Add(gone);
            options.MarkAsRead(read);
            options.SetProperty(named, Property.Unicode(PropertyTags.Subject, "Named anew, with more letters than before"));
            options.Move(alone, bulk);
            return options;
        }

        var done = _dir.File("done.pst");
        File.Copy(path, done);
        CrashingTarget? counter = null;
        using (var session = PstExportSession.Update(done, Changes(), h => counter = new CrashingTarget(h, int.MaxValue, true)))
            session.Complete();
        int operations = counter!.Operations;
        Assert.True(operations > 15, $"The change took {operations} operations only.");
        HashSet<ulong> heapBefore;
        using (var pst = PstFile.Open(path)) heapBefore = TableConsistency.Blocks(pst, table).Heap;
        using var changed = PstFile.Open(done);
        Assert.True(TableConsistency.Blocks(changed, table).Heap.Intersect(heapBefore).Count() >= heapBefore.Count - 6, "The table was changed where it is.");
        Assert.Equal(500, Folder(changed, "Bulk").ContentCount);

        using var original = PstFile.Open(path);
        var originalProblems = NdbConsistency.Problems(original).ToHashSet();
        foreach (bool unflushedWritesLand in new[] { false, true })
        {
            for (int stop = 0; stop <= operations; stop++)
            {
                var work = _dir.File($"stopped-{stop}.pst");
                File.Copy(path, work);
                bool wentThrough = false;
                try
                {
                    using var session = PstExportSession.Update(work, Changes(), h => new CrashingTarget(h, stop, unflushedWritesLand));
                    session.Complete();
                    wentThrough = true;
                }
                catch (IOException) when (stop < operations)
                {
                }

                bool asItWas;
                using (var pst = PstFile.Open(work))
                {
                    asItWas = NodeComparison.Differences(original, pst).Count == 0;
                    bool asItWouldBe = NodeComparison.Differences(changed, pst).Count == 0;
                    Assert.True(asItWas || asItWouldBe, $"Stopped at operation {stop}, the file is neither as it was nor as it would be.");
                    // A change that stops once its new header is on the disk is made, and says so.
                    if (wentThrough)
                        Assert.True(asItWouldBe, $"Stopped at operation {stop}, the change went through, but the file is as it was.");
                    Assert.Empty(StoreConsistency.Problems(pst));
                    Assert.Empty(TableConsistency.Problems(pst, table, asWeWrite: true));
                    Assert.DoesNotContain(NdbConsistency.Problems(pst), p => !originalProblems.Contains(p));
                }

                // The next change takes the file as it is, and leaves it whole.
                var next = new PstUpdateOptions();
                next.LeaveOut.Add(read);
                using (var session = PstExportSession.Update(work, next))
                    session.Complete();
                using (var pst = PstFile.Open(work))
                {
                    Assert.Equal(0x02, pst.Header.AMapValid);
                    Assert.DoesNotContain(NdbConsistency.Problems(pst), p => !originalProblems.Contains(p));
                    Assert.Empty(StoreConsistency.Problems(pst));
                    Assert.Empty(TableConsistency.Problems(pst, table, asWeWrite: true));
                    // The message that is read leaves; before, one had left and one had come, or none had.
                    Assert.Equal(499, Folder(pst, "Bulk").ContentCount);
                    Assert.DoesNotContain("Message 0200", Folder(pst, "Bulk").EnumerateMessages().Select(m => m.Subject));
                }
                File.Delete(work);
            }
        }
    }

    // ----- Outlook files -----

    public static TheoryData<string> RealFiles => ["south", "harris", "pereira", "dist-list", .. TestFiles.SmallNames.Where(n => !n.StartsWith("ansi"))];

    [Theory]
    [MemberData(nameof(RealFiles))]
    public async Task An_Outlook_file_changed_in_place_holds_what_a_copy_with_the_same_changes_holds(string name)
    {
        var path = await RealFile(name);
        var picks = new List<Nid>();
        Nid? target = null, renamed = null;
        using (var source = PstFile.Open(path))
        {
            var folders = AllFolders(source.Store.IpmSubtree!).Where(f => !f.IsSearchFolder).ToList();
            var full = folders.FirstOrDefault(f => f.EnumerateMessages().Count() >= 4);
            if (full != null) picks.AddRange(full.EnumerateMessages().Take(4).Select(m => m.Nid));
            target = folders.FirstOrDefault(f => f != full && f.SpecialFolder == null && f != folders[0])?.Nid;
            renamed = folders.LastOrDefault(f => f.SpecialFolder == null && f.Nid != target && f != folders[0]
                && f.GetFolders().Count == 0 && f.Parent?.GetFolders().All(s => s.Name != "Umbenannt") == true)?.Nid;
        }
        var updated = AssertSameAsCopy(path, o =>
        {
            if (picks.Count == 4)
            {
                o.LeaveOut.Add(picks[0]);
                if (target is { } t) o.Move(picks[1], t);
                o.MarkAsRead(picks[2], read: false);
                o.SetProperty(picks[3], Property.Unicode(PropertyTags.Subject, "Geändert"));
            }
            if (renamed is { } r) o.RenameFolder(r, "Umbenannt");
        }, session => session.AddMessage("Inbox", StoreWriterTests.Mail("Added in place", read: false)));

        using var pst = PstFile.Open(updated);
        Assert.Contains("Added in place", AllFolders(pst.Store.IpmSubtree!).SelectMany(f => f.EnumerateMessages()).Select(m => m.Subject));
        if (picks.Count == 4) Assert.False(pst.Nodes.TryFindNode(picks[0], out _));
    }

    // The contents tables of these mailboxes lack columns this library fills for a message (the time it was last
    // changed, for one). The first message added brings them: the table is written as a whole, as in a copy. From
    // then on rows go to its end.
    [Theory]
    [InlineData("harris")]
    [InlineData("pereira")]
    public async Task Messages_added_to_the_largest_folder_of_an_Outlook_file_get_its_table_written_once_and_then_go_to_its_end(string name)
    {
        var path = await RealFile(name);
        string[] names;
        Nid table;
        int before;
        HashSet<ulong> heapBefore;
        using (var source = PstFile.Open(path))
        {
            var largest = AllFolders(source.Store.IpmSubtree!).Where(f => !f.IsSearchFolder).OrderByDescending(f => f.ContentCount).First();
            names = NamesOf(largest);
            before = largest.ContentCount;
            table = new Nid(NidType.ContentsTable, largest.Nid.Index);
            heapBefore = TableConsistency.Blocks(source, table).Heap;
            Assert.DoesNotContain(source.ReadTableContext(table).Columns, c => c.Tag.Id == PropertyTags.LastModificationTime);
        }

        var first = AssertSameAsCopy(path, add: session => session.AddMessage(FolderPath.FromNames(names), StoreWriterTests.Mail("Added first", read: true)));
        HashSet<ulong> heapBetween, rowsBetween;
        using (var pst = PstFile.Open(first))
        {
            Assert.Contains(pst.ReadTableContext(table).Columns, c => c.Tag.Id == PropertyTags.LastModificationTime);
            (heapBetween, rowsBetween) = TableConsistency.Blocks(pst, table);
            Assert.Empty(heapBetween.Intersect(heapBefore));
            Assert.NotEmpty(rowsBetween);
        }

        var second = AssertSameAsCopy(first, add: session =>
        {
            for (int i = 0; i < 3; i++) session.AddMessage(FolderPath.FromNames(names), StoreWriterTests.Mail($"Added then {i}", read: i == 1));
        });
        using var last = PstFile.Open(second);
        var folder = Folder(last, names);
        Assert.Equal(before + 4, folder.ContentCount);
        Assert.Equal(["Added first", "Added then 0", "Added then 1", "Added then 2"], folder.EnumerateMessages().Skip(before).Select(m => m.Subject));
        Assert.Empty(TableConsistency.Problems(last, table, asWeWrite: true));
        var (heap, rows) = TableConsistency.Blocks(last, table);
        Assert.True(heap.Intersect(heapBetween).Count() >= heapBetween.Count - 3, $"Of {heapBetween.Count} blocks of the heap, {heap.Intersect(heapBetween).Count()} stayed.");
        Assert.Equal(rowsBetween.Count - 1, rows.Intersect(rowsBetween).Count());
    }

    // Rows of an Outlook table are taken out and changed where the table is; it needs no column for that. Outlook
    // keeps the names of many recipients in subnodes of the table, which go with their rows.
    [Theory]
    [InlineData("harris")]
    [InlineData("lay")]
    public async Task Messages_of_the_largest_folder_of_an_Outlook_file_leave_and_change_and_its_table_stays_where_it_is(string name)
    {
        var path = await RealFile(name);
        string[] names;
        Nid table, other;
        var leaving = new List<Nid>();
        var changing = new List<Nid>();
        Nid? coming = null;
        int before, valuesBefore;
        HashSet<ulong> heapBefore, rowsBefore;
        using (var source = PstFile.Open(path))
        {
            var folders = AllFolders(source.Store.IpmSubtree!).Where(f => !f.IsSearchFolder).OrderByDescending(f => f.ContentCount).ToList();
            var largest = folders[0];
            names = NamesOf(largest);
            before = largest.ContentCount;
            table = new Nid(NidType.ContentsTable, largest.Nid.Index);
            (heapBefore, rowsBefore) = TableConsistency.Blocks(source, table);
            Assert.NotEmpty(rowsBefore);
            // A few messages leave, with some whose row has a value in a subnode among them.
            var rows = source.ReadTableContext(table).Rows.ToList();
            var inSubnode = rows.Where(r => r.Values.Any(v => v.IsInSubnode)).Select(r => r.RowId).Take(2).ToList();
            valuesBefore = TableConsistency.ValueSubnodes(source, table).Has.Count;
            leaving.AddRange(rows.Where((r, i) => i == 1 || i == rows.Count / 2 || inSubnode.Contains(r.RowId)).Select(r => new Nid(r.RowId)));
            changing.AddRange(rows.Where((r, i) => i % 20 == 11 && !inSubnode.Contains(r.RowId)).Select(r => new Nid(r.RowId)).Take(3));
            other = folders[1].Nid;
            coming = folders[1].EnumerateMessages().Select(m => (Nid?)m.Nid).FirstOrDefault();
        }

        var updated = AssertSameAsCopy(path, o =>
        {
            foreach (var nid in leaving) o.LeaveOut.Add(nid);
            for (int i = 0; i < changing.Count; i++)
            {
                if (i % 3 == 0) o.MarkAsRead(changing[i], read: i % 2 == 0);
                else if (i % 3 == 1) o.SetProperty(changing[i], Property.Unicode(PropertyTags.Subject, $"Changed where it is {i}"));
                else o.Move(changing[i], other);
            }
            if (coming is { } c) o.Move(c, new Nid(NidType.NormalFolder, table.Index));
        });

        using var pst = PstFile.Open(updated);
        var folder = Folder(pst, names);
        int moved = Enumerable.Range(0, changing.Count).Count(i => i % 3 == 2);
        Assert.Equal(before - leaving.Count - moved + (coming == null ? 0 : 1), folder.ContentCount);
        Assert.Equal(folder.ContentCount, folder.EnumerateMessages().Count());
        var (heap, rowBlocks) = TableConsistency.Blocks(pst, table);
        // The values of the rows that went lay all over the heap; what no row of them touched stayed.
        Assert.True(heap.Intersect(heapBefore).Any(), $"Of {heapBefore.Count} blocks of the heap, none stayed.");
        Assert.True(rowBlocks.Intersect(rowsBefore).Any(), $"Of {rowsBefore.Count} blocks of the rows, none stayed.");
        var (has, named) = TableConsistency.ValueSubnodes(pst, table);
        Assert.Equal(named, has);
        if (valuesBefore > 0) Assert.True(has.Count < valuesBefore, $"Of {valuesBefore} subnodes with values, {has.Count} are left.");
    }

    [Fact]
    public async Task An_Outlook_file_changed_twice_rebuilds_its_maps_once_and_keeps_them()
    {
        var work = _dir.File("south.pst");
        File.Copy(await TestFiles.EnronSouth(), work);
        using (var pst = PstFile.Open(work)) Assert.Equal(0, pst.Header.AMapValid);
        for (int run = 0; run < 2; run++)
        {
            using (var session = PstExportSession.Update(work))
            {
                session.AddMessage("Inbox", StoreWriterTests.Mail($"Run {run}", read: true));
                session.Complete();
            }
            using var pst = PstFile.Open(work);
            Assert.Equal(0x02, pst.Header.AMapValid);
            Assert.DoesNotContain(NdbConsistency.Problems(pst), p => p.Contains("allocation map") || p.Contains("free"));
        }
    }

    [Fact]
    public async Task The_largest_Enron_mailbox_changed_in_place_keeps_its_maps_and_references_whole()
    {
        var path = await TestFiles.EnronLay();
        var work = _dir.File("lay.pst");
        File.Copy(path, work);
        var options = new PstUpdateOptions();
        string[] fromNames;
        string fromPath, toPath;
        int before, moved = 20, leftOut = 100;
        using (var pst = PstFile.Open(path))
        {
            var folders = AllFolders(pst.Store.IpmSubtree!).Where(f => !f.IsSearchFolder).OrderByDescending(f => f.ContentCount).ToList();
            var from = folders[0];
            var to = folders[1];
            fromNames = NamesOf(from);
            fromPath = string.Join("/", fromNames);
            toPath = string.Join("/", NamesOf(to));
            var rows = from.EnumerateMessages().ToList();
            before = rows.Count;
            foreach (var row in rows.Take(leftOut)) options.LeaveOut.Add(row.Nid);
            foreach (var row in rows.Skip(leftOut).Take(moved)) options.Move(row.Nid, to.Nid);
            foreach (var row in rows.Skip(leftOut + moved).Take(50)) options.MarkAsRead(row.Nid, !row.IsRead);
        }
        int toBefore = XstSnapshot.Read(path).SubjectsIn(toPath).Count;
        using (var session = PstExportSession.Update(work, options))
        {
            for (int i = 0; i < 200; i++) session.AddMessage(FolderPath.FromNames(fromNames), StoreWriterTests.Mail($"Added {i:D3}", read: false));
            session.Complete();
        }

        using var original = PstFile.Open(path);
        using var updated = PstFile.Open(work);
        Assert.Empty(NewProblems(original, updated));
        var oldStoreProblems = StoreConsistency.Problems(original).ToHashSet();
        Assert.DoesNotContain(StoreConsistency.Problems(updated), p => !oldStoreProblems.Contains(p));
        var xst = XstSnapshot.Read(work);
        Assert.Equal(before - leftOut - moved + 200, xst.SubjectsIn(fromPath).Count);
        Assert.Equal(toBefore + moved, xst.SubjectsIn(toPath).Count);
    }

    // ----- a change that stops half way -----

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void A_change_that_stops_at_any_write_leaves_the_file_as_it_was_or_as_it_would_be(bool unflushedWritesLand)
    {
        var path = Mixed();
        Nid archive = FolderNid(path, "Archive");
        void Change(PstUpdateOptions o)
        {
            o.LeaveOut.Add(MessageNid(path, "Invoice März"));
            o.Move(MessageNid(path, "Newsletter"), archive);
            o.MarkAsRead(MessageNid(path, "Re: Plan 2027"), read: false);
            o.RenameFolder(archive, "Archiv");
        }

        // The change as it should be, and how many writes, flushes and length changes it takes.
        var done = _dir.File("done.pst");
        File.Copy(path, done);
        var options = new PstUpdateOptions();
        Change(options);
        CrashingTarget? counter = null;
        using (var session = PstExportSession.Update(done, options, h => counter = new CrashingTarget(h, int.MaxValue, true)))
            session.Complete();
        int operations = counter!.Operations;
        Assert.True(operations > 10, $"The change took {operations} operations only.");

        using var original = PstFile.Open(path);
        using var expected = PstFile.Open(done);
        var originalProblems = NdbConsistency.Problems(original).ToHashSet();
        for (int stop = 0; stop <= operations; stop++)
        {
            var work = _dir.File($"stopped-{stop}.pst");
            File.Copy(path, work);
            options = new PstUpdateOptions();
            Change(options);
            bool wentThrough = false;
            try
            {
                using var session = PstExportSession.Update(work, options, h => new CrashingTarget(h, stop, unflushedWritesLand));
                session.Complete();
                wentThrough = true;
            }
            catch (IOException) when (stop < operations)
            {
            }

            using (var pst = PstFile.Open(work))
            {
                bool asItWas = NodeComparison.Differences(original, pst).Count == 0;
                bool asItWouldBe = NodeComparison.Differences(expected, pst).Count == 0;
                Assert.True(asItWas || asItWouldBe, $"Stopped at operation {stop}, the file is neither as it was nor as it would be.");
                // A change that stops once its new header is on the disk is made, and says so; the maps may be marked
                // as not valid then. (One that stops while the header is written cannot know whether it landed.)
                if (wentThrough)
                    Assert.True(asItWouldBe, $"Stopped at operation {stop}, the change went through, but the file is as it was.");
                Assert.Empty(StoreConsistency.Problems(pst));
                // Maps marked as not valid are not checked; the next change rebuilds them.
                Assert.DoesNotContain(NdbConsistency.Problems(pst), p => !originalProblems.Contains(p));
            }

            // The next change takes the file as it is, and leaves it whole.
            using (var session = PstExportSession.Update(work))
            {
                session.AddMessage("Inbox", StoreWriterTests.Mail("After the stop", read: true));
                session.Complete();
            }
            using (var pst = PstFile.Open(work))
            {
                Assert.Equal(0x02, pst.Header.AMapValid);
                Assert.DoesNotContain(NdbConsistency.Problems(pst), p => !originalProblems.Contains(p));
                Assert.Empty(StoreConsistency.Problems(pst));
            }
            File.Delete(work);
        }
    }

    // A disk that is full for a moment, a network drive that drops one request: the operation fails, the next ones
    // work again. Unlike a crash, the change then cleans up after itself, and that must not harm the file either.
    [Fact]
    public void A_change_whose_write_fails_once_leaves_the_file_as_it_was_or_as_it_would_be()
    {
        var path = Mixed();
        void Change(PstUpdateOptions o)
        {
            o.LeaveOut.Add(MessageNid(path, "Invoice März"));
            o.RenameFolder(FolderNid(path, "Archive"), "Archiv");
        }
        // Enough new mail that the file grows: the new B-tree pages then lie beyond its old end.
        static void Add(PstExportSession session)
        {
            for (int i = 0; i < 120; i++)
            {
                var mail = StoreWriterTests.Mail($"Grown {i:D3}", read: false);
                mail.Body = new string((char)('a' + i % 26), 3000);
                session.AddMessage("Inbox", mail);
            }
        }

        var done = _dir.File("done.pst");
        File.Copy(path, done);
        var options = new PstUpdateOptions();
        Change(options);
        FailingOnceTarget? counter = null;
        using (var session = PstExportSession.Update(done, options, h => counter = new FailingOnceTarget(h, -1)))
        {
            Add(session);
            session.Complete();
        }
        Assert.True(new FileInfo(done).Length > new FileInfo(path).Length, "The change makes the file longer.");

        // Every flush, length change and header write, and some of the writes between them.
        var failAt = new SortedSet<int>(counter!.Marks);
        for (int i = 0; i < counter.Operations; i += 37) failAt.Add(i);
        Assert.True(counter.Marks.Count >= 8, $"The change took {counter.Marks.Count} flushes, length changes and header writes only.");

        using var original = PstFile.Open(path);
        var originalProblems = NdbConsistency.Problems(original).ToHashSet();
        foreach (int fail in failAt)
        {
            var work = _dir.File($"failed-{fail}.pst");
            File.Copy(path, work);
            options = new PstUpdateOptions();
            Change(options);
            FailingOnceTarget? target = null;
            int leftOut = 0;
            string thrown = "nothing";
            try
            {
                using var session = PstExportSession.Update(work, options, h => target = new FailingOnceTarget(h, fail));
                Add(session);
                leftOut = session.Complete().Failures.Count;
            }
            catch (Exception ex) when (ex is IOException or InvalidOperationException)
            {
                thrown = ex.GetType().Name + ": " + ex.Message + " / " + ex.InnerException?.Message;
            }
            Assert.True(target!.Failed, $"Operation {fail} was not reached.");

            using (var pst = PstFile.Open(work))
            {
                // A failure of the commit leaves the old file or the new one. A write that fails while a mail is
                // added leaves that mail out, and the session says so; the rest of the change goes through. (The new
                // mails get the time they were added at, so the new file is told by what it holds, not by its bytes.)
                var top = pst.Store.IpmSubtree!;
                int grown = top.GetFolders().Single(f => f.Name == "Inbox").EnumerateMessages().Count(m => m.Subject!.StartsWith("Grown"));
                if (grown == 0)
                {
                    Assert.Empty(NodeComparison.Differences(original, pst));
                }
                else
                {
                    Assert.True(grown == 120 - leftOut && leftOut <= 1, $"Operation {fail} failed ({thrown}): the file holds {grown} of the new mails, {leftOut} left out.");
                    // The change is made, so the session says so: a caller told it failed would make it again.
                    Assert.True(thrown == "nothing", $"Operation {fail}: the change is in the file, yet Complete threw {thrown}.");
                    Assert.Contains(top.GetFolders(), f => f.Name == "Archiv");
                    Assert.DoesNotContain(top.GetFolders().SelectMany(f => f.EnumerateMessages()), m => m.Subject == "Invoice März");
                }
                Assert.Empty(StoreConsistency.Problems(pst));
                Assert.DoesNotContain(NdbConsistency.Problems(pst), p => !originalProblems.Contains(p));
            }

            using (var session = PstExportSession.Update(work))
            {
                session.AddMessage("Inbox", StoreWriterTests.Mail("After the failure", read: true));
                session.Complete();
            }
            using (var pst = PstFile.Open(work))
            {
                Assert.Equal(0x02, pst.Header.AMapValid);
                Assert.DoesNotContain(NdbConsistency.Problems(pst), p => !originalProblems.Contains(p));
                Assert.Empty(StoreConsistency.Problems(pst));
            }
            File.Delete(work);
        }
    }

    // A file one of whose operations fails, after which it works again. Marks are the operations a commit depends
    // on: flushes, length changes and writes of the header.
    private sealed class FailingOnceTarget(SafeFileHandle handle, int failAt) : UpdateTarget(handle, ownsHandle: false)
    {
        public int Operations { get; private set; }

        public List<int> Marks { get; } = new();

        public bool Failed { get; private set; }

        public override void Write(long offset, ReadOnlySpan<byte> data)
        {
            Step(mark: offset == 0);
            base.Write(offset, data);
        }

        public override void SetLength(long length)
        {
            Step(mark: true);
            base.SetLength(length);
        }

        public override void Flush()
        {
            Step(mark: true);
            base.Flush();
        }

        private void Step(bool mark)
        {
            int operation = Operations++;
            if (mark) Marks.Add(operation);
            if (operation == failAt)
            {
                Failed = true;
                throw new IOException("The test failed this operation.");
            }
        }
    }

    // A file that stops taking writes at a chosen operation, as when the process or the machine stops there. Writes
    // not yet flushed are lost, or land, as the test asks.
    private sealed class CrashingTarget(SafeFileHandle handle, int stopAt, bool unflushedWritesLand) : UpdateTarget(handle, ownsHandle: false)
    {
        private readonly List<Action> _pending = new();
        private bool _stopped;

        public int Operations { get; private set; }

        public override void Write(long offset, ReadOnlySpan<byte> data)
        {
            byte[] copy = data.ToArray();
            Do(() => base.Write(offset, copy));
        }

        public override void SetLength(long length) => Do(() => base.SetLength(length));

        public override void Flush()
        {
            Step();
            foreach (var action in _pending) action();
            _pending.Clear();
            base.Flush();
        }

        private void Do(Action action)
        {
            Step();
            if (unflushedWritesLand) action();
            else _pending.Add(action);
        }

        private void Step()
        {
            if (_stopped || Operations >= stopAt)
            {
                if (!_stopped)
                {
                    _stopped = true;
                    _pending.Clear(); // what was not flushed is lost
                }
                throw new IOException("The test stopped the file here.");
            }
            Operations++;
        }
    }

    // ----- a file whose own bookkeeping cannot be trusted -----

    [Fact]
    public void A_block_counter_that_lags_behind_does_not_make_new_blocks_take_the_place_of_old_ones()
    {
        var path = Mixed();
        var work = _dir.File("lagging.pst");
        var bytes = File.ReadAllBytes(path);
        ulong counter = System.Buffers.Binary.BinaryPrimitives.ReadUInt64LittleEndian(bytes.AsSpan(516));
        Assert.True(counter > 0x100);
        System.Buffers.Binary.BinaryPrimitives.WriteUInt64LittleEndian(bytes.AsSpan(516), 4); // bidNextB
        FixHeaderChecksums(bytes);
        File.WriteAllBytes(work, bytes);

        using (var session = PstExportSession.Update(work))
        {
            session.AddMessage("Archive", StoreWriterTests.Mail("After the counter", read: true));
            session.Complete();
        }

        using var original = PstFile.Open(path);
        using var updated = PstFile.Open(work);
        // Every message the file had reads as before; only the folder that got the mail, and its tables, changed.
        Assert.Empty(NodeComparison.Differences(original, updated, nid => nid.Type != NidType.NormalMessage || !original.Nodes.TryFindNode(nid, out _)));
        Assert.Empty(NewProblems(original, updated));
        Assert.Empty(StoreConsistency.Problems(updated));
        Assert.True(updated.Header.BidNextB > counter, "The counter is past every block of the file again.");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void A_block_that_claims_to_lie_on_an_allocation_map_page_is_reported_before_anything_is_written(bool rebuildMaps)
    {
        // The entry of a block names the place of the first allocation map. A change writes that page anew when it
        // takes or gives up space in its region; taking the block at its word would have a map written over it, or
        // the block given up where the map lies.
        var path = Mixed();
        var work = _dir.File($"on-a-map-{rebuildMaps}.pst");
        var bytes = File.ReadAllBytes(path);
        using (var pst = PstFile.Open(path))
        {
            Assert.True(pst.Nodes.TryFindNode(MessageNid(path, "Newsletter"), out var node));
            Assert.True(pst.Nodes.TryFindBlock(node.DataBid, out var block));
            RedirectBlock(bytes, pst, block.Bid, PstConstants.FirstAMapOffset);
        }
        if (rebuildMaps) bytes[248] = 0; // fAMapValid: the maps are made anew from the B-trees
        FixHeaderChecksums(bytes);
        File.WriteAllBytes(work, bytes);

        Assert.Throws<PstFormatException>(() =>
        {
            using var session = PstExportSession.Update(work);
            session.AddMessage("Inbox", StoreWriterTests.Mail("After", read: true));
            session.Complete();
        });
        Assert.Equal(bytes, File.ReadAllBytes(work));
    }

    [Fact]
    public void A_block_that_claims_to_lie_beyond_any_file_is_reported_when_the_maps_are_rebuilt()
    {
        var path = Mixed();
        var work = _dir.File("beyond.pst");
        var bytes = File.ReadAllBytes(path);
        var span = bytes.AsSpan();
        // Down the block B-tree to its first leaf (cLevel at 491), whose last entry (BID, IB, cb, cRef) gets an
        // offset that, with the size of the block added, is no number any more.
        long page = (long)System.Buffers.Binary.BinaryPrimitives.ReadUInt64LittleEndian(span.Slice(240));
        while (bytes[page + 491] != 0)
            page = (long)System.Buffers.Binary.BinaryPrimitives.ReadUInt64LittleEndian(span.Slice((int)page + 16));
        int entry = (int)page + (bytes[page + 488] - 1) * 24;
        System.Buffers.Binary.BinaryPrimitives.WriteUInt64LittleEndian(span.Slice(entry + 8), 0x7FFFFFFFFFFFFFC0);
        System.Buffers.Binary.BinaryPrimitives.WriteUInt32LittleEndian(span.Slice((int)page + 500), Crc.Compute(span.Slice((int)page, 496)));
        bytes[248] = 0; // fAMapValid: the maps are made anew from the B-trees
        FixHeaderChecksums(bytes);
        File.WriteAllBytes(work, bytes);

        Assert.Throws<PstFormatException>(() => PstExportSession.Update(work).Dispose());
        Assert.Equal(bytes, File.ReadAllBytes(work));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void A_block_entry_that_names_the_place_of_another_block_does_not_give_that_space_up(bool rebuildMaps)
    {
        var path = Mixed();
        var work = _dir.File($"redirected-{rebuildMaps}.pst");
        Nid target = MessageNid(path, "Re: Plan 2027"), victim = MessageNid(path, "Newsletter");
        var bytes = File.ReadAllBytes(path);
        BlockEntry victimBlock;
        using (var pst = PstFile.Open(path))
        {
            Assert.True(pst.Nodes.TryFindNode(victim, out var v));
            Assert.True(pst.Nodes.TryFindBlock(v.DataBid, out victimBlock));
            Assert.True(pst.Nodes.TryFindNode(target, out var t));
            Assert.True(pst.Nodes.TryFindBlock(t.DataBid, out var targetBlock));
            // The entry of the block of one message names the place of the block of another.
            RedirectBlock(bytes, pst, targetBlock.Bid, victimBlock.Offset);
        }
        if (rebuildMaps) bytes[248] = 0; // fAMapValid: the maps are made anew from the B-trees
        FixHeaderChecksums(bytes);
        File.WriteAllBytes(work, bytes);

        var leaveOut = new PstUpdateOptions();
        leaveOut.LeaveOut.Add(target);
        using (var session = PstExportSession.Update(work, leaveOut))
            Assert.Empty(session.Complete().Failures);

        // The space of the other block stays used, so the next change does not write over it.
        Assert.True(MarkedUsed(File.ReadAllBytes(work), victimBlock.Offset), "The space of a block still used was given up.");
        using (var session = PstExportSession.Update(work))
        {
            for (int i = 0; i < 40; i++) session.AddMessage("Archive", StoreWriterTests.Mail($"Later {i}", read: true));
            Assert.Empty(session.Complete().Failures);
        }

        using var updated = PstFile.Open(work);
        Assert.Equal("Newsletter", updated.Store.GetMessage(victim).Subject);
        Assert.False(updated.Nodes.TryFindNode(target, out _));
        Assert.Equal(40, Folder(updated, "Archive").EnumerateMessages().Count(m => m.Subject?.StartsWith("Later ", StringComparison.Ordinal) == true));
        Assert.Empty(StoreConsistency.Problems(updated));
    }

    [Fact]
    public void Allocation_maps_that_call_used_space_free_do_not_make_a_change_write_over_the_file()
    {
        // A map the header calls valid is checked by its CRC only, and a program that writes wrong maps gives them the
        // right one. This one calls everything but its own pages free: a change that took it at its word would write
        // its new blocks over the blocks the file has.
        var path = Mixed();
        var work = _dir.File("wrong-maps.pst");
        var bytes = File.ReadAllBytes(path);
        const int amap = (int)PstConstants.FirstAMapOffset;
        Assert.Equal(0x02, bytes[248]);
        Assert.Equal((byte)PageType.AMap, bytes[amap + 496]);
        bytes.AsSpan(amap + 2, 494).Clear(); // the first 16 units are the AMap and the PMap page
        System.Buffers.Binary.BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan(amap + 500), Crc.Compute(bytes.AsSpan(amap, 496)));
        File.WriteAllBytes(work, bytes);

        using (var session = PstExportSession.Update(work))
        {
            for (int i = 0; i < 30; i++)
            {
                var mail = StoreWriterTests.Mail($"Added past the wrong map {i:D2}", read: false);
                mail.Body = new string((char)('a' + i % 26), 3000);
                session.AddMessage("Inbox", mail);
            }
            session.Complete();
        }

        using var original = PstFile.Open(path);
        using (var updated = PstFile.Open(work))
        {
            // Every message the file had reads as before. The maps of the regions the change did not touch may be as
            // wrong as the one it found, so the header leaves them to be made anew.
            Assert.Empty(NodeComparison.Differences(original, updated, nid => nid.Type != NidType.NormalMessage || !original.Nodes.TryFindNode(nid, out _)));
            Assert.Empty(StoreConsistency.Problems(updated));
            Assert.Equal(30, updated.Store.IpmSubtree!.GetFolders().Single(f => f.Name == "Inbox").EnumerateMessages().Count(m => m.Subject!.StartsWith("Added past the wrong map", StringComparison.Ordinal)));
            Assert.Equal(0, updated.Header.AMapValid);
        }

        // The next change makes the maps anew from the B-trees, and they are right again.
        using (var session = PstExportSession.Update(work))
        {
            session.AddMessage("Inbox", StoreWriterTests.Mail("After the maps were made anew", read: true));
            session.Complete();
        }
        using (var updated = PstFile.Open(work))
        {
            Assert.Empty(NewProblems(original, updated));
            Assert.Empty(StoreConsistency.Problems(updated));
        }
    }

    [Fact]
    public void A_map_that_cannot_be_read_where_space_is_only_given_up_does_not_fail_a_change_that_is_made()
    {
        var path = _dir.File("bad-map.pst");
        Pst.Write(path, top =>
        {
            var bulk = top.AddFolder("Bulk");
            for (int i = 0; i < 600; i++)
            {
                var mail = StoreWriterTests.Mail($"Message {i:D4}", read: true);
                mail.Body = new string((char)('a' + i % 26), 3000) + i;
                bulk.AddMessage(mail);
            }
        });
        // Free space early in the file, which the next change takes: nothing is taken in the region of the last
        // message, whose space is only given up.
        var early = new PstUpdateOptions();
        for (int i = 0; i < 150; i++) early.LeaveOut.Add(MessageNid(path, $"Message {i:D4}"));
        using (var session = PstExportSession.Update(path, early))
            Assert.Empty(session.Complete().Failures);

        Nid late = MessageNid(path, "Message 0599");
        long region;
        using (var pst = PstFile.Open(path))
        {
            Assert.Equal(0x02, pst.Header.AMapValid);
            Assert.True(pst.Nodes.TryFindNode(late, out var node));
            Assert.True(pst.Nodes.TryFindBlock(node.DataBid, out var block));
            region = (block.Offset - PstConstants.FirstAMapOffset) / PstConstants.AMapSpan;
        }
        Assert.True(region > 0);
        var bytes = File.ReadAllBytes(path);
        bytes[PstConstants.FirstAMapOffset + region * PstConstants.AMapSpan + 500] ^= 0xFF; // its CRC no longer matches
        File.WriteAllBytes(path, bytes);

        var leaveOut = new PstUpdateOptions();
        leaveOut.LeaveOut.Add(late);
        PstExportResult result;
        using (var session = PstExportSession.Update(path, leaveOut))
            result = session.Complete();

        // Before, Complete threw although the change was in the file: a caller who tried again changed it twice.
        Assert.Equal(0, Assert.Single(result.Parts).Header.AMapValid);
        using (var pst = PstFile.Open(path))
        {
            Assert.False(pst.Nodes.TryFindNode(late, out _));
            Assert.Equal(0, pst.Header.AMapValid);
            Assert.Empty(StoreConsistency.Problems(pst));
        }

        // The next change makes the maps anew.
        using (var session = PstExportSession.Update(path))
        {
            session.AddMessage("Bulk", StoreWriterTests.Mail("After", read: true));
            Assert.Empty(session.Complete().Failures);
        }
        using (var pst = PstFile.Open(path))
        {
            Assert.Equal(0x02, pst.Header.AMapValid);
            Assert.Empty(StoreConsistency.Problems(pst));
            Assert.DoesNotContain(NdbConsistency.Problems(pst), p => p.Contains("allocation map") || p.Contains("free"));
            Assert.Contains(Folder(pst, "Bulk").EnumerateMessages(), m => m.Subject == "After");
        }
    }

    // Points the entry of a block in the leaves of the block B-tree at another place.
    private static void RedirectBlock(byte[] file, PstFile pst, Bid bid, long offset)
    {
        ulong key = bid.Value & ~Bid.ReservedMask;
        foreach (var page in pst.Nodes.EnumeratePages(pst.Header.BrefBbt, PageType.Bbt).Select(p => (int)p.Ib))
        {
            if (file[page + 491] != 0) continue; // cLevel: a leaf
            for (int i = 0; i < file[page + 488]; i++)
            {
                int entry = page + i * 24;
                if ((System.Buffers.Binary.BinaryPrimitives.ReadUInt64LittleEndian(file.AsSpan(entry)) & ~Bid.ReservedMask) != key) continue;
                System.Buffers.Binary.BinaryPrimitives.WriteUInt64LittleEndian(file.AsSpan(entry + 8), (ulong)offset);
                System.Buffers.Binary.BinaryPrimitives.WriteUInt32LittleEndian(file.AsSpan(page + 500), Crc.Compute(file.AsSpan(page, 496)));
                return;
            }
        }
        throw new InvalidOperationException($"Block {bid} is not in the block B-tree.");
    }

    // Whether the allocation map of its region marks the 64 bytes at an offset as used.
    private static bool MarkedUsed(byte[] file, long offset)
    {
        long region = (offset - PstConstants.FirstAMapOffset) / PstConstants.AMapSpan;
        long start = PstConstants.FirstAMapOffset + region * PstConstants.AMapSpan;
        long unit = (offset - start) / 64;
        return (file[start + unit / 8] & (0x80 >> (int)(unit % 8))) != 0;
    }

    private static void FixHeaderChecksums(byte[] file)
    {
        System.Buffers.Binary.BinaryPrimitives.WriteUInt32LittleEndian(file.AsSpan(4), Crc.Compute(file.AsSpan(8, 471)));
        System.Buffers.Binary.BinaryPrimitives.WriteUInt32LittleEndian(file.AsSpan(524), Crc.Compute(file.AsSpan(8, 516)));
    }

    // ----- helpers -----

    // Changes a copy of the file at path in place and makes a copy of it with the same changes; the two must hold
    // the same nodes, agree with themselves, and read the same.
    private string AssertSameAsCopy(string path, Action<PstChangeOptions>? change = null, Action<PstExportSession>? add = null)
    {
        string name = Path.GetFileNameWithoutExtension(path);
        var updated = _dir.File(name + "-updated.pst");
        var copy = _dir.File(name + "-copy.pst");
        File.Copy(path, updated, overwrite: true);

        var copyOptions = new PstCopyOptions();
        change?.Invoke(copyOptions);
        using (var source = PstFile.Open(path))
        using (var session = PstExportSession.CreateCopy(source, copy, copyOptions))
        {
            add?.Invoke(session);
            Assert.Empty(session.Complete().Failures);
        }

        var updateOptions = new PstUpdateOptions();
        change?.Invoke(updateOptions);
        using (var session = PstExportSession.Update(updated, updateOptions))
        {
            add?.Invoke(session);
            Assert.Empty(session.Complete().Failures);
        }

        using var original = PstFile.Open(path);
        using var expected = PstFile.Open(copy);
        using var actual = PstFile.Open(updated);
        // A table of many rows is changed where it is and a copy writes it anew: the two hold the same rows, each
        // with the same values, but not in the same blocks nor in the same order. A message written anew gets a
        // search key of its own, which its row in the contents table shows: of those rows only that they are there.
        var known = original.Nodes.EnumerateNodes().Select(n => n.Nid.Value).ToHashSet();
        static bool IsRows(Nid nid) => nid.Type is NidType.ContentsTable or NidType.SearchContentsTable;
        Assert.Empty(NodeComparison.Differences(expected, actual, nid => IsRows(nid) || (add != null && !known.Contains(nid.Value))));
        var tables = expected.Nodes.EnumerateNodes().Select(n => n.Nid).Where(IsRows).ToList();
        Assert.Equal(tables, actual.Nodes.EnumerateNodes().Select(n => n.Nid).Where(IsRows));
        foreach (var table in tables)
        {
            if (NodeComparison.Same(expected, actual, table)) continue;
            var rows = TableConsistency.RowsById(expected, table, withVersion: add == null);
            var rowsNow = TableConsistency.RowsById(actual, table, withVersion: add == null);
            if (add != null)
            {
                foreach (uint id in rows.Keys.Where(id => !known.Contains(id)).ToList()) rows[id] = "new";
                foreach (uint id in rowsNow.Keys.Where(id => !known.Contains(id)).ToList()) rowsNow[id] = "new";
            }
            Assert.Equal(rows, rowsNow);
            var problemsBefore = known.Contains(table.Value) ? TableConsistency.Problems(original, table) : [];
            Assert.DoesNotContain(TableConsistency.Problems(actual, table), p => !problemsBefore.Contains(p));
        }
        Assert.Equal(StoreConsistency.Problems(expected), StoreConsistency.Problems(actual));
        Assert.Empty(NewProblems(original, actual));
        SnapshotAssert.Equal(ApiSnapshot.Read(expected), ApiSnapshot.Read(actual));
        SnapshotAssert.Equal(XstSnapshot.Read(copy).Folders, XstSnapshot.Read(updated).Folders);
        return updated;
    }

    // What is wrong with the node database of a file after a change that was not wrong before: an Outlook file can
    // count references it does not have or keep blocks nothing refers to, a file can mark space as used that nothing
    // uses, and a change leaves those as they are. Maps that were not valid before are checked after.
    private static List<string> NewProblems(PstFile before, PstFile after)
    {
        var old = NdbConsistency.Problems(before).ToHashSet();
        Assert.Equal(0x02, after.Header.AMapValid);
        return NdbConsistency.Problems(after).Where(p => !old.Contains(p)).ToList();
    }

    private static void AssertAsItWas(string path, string work)
    {
        using var original = PstFile.Open(path);
        using var pst = PstFile.Open(work);
        Assert.Empty(NodeComparison.Differences(original, pst));
        Assert.Equal(File.ReadAllBytes(path).AsSpan(0, 564).ToArray(), File.ReadAllBytes(work).AsSpan(0, 564).ToArray());
        Assert.Equal(new FileInfo(path).Length, new FileInfo(work).Length);
        Assert.Equal(NdbConsistency.Problems(original), NdbConsistency.Problems(pst));
    }

    private static Task<string> RealFile(string name) => name switch
    {
        "south" => TestFiles.EnronSouth(),
        "harris" => TestFiles.EnronHarris(),
        "pereira" => TestFiles.EnronPereira(),
        "lay" => TestFiles.EnronLay(),
        "dist-list" => TestFiles.DistributionList(),
        _ => TestFiles.Small(name),
    };

    private string Mixed()
    {
        var path = _dir.File("mixed.pst");
        if (!File.Exists(path)) SampleStores.WriteMixed(path);
        return path;
    }

    // A store with a folder of so many messages that its contents table keeps its rows in a subnode, and a
    // folder with one message.
    private string Many(int messages)
    {
        var path = _dir.File($"many-{messages}.pst");
        if (!File.Exists(path))
        {
            Pst.Write(path, top =>
            {
                var bulk = top.AddFolder("Bulk");
                for (int i = 0; i < messages; i++)
                    bulk.AddMessage(StoreWriterTests.Mail($"Message {i:D4}", read: i % 3 == 0));
                top.AddFolder("Inbox");
                top.AddFolder("Other").AddMessage(StoreWriterTests.Mail("Alone", read: true));
            });
        }
        return path;
    }

    private static PstFolder Folder(PstFile pst, params string[] names)
    {
        var folder = pst.Store.IpmSubtree!;
        foreach (var name in names)
            folder = folder.GetFolders().Single(f => f.Name == name);
        return folder;
    }

    private static IEnumerable<PstFolder> AllFolders(PstFolder folder)
    {
        yield return folder;
        foreach (var child in folder.GetFolders())
            foreach (var inner in AllFolders(child))
                yield return inner;
    }

    // The names of a folder and the folders above it, from the top of the folders.
    private static string[] NamesOf(PstFolder folder)
    {
        var names = new List<string>();
        for (var current = folder; current.Parent is { } parent; current = parent)
        {
            if (current.Nid == current.Store.IpmSubtree!.Nid) break;
            names.Add(current.Name);
        }
        names.Reverse();
        return names.ToArray();
    }

    private static Nid MessageNid(string path, string subject)
    {
        using var pst = PstFile.Open(path);
        return MessageNid(pst, subject);
    }

    private static Nid MessageNid(PstFile pst, string subject) =>
        AllFolders(pst.Store.IpmSubtree!).SelectMany(f => f.EnumerateMessages()).Single(m => m.Subject == subject).Nid;

    private static Nid FolderNid(string path, params string[] names)
    {
        using var pst = PstFile.Open(path);
        return Folder(pst, names).Nid;
    }
}

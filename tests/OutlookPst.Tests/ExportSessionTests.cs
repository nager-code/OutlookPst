using System.IO.Compression;
using OutlookPst.Foundation;
using OutlookPst.Messaging;
using OutlookPst.Tests.Support;

namespace OutlookPst.Tests;

/// <summary>The streaming export: items pushed one by one, written as they arrive.</summary>
public sealed class ExportSessionTests : IDisposable
{
    private readonly TempDirectory _dir = new();

    public void Dispose() => _dir.Dispose();

    [Fact]
    public void Items_pushed_from_several_threads_all_arrive()
    {
        var path = _dir.File("session.pst");
        using (var session = Pst.Create(path, new PstExportOptions { StoreDisplayName = "Session", QueueCapacity = 8 }))
        {
            session.SetSpecialFolder("Inbox", SpecialFolder.Inbox);
            Parallel.For(0, 200, i => session.AddMessage(i % 2 == 0 ? "Inbox" : FolderPath.FromNames("Inbox", "Sub/Folder"),
                StoreWriterTests.Mail($"Mail {i:D3}", read: true), "IPF.Note"));
            var result = session.Complete();
            Assert.Empty(result.Failures);
            Assert.Equal(path, Assert.Single(result.Parts).Name);
        }

        var store = XstSnapshot.Read(path);
        Assert.Equal(100, store.In("Inbox").Count);
        Assert.Equal(100, store.In("Inbox/Sub/Folder").Count);
    }

    private static readonly PstExportOptions Compressed = new() { Compress = true };

    [Fact]
    public void A_compressed_export_leaves_an_archive_of_each_part_and_nothing_beside_it()
    {
        var path = _dir.File("zipped.pst");
        var payload = new byte[300_000];
        Random.Shared.NextBytes(payload);
        PstExportResult result;
        using (var session = PstExportSession.CreateWithAutoRoll(path, autoRollBytes: 1_000_000, Compressed))
        {
            for (var i = 0; i < 12; i++)
            {
                var mail = StoreWriterTests.Mail($"Mail {i:D2}", read: true);
                mail.Attachments.Add(new AttachmentItem { FileName = $"data-{i}.bin", Content = payload });
                session.AddMessage("Inbox", mail, "IPF.Note");
            }
            result = session.Complete();
        }

        Assert.True(result.Parts.Count > 1, $"Expected several parts, got {result.Parts.Count}");
        var subjects = new List<string?>();
        foreach (var part in result.Parts)
        {
            Assert.EndsWith(".pst.zip", part.Name);
            Assert.False(File.Exists(part.Name[..^4]), "the part was left beside its archive");
            Assert.False(File.Exists(part.Name + ".tmp"), "the archive was left under its temporary name");
            var unpacked = _dir.File(Path.GetFileNameWithoutExtension(part.Name) + ".unpacked");
            using (var archive = ZipFile.OpenRead(part.Name))
                Assert.Single(archive.Entries).ExtractToFile(unpacked);
            subjects.AddRange(XstSnapshot.Read(unpacked).In("Inbox").Select(m => m.Subject));
        }
        Assert.Equal(Enumerable.Range(0, 12).Select(i => $"Mail {i:D2}"), subjects.Order());
    }

    [Fact]
    public void A_split_export_continues_in_further_files_that_each_open_on_their_own()
    {
        var path = _dir.File("split.pst");
        var payload = new byte[300_000];
        Random.Shared.NextBytes(payload);
        PstExportResult result;
        using (var session = Pst.CreateSplit(path, maxBytesPerFile: 1_000_000))
        {
            for (var i = 0; i < 12; i++)
            {
                var mail = StoreWriterTests.Mail($"Mail {i:D2}", read: true);
                mail.Attachments.Add(new AttachmentItem { FileName = $"data-{i}.bin", Content = payload });
                session.AddMessage("Inbox", mail, "IPF.Note");
            }
            result = session.Complete();
        }

        Assert.True(result.Parts.Count > 1, $"Expected several parts, got {result.Parts.Count}");
        // Every part holds mails: a part is only started for an item that goes into it.
        Assert.All(result.Parts, p => Assert.NotEmpty(XstSnapshot.Read(p.Name).In("Inbox")));
        var subjects = result.Parts.SelectMany(p => XstSnapshot.Read(p.Name).In("Inbox").Select(m => m.Subject)).Order().ToList();
        Assert.Equal(Enumerable.Range(0, 12).Select(i => $"Mail {i:D2}"), subjects);
    }

    [Fact]
    public void An_item_that_cannot_be_written_is_reported_and_the_others_are_kept()
    {
        var path = _dir.File("failures.pst");
        PstExportResult result;
        using (var session = Pst.Create(path))
        {
            session.AddMessage("Inbox", StoreWriterTests.Mail("Good", read: true), "IPF.Note");
            var broken = StoreWriterTests.Mail("Broken", read: true);
            broken.Attachments.Add(AttachmentItem.FromStream("gone.bin", () => throw new IOException("The source is gone."), 10));
            session.AddMessage("Inbox", broken, "IPF.Note");
            session.AddMessage("Inbox", StoreWriterTests.Mail("Also good", read: true), "IPF.Note");
            result = session.Complete();
        }

        var failure = Assert.Single(result.Failures);
        Assert.Equal("Broken", failure.Subject);
        Assert.Equal(["Also good", "Good"], XstSnapshot.Read(path).SubjectsIn("Inbox"));
    }

    [Fact]
    public void An_item_that_cannot_be_written_comes_back_with_its_tag()
    {
        var path = _dir.File("tagged.pst");
        PstExportResult result;
        using (var session = Pst.Create(path))
        {
            var good = StoreWriterTests.Mail("Good", read: true);
            good.Tag = "id-1";
            session.AddMessage("Inbox", good, "IPF.Note");
            var broken = StoreWriterTests.Mail("Broken", read: true);
            broken.Tag = "id-2";
            broken.Attachments.Add(AttachmentItem.FromStream("gone.bin", () => throw new IOException("The source is gone."), 10));
            session.AddMessage("Inbox", broken, "IPF.Note");
            // Without a tag, a failure has none
            var untagged = StoreWriterTests.Mail("Untagged", read: true);
            untagged.Attachments.Add(AttachmentItem.FromStream("gone.bin", () => throw new IOException("The source is gone."), 10));
            session.AddMessage("Inbox", untagged, "IPF.Note");
            result = session.Complete();
        }

        Assert.Equal([("Broken", (object?)"id-2"), ("Untagged", null)], result.Failures.Select(f => (f.Subject, f.Tag)));
        Assert.Equal(["Good"], XstSnapshot.Read(path).SubjectsIn("Inbox"));
    }

    [Fact]
    public void A_streamed_attachment_without_content_takes_no_block()
    {
        var path = _dir.File("empty-attachment.pst");
        using (var session = Pst.Create(path))
        {
            var mail = StoreWriterTests.Mail("Empty file", read: true);
            mail.Attachments.Add(AttachmentItem.FromStream("empty.txt", () => new MemoryStream(), 0));
            mail.Attachments.Add(AttachmentItem.FromStream("one.txt", () => new MemoryStream([42]), 1));
            session.AddMessage("Inbox", mail, "IPF.Note");
            Assert.Empty(session.Complete().Failures);
        }

        using var pst = PstFile.Open(path);
        Assert.DoesNotContain(pst.Nodes.EnumerateBlocks(), b => b.Size == 0);
        var inbox = pst.Store.IpmSubtree!.GetFolders().Single(f => f.Name == "Inbox");
        var attachments = inbox.EnumerateMessages().Single().Open().GetAttachments();
        Assert.Equal(["empty.txt", "one.txt"], attachments.Select(a => a.FileName));
        Assert.Empty(attachments[0].GetContent());
        Assert.Equal([42], attachments[1].GetContent());
        Assert.Equal(OutlookPst.Inspection.PstReportVerdict.Consistent, pst.CreateReport().Verdict);
        Assert.Equal(2, XstSnapshot.Read(path).In("Inbox").Single().Attachments.Count);
    }

    [Fact]
    public void An_item_nested_deeper_than_the_writer_goes_is_reported_and_the_others_are_kept()
    {
        var path = _dir.File("nested.pst");
        PstExportResult result;
        using (var session = Pst.Create(path))
        {
            session.AddMessage("Inbox", StoreWriterTests.Nested(5000), "IPF.Note");
            session.AddMessage("Inbox", StoreWriterTests.Nested(Foundation.PstConstants.MaxAttachedMessageDepth), "IPF.Note");
            result = session.Complete();
        }

        var failure = Assert.Single(result.Failures);
        Assert.IsType<NotSupportedException>(failure.Error);

        using var pst = PstFile.Open(path);
        var top = pst.Store.RootFolder.GetFolders().Single(f => f.Name == "Top of Personal Folders");
        var summary = Assert.Single(top.GetFolders().Single(f => f.Name == "Inbox").EnumerateMessages());
        int depth = 0;
        for (var current = summary.Open(); current.GetAttachments().Count > 0; depth++)
        {
            Assert.Equal($"Level {depth}", current.Subject);
            current = Assert.Single(current.GetAttachments()).OpenMessage();
        }

        Assert.Equal(Foundation.PstConstants.MaxAttachedMessageDepth, depth);
    }

    [Fact]
    public void A_next_part_that_cannot_be_opened_stops_the_export_and_says_why()
    {
        var path = _dir.File("split.pst");
        Directory.CreateDirectory(_dir.File("split-002.pst")); // in the way of the second part
        var payload = new byte[300_000];
        var session = Pst.CreateSplit(path, maxBytesPerFile: 1_000_000);
        try
        {
            // Adding stops with the failure too, sooner or later: the writer runs behind the queue.
            try
            {
                for (int i = 0; i < 12; i++)
                {
                    var mail = StoreWriterTests.Mail($"Mail {i:D2}", read: true);
                    mail.Attachments.Add(new AttachmentItem { FileName = "data.bin", Content = payload });
                    session.AddMessage("Inbox", mail, "IPF.Note");
                }
            }
            catch (InvalidOperationException)
            {
            }

            // What stopped the export, as it was thrown; not an ObjectDisposedException from a file that was closed twice.
            var failure = Record.Exception(() => session.Complete());
            Assert.True(failure is IOException or UnauthorizedAccessException, failure?.ToString());
        }
        finally
        {
            session.Dispose();
        }

        // The first part was finished before the second was tried, and opens on its own.
        Assert.NotEmpty(XstSnapshot.Read(path).SubjectsIn("Inbox"));
    }

    [Fact]
    public void A_checkpoint_seals_a_part_that_opens_on_its_own()
    {
        var path = _dir.File("resumable.pst");
        using var session = PstExportSession.CreateResumable(path);
        session.AddMessage("Inbox", StoreWriterTests.Mail("Before the checkpoint", read: true), "IPF.Note");

        var sealedPart = session.Checkpoint();

        Assert.NotNull(sealedPart);
        Assert.Equal(["Before the checkpoint"], XstSnapshot.Read(sealedPart.Name).SubjectsIn("Inbox"));
        Assert.Null(session.Checkpoint());
        session.AddMessage("Inbox", StoreWriterTests.Mail("After the checkpoint", read: true), "IPF.Note");
        var result = session.Complete();
        Assert.Equal(2, result.Parts.Count);
        Assert.Equal(["After the checkpoint"], XstSnapshot.Read(result.Parts[1].Name).SubjectsIn("Inbox"));
    }

    [Fact]
    public void An_export_that_is_not_completed_leaves_no_file_behind()
    {
        // given up
        var abandoned = _dir.File("abandoned.pst");
        using (var session = Pst.Create(abandoned))
            session.AddMessage("Inbox", StoreWriterTests.Mail("Never finished", read: true), "IPF.Note");
        Assert.False(File.Exists(abandoned));

        // stopped by an item, when told to stop on the first
        var failed = _dir.File("failed.pst");
        using (var session = Pst.Create(failed))
        {
            session.StopOnItemError = true;
            var broken = StoreWriterTests.Mail("Broken", read: true);
            broken.Attachments.Add(AttachmentItem.FromStream("gone.bin", () => throw new IOException("The source is gone."), 10));
            session.AddMessage("Inbox", broken, "IPF.Note");
            Assert.ThrowsAny<Exception>(() => session.Complete());
        }
        Assert.False(File.Exists(failed));

        // The parts finished before stay: only the one being written is removed.
        var parts = _dir.File("parts.pst");
        PstPart? first;
        using (var session = PstExportSession.CreateResumable(parts))
        {
            session.AddMessage("Inbox", StoreWriterTests.Mail("Kept", read: true), "IPF.Note");
            first = session.Checkpoint();
            session.AddMessage("Inbox", StoreWriterTests.Mail("Lost", read: true), "IPF.Note");
        }
        Assert.Equal(["Kept"], XstSnapshot.Read(first!.Name).SubjectsIn("Inbox"));
        // Besides the part, what a resumable export needs to be taken up again: the list of the parts it finished.
        Assert.Equal([Path.GetFileName(first.Name), "parts.pst.resume"], Directory.GetFiles(_dir.Path, "parts*").Select(Path.GetFileName).Order());
        using (var session = PstExportSession.Resume(parts))
        {
            session.AddMessage("Inbox", StoreWriterTests.Mail("Lost", read: true), "IPF.Note");
            Assert.Equal(["parts-002.pst"], session.Complete().Parts.Select(p => Path.GetFileName(p.Name)));
        }
        Assert.Equal(["parts-002.pst", "parts.pst"], Directory.GetFiles(_dir.Path, "parts*").Select(Path.GetFileName).Order());
    }

    [Fact]
    public async Task Resuming_takes_only_the_parts_of_its_own_export_not_those_an_earlier_one_left_there()
    {
        var path = _dir.File("exp.pst");
        // An earlier export to the same place, zipped, in three parts.
        using (var old = PstExportSession.CreateResumable(path, options: Compressed))
        {
            for (int i = 0; i < 3; i++)
            {
                old.AddMessage("Inbox", StoreWriterTests.Mail($"OLD {i}", read: true), "IPF.Note");
                if (i < 2) old.Checkpoint();
            }
            Assert.Equal(3, old.Complete().Parts.Count);
        }
        Assert.Equal(["exp-002.pst.zip", "exp-003.pst.zip", "exp.pst.zip"], Files("exp*"));

        // A new export there finishes its first part and stops in its second.
        using (var stopped = PstExportSession.CreateResumable(path, options: Compressed))
        {
            stopped.SetSpecialFolder("Inbox", SpecialFolder.Inbox);
            stopped.AddMessage("Inbox", StoreWriterTests.Mail("NEW 0", read: true), "IPF.Note");
            await stopped.Checkpoint()!.WhenReady;
            stopped.AddMessage("Inbox", StoreWriterTests.Mail("NEW 1", read: true), "IPF.Note");
        }

        // Taken up again, it goes on with its second part: the second and third of the earlier export are not its own.
        PstExportResult result;
        using (var resumed = PstExportSession.Resume(path, options: Compressed))
        {
            resumed.AddMessage("Inbox", StoreWriterTests.Mail("NEW 1", read: true), "IPF.Note"); // replayed
            result = resumed.Complete();
        }
        var part = Assert.Single(result.Parts);
        Assert.Equal("exp-002.pst.zip", Path.GetFileName(part.Name));
        // Both parts have the Inbox in its role: the resumed run took it over from the one it continues.
        Assert.Equal(["NEW 1"], SubjectsInInboxOfZippedPart(part.Name));
        Assert.Equal(["NEW 0"], SubjectsInInboxOfZippedPart(_dir.File("exp.pst.zip")));
        // Nothing of the run is left once it is complete.
        Assert.False(File.Exists(path + ".resume"));
    }

    [Fact]
    public void Without_its_list_of_parts_a_part_still_being_written_beside_an_older_archive_is_not_finished()
    {
        var path = _dir.File("scan.pst");
        using (var old = PstExportSession.CreateResumable(path, options: Compressed))
        {
            old.AddMessage("Inbox", StoreWriterTests.Mail("OLD 0", read: true), "IPF.Note");
            old.Checkpoint();
            old.AddMessage("Inbox", StoreWriterTests.Mail("OLD 1", read: true), "IPF.Note");
            old.Complete();
        }
        // What a crash leaves of a second part being written: a file without the header of a PST.
        File.WriteAllBytes(_dir.File("scan-002.pst"), new byte[4096]);

        using var resumed = PstExportSession.Resume(path);
        resumed.AddMessage("Inbox", StoreWriterTests.Mail("NEW", read: true), "IPF.Note");
        Assert.Equal(["scan-002.pst"], resumed.Complete().Parts.Select(p => Path.GetFileName(p.Name)));
    }

    [Fact]
    public void A_resumed_export_that_is_given_up_at_once_can_be_resumed_with_the_roles_of_its_folders()
    {
        var path = _dir.File("roles.pst");
        using (var session = PstExportSession.CreateResumable(path))
        {
            session.SetSpecialFolder("Eingang", SpecialFolder.Inbox);
            session.AddMessage("Eingang", StoreWriterTests.Mail("First", read: true), "IPF.Note");
            Assert.NotNull(session.Checkpoint());
        }
        // Whether the writer comes to its first work before the session is closed is chance, so more than once.
        for (int i = 0; i < 20; i++) PstExportSession.Resume(path).Dispose();

        using var resumed = PstExportSession.Resume(path);
        resumed.AddMessage("Eingang", StoreWriterTests.Mail("Second", read: true), "IPF.Note");
        using var pst = PstFile.Open(Assert.Single(resumed.Complete().Parts).Name);
        Assert.Equal("Eingang", pst.Store.GetSpecialFolder(SpecialFolder.Inbox)?.Name);
    }

    private IEnumerable<string> Files(string pattern) => Directory.GetFiles(_dir.Path, pattern).Select(Path.GetFileName).Order()!;

    private string?[] SubjectsInInboxOfZippedPart(string zip)
    {
        var extracted = _dir.File(Guid.NewGuid().ToString("N") + ".pst");
        using (var archive = ZipFile.OpenRead(zip))
            Assert.Single(archive.Entries).ExtractToFile(extracted);
        using var pst = PstFile.Open(extracted);
        return pst.Store.GetSpecialFolder(SpecialFolder.Inbox)!.EnumerateMessages().Select(m => m.Subject).ToArray();
    }

    [Fact]
    public void A_part_nothing_was_added_to_after_a_checkpoint_is_not_written()
    {
        var path = _dir.File("sealed.pst");
        var reports = new List<ExportProgress>();
        PstExportResult result;
        using (var session = PstExportSession.CreateResumable(path, options: new PstExportOptions { Progress = new Reports(reports) }))
        {
            session.SetSpecialFolder("Inbox", SpecialFolder.Inbox);
            session.AddMessage("Inbox", StoreWriterTests.Mail("Before the checkpoint", read: true), "IPF.Note");
            Assert.NotNull(session.Checkpoint());
            result = session.Complete();
        }

        var part = Assert.Single(result.Parts);
        Assert.Equal([Path.GetFileName(part.Name)], Directory.GetFiles(_dir.Path, "sealed*").Select(Path.GetFileName));
        Assert.Equal(["Before the checkpoint"], XstSnapshot.Read(part.Name).SubjectsIn("Inbox"));
        Assert.Equal(1, reports[^1].PartNumber);
        Assert.True(reports[^1].IsCompleted);
        Assert.Equal(new FileInfo(part.Name).Length, reports[^1].BytesWritten);

        // Taken up again and nothing added: no part of this run.
        using (var session = PstExportSession.Resume(path))
            Assert.Empty(session.Complete().Parts);
        Assert.Single(Directory.GetFiles(_dir.Path, "sealed*"));

        // A folder asked for by name is something: the part that holds it is written.
        using (var session = PstExportSession.Resume(path))
        {
            session.EnsureFolder("Projects");
            var second = Assert.Single(session.Complete().Parts);
            Assert.Empty(XstSnapshot.Read(second.Name).In("Projects"));
        }
        Assert.Equal(2, Directory.GetFiles(_dir.Path, "sealed*").Length);

        // The first part is always written: an export of nothing is an empty PST.
        var empty = _dir.File("empty.pst");
        using (var session = PstExportSession.CreateResumable(empty))
            Assert.Single(session.Complete().Parts);
        Assert.True(File.Exists(empty));
    }

    private sealed class Reports(List<ExportProgress> reports) : IProgress<ExportProgress>
    {
        public void Report(ExportProgress value) { lock (reports) reports.Add(value); }
    }

    [Fact]
    public async Task Giving_an_export_up_does_not_write_what_is_still_queued()
    {
        var path = _dir.File("given-up.pst");
        using var started = new ManualResetEventSlim();
        using var release = new ManualResetEventSlim();
        int opened = 0;
        var session = Pst.Create(path);

        // The writer is held at the first item, so the others stay in the queue.
        var first = StoreWriterTests.Mail("Held", read: true);
        first.Attachments.Add(AttachmentItem.FromStream("slow.bin", () => { started.Set(); release.Wait(); return new MemoryStream(new byte[10]); }, 10));
        session.AddMessage("Inbox", first, "IPF.Note");
        Assert.True(started.Wait(TimeSpan.FromSeconds(30), TestContext.Current.CancellationToken));
        for (int i = 0; i < 20; i++)
        {
            var queued = StoreWriterTests.Mail("Queued " + i, read: true);
            queued.Attachments.Add(AttachmentItem.FromStream("file.bin", () => { Interlocked.Increment(ref opened); return new MemoryStream(new byte[10]); }, 10));
            session.AddMessage("Inbox", queued, "IPF.Note");
        }

        var disposing = Task.Run(session.Dispose, TestContext.Current.CancellationToken);
        // Once nothing can be added, the session has taken what was queued.
        while (true)
        {
            try { session.AddMessage("Inbox", StoreWriterTests.Mail("Probe", read: true), "IPF.Note"); }
            catch (InvalidOperationException) { break; }
            await Task.Delay(10, TestContext.Current.CancellationToken);
        }
        release.Set();
        await disposing;

        Assert.Equal(0, Volatile.Read(ref opened));
        Assert.False(File.Exists(path));
    }

    [Fact]
    public void An_output_whose_last_flush_fails_is_closed_all_the_same()
    {
        var stream = new FlushFails(_dir.File("flush.bin")) { Fail = true };
        var output = new PstOutputStream(stream);

        Assert.Throws<IOException>(output.Dispose);
        Assert.True(stream.Closed);
        output.Dispose(); // once is enough
    }

    [Fact]
    public void Giving_an_export_up_on_a_full_disk_removes_its_part_and_closes_the_file()
    {
        var path = _dir.File("full-disk.pst");
        FlushFails? stream = null;
        var session = PstExportSession.CreateOver(_ => new PstOutputStream(stream = new FlushFails(path)), _ => path);
        session.AddMessage("Inbox", StoreWriterTests.Mail("Written before the disk is full", read: true), "IPF.Note");

        stream!.Fail = true;
        session.Dispose(); // what was written is no PST and is removed: that its last bytes could not go out does not matter

        Assert.True(stream.Closed);
        Assert.False(File.Exists(path));
    }

    [Fact]
    public async Task Giving_an_export_up_asynchronously_does_not_hold_the_caller_while_the_writer_finishes_its_item()
    {
        var path = _dir.File("slow-disk.pst");
        SlowDisk? stream = null;
        var session = PstExportSession.CreateOver(_ => new PstOutputStream(stream = new SlowDisk(path)), _ => path);
        stream!.Writing.Reset();
        stream.Hold();
        var mail = StoreWriterTests.Mail("Large", read: true);
        mail.Attachments.Add(new AttachmentItem { FileName = "data.bin", Content = SampleStores.Bytes(4_000_000, seed: 1) });
        session.AddMessage("Inbox", mail, "IPF.Note");
        session.AddMessage("Inbox", StoreWriterTests.Mail("Never written", read: true), "IPF.Note");
        Assert.True(stream.Writing.Wait(TimeSpan.FromSeconds(30), TestContext.Current.CancellationToken)); // the writer waits for the disk

        // Were the caller held until the writer is done, the disk lets go after a while, and the task is then done.
        using (new Timer(_ => stream.Release(), null, TimeSpan.FromSeconds(5), Timeout.InfiniteTimeSpan))
        {
            var disposing = session.DisposeAsync();
            Assert.False(disposing.IsCompleted);
            stream.Release();
            await disposing;
        }

        Assert.True(stream.Closed);
        Assert.False(File.Exists(path));
        await session.DisposeAsync(); // given up once: nothing more to do
        session.Dispose();
    }

    [Fact]
    public async Task A_session_disposed_asynchronously_after_it_is_completed_leaves_the_file_as_completed()
    {
        var path = _dir.File("await-using.pst");
        await using (var session = PstExportSession.Create(path))
        {
            await session.AddMessageAsync("Inbox", StoreWriterTests.Mail("Kept", read: true), cancellationToken: TestContext.Current.CancellationToken);
            await session.CompleteAsync(TestContext.Current.CancellationToken);
        }

        using var pst = PstFile.Open(path);
        Assert.Equal(["Kept"], pst.Store.IpmSubtree!.GetFolders().Single(f => f.Name == "Inbox").EnumerateMessages().Select(m => m.Subject));
    }

    // A file that keeps the writer waiting while it is held, as a slow or stalled disk.
    private sealed class SlowDisk(string path) : FileStream(path, FileMode.Create, FileAccess.ReadWrite)
    {
        private readonly ManualResetEventSlim _go = new(initialState: true);
        public readonly ManualResetEventSlim Writing = new();
        public volatile bool Closed;

        public void Hold() => _go.Reset();

        public void Release() => _go.Set();

        public override void Write(byte[] buffer, int offset, int count)
        {
            Writing.Set();
            _go.Wait();
            base.Write(buffer, offset, count);
        }

        public override void Write(ReadOnlySpan<byte> buffer)
        {
            Writing.Set();
            _go.Wait();
            base.Write(buffer);
        }

        protected override void Dispose(bool disposing)
        {
            Closed = true;
            base.Dispose(disposing);
        }
    }

    // A file whose flush fails from a point on, as one on a full disk.
    private sealed class FlushFails(string path) : FileStream(path, FileMode.Create, FileAccess.ReadWrite)
    {
        public volatile bool Fail;
        public bool Closed;

        public override void Flush() => Flush(flushToDisk: false);

        public override void Flush(bool flushToDisk)
        {
            if (Fail) throw new IOException("There is not enough space on the disk.");
            base.Flush(flushToDisk);
        }

        protected override void Dispose(bool disposing)
        {
            Closed = true;
            base.Dispose(disposing);
        }
    }

    [Fact]
    public async Task What_stops_an_export_is_thrown_as_it_was_by_the_calls_that_wait_and_as_the_cause_by_the_calls_that_add()
    {
        var path = _dir.File("stopped.pst");
        var (session, unreadable) = Stopped(path);
        try
        {
            Assert.Same(unreadable, Assert.Throws<IOException>(() => session.Checkpoint()));
            Assert.Same(unreadable, await Assert.ThrowsAsync<IOException>(() => session.CheckpointAsync(TestContext.Current.CancellationToken)));
            Assert.Same(unreadable, Assert.Throws<InvalidOperationException>(() => session.EnsureFolder("Other")).InnerException);
            Assert.Same(unreadable, (await Assert.ThrowsAsync<InvalidOperationException>(() =>
                session.AddMessageAsync("Inbox", StoreWriterTests.Mail("Late", read: true), cancellationToken: TestContext.Current.CancellationToken))).InnerException);
            Assert.Same(unreadable, Assert.Throws<IOException>(() => session.Complete()));
        }
        finally
        {
            session.Dispose();
        }
        Assert.False(File.Exists(path));

        var asyncPath = _dir.File("stopped-async.pst");
        (session, unreadable) = Stopped(asyncPath);
        await using (session)
            Assert.Same(unreadable, await Assert.ThrowsAsync<IOException>(() => session.CompleteAsync(TestContext.Current.CancellationToken)));
        Assert.False(File.Exists(asyncPath));
    }

    // A split export stopped by an item it cannot write, once adding says so.
    private static (PstExportSession Session, IOException Cause) Stopped(string path)
    {
        var cause = new IOException("The source of the attachment cannot be read.");
        var session = Pst.CreateSplit(path, maxBytesPerFile: 10_000_000);
        session.StopOnItemError = true;
        var mail = StoreWriterTests.Mail("Unreadable", read: true);
        mail.Attachments.Add(AttachmentItem.FromStream("file.bin", () => throw cause, 10));
        session.AddMessage("Inbox", mail, "IPF.Note");

        // The writer runs behind the queue: adding goes on until it has stopped.
        InvalidOperationException? refused = null;
        Assert.True(SpinWait.SpinUntil(() =>
        {
            try { session.AddMessage("Inbox", StoreWriterTests.Mail("Probe", read: true), "IPF.Note"); }
            catch (InvalidOperationException ex) { refused = ex; }
            return refused != null;
        }, TimeSpan.FromSeconds(30)));
        Assert.Same(cause, refused!.InnerException);
        return (session, cause);
    }

    [Fact]
    public async Task A_part_that_cannot_be_compressed_fails_Complete_and_CompleteAsync_alike()
    {
        foreach (bool async in new[] { false, true })
        {
            var path = _dir.File($"zipped-{async}.pst");
            Directory.CreateDirectory(path + ".zip"); // in the way of the archive, so moving the temp onto it fails
            var session = Pst.CreateSplit(path, maxBytesPerFile: 1_000_000, Compressed);
            session.AddMessage("Inbox", StoreWriterTests.Mail("One", read: true), "IPF.Note");
            Exception? failure = async
                ? await Record.ExceptionAsync(() => session.CompleteAsync(TestContext.Current.CancellationToken))
                : Record.Exception(() => session.Complete());
            session.Dispose();

            // The first failure, not an AggregateException around it; the part is still there, not compressed.
            Assert.True(failure is IOException or UnauthorizedAccessException, failure?.ToString());
            Assert.True(File.Exists(path));
        }
    }

    [Fact]
    public async Task Completing_asynchronously_can_be_cancelled_while_the_queue_is_written_and_then_gives_the_export_up()
    {
        var path = _dir.File("cancelled.pst");
        using var started = new ManualResetEventSlim();
        using var release = new ManualResetEventSlim();
        int opened = 0;
        var session = PstExportSession.Create(path);
        var first = StoreWriterTests.Mail("Slow", read: true);
        first.Attachments.Add(AttachmentItem.FromStream("slow.bin", () => { started.Set(); release.Wait(); return new MemoryStream(new byte[10]); }, 10));
        session.AddMessage("Inbox", first, "IPF.Note");
        Assert.True(started.Wait(TimeSpan.FromSeconds(30), TestContext.Current.CancellationToken));
        for (int i = 0; i < 20; i++)
        {
            var queued = StoreWriterTests.Mail("Queued " + i, read: true);
            queued.Attachments.Add(AttachmentItem.FromStream("file.bin", () => { Interlocked.Increment(ref opened); return new MemoryStream(new byte[10]); }, 10));
            session.AddMessage("Inbox", queued, "IPF.Note");
        }

        using var cancel = new CancellationTokenSource();
        var completing = session.CompleteAsync(cancel.Token);
        cancel.Cancel();
        release.Set();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => completing);

        Assert.Equal(0, Volatile.Read(ref opened));
        Assert.False(File.Exists(path));
        await session.DisposeAsync();
    }

    [Fact]
    public void A_queue_without_room_is_refused_where_it_is_asked_for()
    {
        // So before anything is opened: no export, copy or change can be given such options.
        Assert.Throws<ArgumentOutOfRangeException>("value", () => new PstExportOptions { QueueCapacity = 0 });
        Assert.Throws<ArgumentOutOfRangeException>("value", () => new PstCopyOptions { QueueCapacity = 0 });
        Assert.Throws<ArgumentOutOfRangeException>("value", () => new PstUpdateOptions { QueueCapacity = -1 });

        var path = _dir.File("small-queue.pst");
        using (var session = Pst.Create(path, new PstExportOptions { QueueCapacity = 1 }))
        {
            for (int i = 0; i < 5; i++) session.AddMessage("Inbox", StoreWriterTests.Mail($"Mail {i}", read: true));
            session.Complete();
        }
        Assert.Equal(5, XstSnapshot.Read(path).In("Inbox").Count);
    }

    [Fact]
    public void An_export_to_a_stream_of_the_caller_is_not_compressed()
    {
        using var stream = new MemoryStream();
        Assert.Throws<ArgumentException>("options", () => PstExportSession.Create(stream, Compressed));
        Assert.Equal(0, stream.Length);
        Assert.True(stream.CanWrite); // it stays the caller's
    }

    [Fact]
    public void The_items_added_to_a_copy_and_to_a_changed_file_are_reported()
    {
        var path = _dir.File("mixed.pst");
        SampleStores.WriteMixed(path);
        void AddThree(PstExportSession session)
        {
            for (int i = 0; i < 3; i++) session.AddMessage("Inbox", StoreWriterTests.Mail($"Mail {i}", read: true));
            Assert.Empty(session.Complete().Failures);
        }

        var copied = new List<ExportProgress>();
        using (var source = PstFile.Open(path))
        using (var session = PstExportSession.CreateCopy(source, _dir.File("copy.pst"),
                   new PstCopyOptions { ItemProgress = new Reports(copied), ItemProgressInterval = 1, QueueCapacity = 1 }))
            AddThree(session);
        var changed = new List<ExportProgress>();
        using (var session = PstExportSession.Update(path,
                   new PstUpdateOptions { ItemProgress = new Reports(changed), ItemProgressInterval = 2 }))
            AddThree(session);

        Assert.Equal([1, 2, 3, 3], copied.Select(p => p.ItemsWritten));
        Assert.Equal([2, 3], changed.Select(p => p.ItemsWritten));
        Assert.True(copied[^1].IsCompleted && changed[^1].IsCompleted);
    }

    [Fact]
    public void A_size_limit_that_leaves_no_room_for_a_file_is_refused_before_a_file_is_opened()
    {
        // A part needs more than the bytes before the first allocation map (0x4400). A split export needs a limit;
        // for one that is resumed or can be resumed, 0 is none.
        var path = _dir.File("limit.pst");
        Assert.Throws<ArgumentOutOfRangeException>("maxBytesPerFile", () => PstExportSession.CreateSplit(path, 0));
        Assert.Throws<ArgumentOutOfRangeException>("maxBytesPerFile", () => PstExportSession.CreateSplit(path, 0x4400));
        Assert.Throws<ArgumentOutOfRangeException>("maxBytesPerFile", () => PstExportSession.CreateResumable(path, 0x4400));
        Assert.Throws<ArgumentOutOfRangeException>("maxBytesPerFile", () => PstExportSession.Resume(path, -1));
        Assert.Empty(Directory.GetFiles(_dir.Path));

        using (var session = PstExportSession.CreateResumable(path, 0))
            session.Complete();
        using (var session = PstExportSession.CreateSplit(path, 0x4401))
            session.Complete();
        Assert.True(File.Exists(path));
    }

    [Fact]
    public void A_progress_handler_that_throws_stops_nothing()
    {
        var path = _dir.File("progress.pst");
        var progress = new ThrowingProgress();
        PstExportResult result;
        using (var session = Pst.Create(path, new PstExportOptions { Progress = progress, ProgressInterval = 1 }))
        {
            for (int i = 0; i < 3; i++) session.AddMessage("Inbox", StoreWriterTests.Mail($"Mail {i}", read: true));
            result = session.Complete(); // its last report throws too
        }

        Assert.Empty(result.Failures);
        Assert.Equal(4, progress.Calls);
        Assert.Equal(["Mail 0", "Mail 1", "Mail 2"], XstSnapshot.Read(path).SubjectsIn("Inbox").Order());
    }

    private sealed class ThrowingProgress : IProgress<ExportProgress>
    {
        public int Calls;

        public void Report(ExportProgress value)
        {
            Interlocked.Increment(ref Calls);
            throw new InvalidOperationException("The progress bar is gone.");
        }
    }

    [Fact]
    public async Task An_item_that_is_null_is_refused_as_an_argument()
    {
        using var session = Pst.Create(_dir.File("null.pst"));
        Assert.Throws<ArgumentNullException>("item", () => session.Add("Contacts", null!));
        Assert.Throws<ArgumentNullException>("item", () => session.AddMessage("Inbox", null!));
        Assert.Throws<ArgumentNullException>("item", () => { _ = session.AddAsync("Contacts", null!, TestContext.Current.CancellationToken); });
        Assert.Throws<ArgumentNullException>("item", () => { _ = session.AddMessageAsync("Inbox", null!, cancellationToken: TestContext.Current.CancellationToken); });
        Assert.Throws<ArgumentNullException>("item", () => new FolderItem { Name = "Contacts" }.Add(null!));
        Assert.Empty((await session.CompleteAsync(TestContext.Current.CancellationToken)).Failures);
    }

    [Fact]
    public void Nothing_can_be_added_after_completing()
    {
        using var session = Pst.Create(_dir.File("completed.pst"));
        session.Complete();

        Assert.Throws<InvalidOperationException>(() => session.AddMessage("Inbox", StoreWriterTests.Mail("Late", read: true)));
    }

    [Fact]
    public void A_resumable_manifest_does_not_follow_a_symbolic_link_planted_at_its_temp_name()
    {
        if (OperatingSystem.IsWindows()) return; // creating a symbolic link needs privilege on Windows
        string victim = _dir.File("victim.txt");
        const string secret = "PRE-EXISTING DATA THE CALLER OWNS";
        File.WriteAllText(victim, secret);
        byte[] before = File.ReadAllBytes(victim);

        string outPath = _dir.File("export.pst");
        File.CreateSymbolicLink(outPath + ".resume.tmp", victim); // the old, predictable temp name

        using (var session = PstExportSession.CreateResumable(outPath))
        {
            // The manifest is written at construction — to its own file, not through the planted link.
            Assert.True(File.Exists(outPath + ".resume"));
            Assert.StartsWith("OutlookPst resumable export", File.ReadLines(outPath + ".resume").First());
            session.Complete();
        }

        // The victim behind the link is byte-for-byte unchanged.
        Assert.Equal(before, File.ReadAllBytes(victim));
        Assert.Equal(secret, File.ReadAllText(victim));
    }

    [Fact]
    public void A_split_part_does_not_follow_a_symbolic_link_planted_at_its_name()
    {
        if (OperatingSystem.IsWindows()) return;
        string victim = _dir.File("victim.bin");
        byte[] before = Enumerable.Repeat((byte)0xAB, 8192).ToArray();
        File.WriteAllBytes(victim, before);

        string path = _dir.File("split.pst");
        File.CreateSymbolicLink(_dir.File("split-002.pst"), victim); // part 2's predictable name

        var payload = new byte[300_000];
        var session = Pst.CreateSplit(path, maxBytesPerFile: 1_000_000);
        try
        {
            try
            {
                for (int i = 0; i < 12; i++)
                {
                    var mail = StoreWriterTests.Mail($"Mail {i:D2}", read: true);
                    mail.Attachments.Add(new AttachmentItem { FileName = "data.bin", Content = payload });
                    session.AddMessage("Inbox", mail, "IPF.Note");
                }
            }
            catch (InvalidOperationException)
            {
            }

            // The export stops and says why, as when any next part cannot be opened; it does not write the part.
            var failure = Record.Exception(() => session.Complete());
            Assert.True(failure is IOException or UnauthorizedAccessException, failure?.ToString());
        }
        finally
        {
            session.Dispose();
        }

        // The victim behind the link is byte-for-byte unchanged: the export refused the link, not wrote through it.
        Assert.Equal(before, File.ReadAllBytes(victim));
    }
}

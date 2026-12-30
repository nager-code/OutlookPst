using System.Text;
using OutlookPst.Foundation;
using OutlookPst.Ltp;
using OutlookPst.Messaging;
using OutlookPst.Ndb;
using OutlookPst.Tests.Support;

namespace OutlookPst.Tests;

/// <summary>A store composed in memory and written in one call, read back with an independent reader.</summary>
public sealed class StoreWriterTests : IDisposable
{
    private static readonly DateTime March = new(2026, 3, 14, 9, 15, 0, DateTimeKind.Utc);
    private readonly TempDirectory _dir = new();

    public void Dispose() => _dir.Dispose();

    [Fact]
    public void A_store_written_twice_with_the_same_IDs_is_the_same_to_the_byte()
    {
        // The test files of nager-code/pst-test-corpus are written anew to prove they are what their generator makes:
        // given its IDs, the writer has nothing of its own that changes from one run to the next.
        byte[] Write(int firstId)
        {
            int next = firstId;
            var top = new FolderItem();
            var inbox = top.AddFolder("Inbox");
            inbox.SpecialFolder = SpecialFolder.Inbox;
            var mail = Mail("With an attached mail", read: false);
            mail.Attachments.Add(new AttachmentItem { FileName = "a.txt", Content = "a"u8.ToArray() });
            mail.Attachments.Add(new AttachmentItem { FileName = "Inner", EmbeddedMessage = Mail("Inner", read: true) });
            inbox.AddMessage(mail);
            // An appointment, like a contact, is created now unless it is told otherwise.
            var review = new AppointmentItem { Subject = "Review", StartUtc = SampleStores.March, EndUtc = SampleStores.March.AddHours(1) }.ToMessageItem();
            review.SubmitTimeUtc = review.CreationTimeUtc = review.LastModificationTimeUtc = SampleStores.March;
            top.AddFolder("Calendar").AddMessage(review);
            var file = new MemoryStream();
            using (var output = new PstOutputStream(file))
            using (var store = StoreWriter.Create(output, new StoreSettings { NewGuid = () => new Guid(next++, 0, 0, new byte[8]) }))
            {
                store.AddContents(store.Folders.Top, top);
                store.Complete();
            }
            return file.ToArray();
        }

        Assert.Equal(Write(1), Write(1));
        Assert.NotEqual(Write(1), Write(2));
    }

    [Fact]
    public void Rows_that_cannot_be_moved_to_a_temporary_file_stay_in_memory_and_reach_the_file()
    {
        var path = _dir.File("no-spool.pst");
        using (var file = new FileStream(path, FileMode.Create, FileAccess.ReadWrite))
        using (var output = new PstOutputStream(file))
        using (var store = StoreWriter.Create(output, new StoreSettings { MaxRowsInMemory = 3, SpoolDirectory = _dir.File("no-such-directory") }))
        {
            var inbox = store.Folders.GetOrCreate("Inbox", "IPF.Note");
            for (int i = 0; i < 8; i++) store.AddMessage(inbox, Mail($"Mail {i}", read: false));

            // A message that fails after its node is written is not counted either.
            var undated = Mail("Before any file time", read: false);
            undated.DeliveryTimeUtc = new DateTime(1500, 1, 1, 0, 0, 0, DateTimeKind.Utc);
            Assert.ThrowsAny<ArgumentException>(() => store.AddMessage(inbox, undated));
            Assert.False(store.IsDamaged);
            store.Complete();
        }

        using var pst = PstFile.Open(path);
        var folder = pst.Store.RootFolder.GetFolders().Single(f => f.Name == "Top of Personal Folders").GetFolders().Single(f => f.Name == "Inbox");
        Assert.Equal(8, folder.ContentCount);
        Assert.Equal(8, folder.UnreadCount);
        Assert.Equal(Enumerable.Range(0, 8).Select(i => $"Mail {i}"), folder.EnumerateMessages().Select(m => m.Open().Subject));
        Assert.Empty(StoreConsistency.Problems(pst));
    }

    [Fact]
    public void The_temporary_file_of_the_rows_has_no_name_and_is_for_its_owner_alone()
    {
        if (OperatingSystem.IsWindows()) return; // there the directory for temporary files is the user's own

        var spool = _dir.File("spool");
        Directory.CreateDirectory(spool);
        var path = _dir.File("mode.pst");
        using (var file = new FileStream(path, FileMode.Create, FileAccess.ReadWrite))
        using (var output = new PstOutputStream(file))
        using (var store = StoreWriter.Create(output, new StoreSettings { MaxRowsInMemory = 1, SpoolDirectory = spool }))
        {
            var inbox = store.Folders.GetOrCreate("Inbox", "IPF.Note");
            for (int i = 0; i < 5; i++) store.AddMessage(inbox, Mail($"Quarterly results {i}: confidential", read: true));

            // The rows are in the file, and the file is in no directory: a process that is killed or ends without
            // closing it leaves nothing behind.
            Assert.Empty(Directory.GetFiles(spool));
            if (OperatingSystem.IsLinux())
            {
                var open = Directory.GetFiles("/proc/self/fd")
                    .Select(fd => (Fd: fd, Target: new FileInfo(fd).LinkTarget))
                    .Where(f => f.Target != null && f.Target.StartsWith(spool + "/outlookpst-rows-", StringComparison.Ordinal))
                    .ToList();
                var rows = Assert.Single(open);
                Assert.EndsWith("(deleted)", rows.Target, StringComparison.Ordinal);
                Assert.Equal(UnixFileMode.UserRead | UnixFileMode.UserWrite, File.GetUnixFileMode(rows.Fd));
            }
            store.Complete();
        }

        using var pst = PstFile.Open(path);
        var folder = pst.Store.RootFolder.GetFolders().Single(f => f.Name == "Top of Personal Folders").GetFolders().Single(f => f.Name == "Inbox");
        Assert.Equal(Enumerable.Range(0, 5).Select(i => $"Quarterly results {i}: confidential"), folder.EnumerateMessages().Select(m => m.Subject));
    }

    [Fact]
    public void An_export_makes_the_temporary_file_of_the_rows_in_the_directory_it_is_given()
    {
        var spool = _dir.File("spool");
        Directory.CreateDirectory(spool);
        var path = _dir.File("session-spool.pst");
        using (var session = PstExportSession.Create(path))
        {
            session.SpoolDirectory = spool;
            session.MaxRowsInMemory = 1;
            for (int i = 0; i < 5; i++) session.AddMessage("Inbox", Mail($"Mail {i}", read: true));

            if (OperatingSystem.IsLinux())
            {
                // The file has no name; the system still knows where it was made.
                Assert.True(SpinWait.SpinUntil(() => Directory.GetFiles("/proc/self/fd")
                    .Select(fd => new FileInfo(fd).LinkTarget)
                    .Any(target => target != null && target.StartsWith(spool + "/outlookpst-rows-", StringComparison.Ordinal)),
                    TimeSpan.FromSeconds(30)));
            }
            else if (OperatingSystem.IsWindows())
            {
                // There the file has its name until it is closed.
                Assert.True(SpinWait.SpinUntil(() => Directory.GetFiles(spool).Length == 1, TimeSpan.FromSeconds(30)));
            }
            session.Complete();
        }

        Assert.Empty(Directory.GetFiles(spool));
        using var pst = PstFile.Open(path);
        var inbox = pst.Store.IpmSubtree!.GetFolders().Single(f => f.Name == "Inbox");
        Assert.Equal(Enumerable.Range(0, 5).Select(i => $"Mail {i}"), inbox.EnumerateMessages().Select(m => m.Subject));
    }

    // ----- a folder with very many messages -----

    [Fact]
    public void A_table_written_row_by_row_hands_its_blocks_on_while_the_rows_come()
    {
        static TableContextBuilder Columns() => new TableContextBuilder()
            .AddColumn(PropertyTags.Subject, PropertyType.String)
            .AddColumn(PropertyTags.MessageSize, PropertyType.Integer32)
            .AddColumn(PropertyTags.MessageDeliveryTime, PropertyType.Time);
        static Dictionary<uint, byte[]> Cells(int i)
        {
            // Now and then a subject too long for the heap, and a row without a time.
            string subject = i % 997 == 5 ? new string((char)('a' + i % 26), 2500) : $"Message {i} about the report of the quarter that just ended";
            var cells = new Dictionary<uint, byte[]>
            {
                [TableContextBuilder.Tag(PropertyTags.Subject, PropertyType.String)] = Encoding.Unicode.GetBytes(subject),
                [TableContextBuilder.Tag(PropertyTags.MessageSize, PropertyType.Integer32)] = BitConverter.GetBytes(i * 3),
            };
            if (i % 5 != 0) cells[TableContextBuilder.Tag(PropertyTags.MessageDeliveryTime, PropertyType.Time)] = BitConverter.GetBytes(March.AddMinutes(i).ToFileTimeUtc());
            return cells;
        }
        static uint RowId(int i) => (uint)(0x200000 - i * 32 + 4); // not in the order of the rows

        const int rows = 20000;
        var atOnce = Columns();
        var parts = new TableParts();
        var writer = Columns().Write(parts);
        for (int i = 0; i < rows; i++)
        {
            atOnce.AddRow(RowId(i), Cells(i));
            writer.AddRow(RowId(i), Cells(i));
        }

        // Before the table is finished the writer has let go of the blocks that are full: of the heap all but the
        // first one, which names the root, and the one that keeps the fill levels of the 128 pages it is still
        // filling, and of the rows all but the block the last row is in.
        var heapBefore = parts.Heap.Keys.ToHashSet();
        int rowBlocksBefore = parts.RowBlocks.Count, largeCellsBefore = parts.LargeCells.Count;
        Nid? rowMatrix = writer.Finish();
        var expected = atOnce.Build();

        int lastBefore = heapBefore.Max();
        Assert.True(heapBefore.Count > 200, $"{heapBefore.Count} blocks of the heap were handed on before the end.");
        Assert.Equal([0, 8 + (lastBefore - 8) / 128 * 128], Enumerable.Range(0, lastBefore + 1).Where(i => !heapBefore.Contains(i)));
        // After it come the page being filled and the index of the rows, which is written at the end.
        Assert.True(expected.MainBlocks.Count - lastBefore <= 25, $"{lastBefore + 1} of {expected.MainBlocks.Count} blocks of the heap were done before the end.");
        Assert.Equal(parts.RowBlocks.Count - 1, rowBlocksBefore);
        Assert.Equal(parts.LargeCells.Count, largeCellsBefore);

        // And the table is the one that is built at once.
        Assert.Equal(expected.MainBlocks.Count, parts.Heap.Count);
        for (int i = 0; i < expected.MainBlocks.Count; i++) Assert.Equal(expected.MainBlocks[i], parts.Heap[i]);
        Assert.Equal(expected.RowMatrix!.Value.Nid, rowMatrix);
        Assert.Equal(expected.RowMatrix.Value.Rows, parts.RowBlocks.SelectMany(block => block).ToArray());
        Assert.Equal(expected.Subnodes.Select(s => s.Nid), parts.LargeCells.Select(c => c.Nid));
        Assert.Equal(expected.Subnodes.Select(s => s.Data!.Length), parts.LargeCells.Select(c => c.Data.Length));
    }

    private sealed class TableParts : TableContextWriter.ISink
    {
        public readonly SortedList<int, byte[]> Heap = new();
        public readonly List<byte[]> RowBlocks = new();
        public readonly List<(Nid Nid, byte[] Data)> LargeCells = new();
        private bool _lastRowBlock;

        public void HeapBlock(int index, byte[] block) => Heap.Add(index, block);

        public void RowBlock(byte[] rows, bool last)
        {
            Assert.False(_lastRowBlock, "A block of rows came after the last one.");
            _lastRowBlock = last;
            RowBlocks.Add(rows);
        }

        public void LargeCell(Nid nid, byte[] data) => LargeCells.Add((nid, data));
    }

    [Fact]
    public void The_index_of_the_blocks_and_nodes_is_written_page_by_page()
    {
        // Not in the order of their keys, as nodes are not added in the order of their IDs.
        var blocks = Enumerable.Range(0, 30000).Select(i => new BbtLeafEntry(new Bid((ulong)((i * 7919L % 30011 + 1) * 4)), (ulong)i * 64, 40, 2)).ToList();
        var nodes = Enumerable.Range(0, 30000).Select(i => new NbtLeafEntry(new Nid(NidType.NormalMessage, (uint)(i * 7919L % 30011 + 1)), new Bid((ulong)(i + 1) * 4), default, new Nid(NidType.NormalFolder, 5))).ToList();

        AssertWrittenPageByPage(next => BTreeOracle.Bbt(blocks, next), (next, write) => BTreeBuilder.WriteBbt(blocks.ToList(), next, write));
        AssertWrittenPageByPage(next => BTreeOracle.Nbt(nodes, next), (next, write) => BTreeBuilder.WriteNbt(nodes.ToList(), next, write));
        AssertWrittenPageByPage(next => BTreeOracle.Nbt(new List<NbtLeafEntry>(), next), (next, write) => BTreeBuilder.WriteNbt(new List<NbtLeafEntry>(), next, write));
        AssertWrittenPageByPage(next => BTreeOracle.Bbt(new List<BbtLeafEntry>(), next), (next, write) => BTreeBuilder.WriteBbt(new List<BbtLeafEntry>(), next, write));
    }

    private static void AssertWrittenPageByPage(Func<Func<Bid>, (BTreePageNode Root, List<BTreePageNode> AllPages)> atOnce, Func<Func<Bid>, Action<BTreePageNode>, BTreePageNode> pageByPage)
    {
        ulong nextId = 1;
        var tree = atOnce(() => new Bid(nextId++));
        var expected = new List<byte[]>();
        foreach (var page in tree.AllPages)
        {
            page.Ib = expected.Count * 512L;
            expected.Add(BTreePageSerializer.Serialize(page));
        }

        nextId = 1;
        int made = 0;
        var written = new List<byte[]>();
        var root = pageByPage(() => { made++; return new Bid(nextId++); }, page =>
        {
            Assert.Equal(written.Count + 1, made); // a page is written before the next one is made
            page.Ib = written.Count * 512L;
            written.Add(BTreePageSerializer.Serialize(page));
        });

        Assert.Equal(expected.Count, written.Count);
        for (int i = 0; i < expected.Count; i++) Assert.Equal(expected[i], written[i]);
        Assert.Equal(tree.Root.Bid, root.Bid);
        Assert.Equal(tree.Root.Ib, root.Ib);
        Assert.True(root.Children == null && root.BbtLeaves == null && root.NbtLeaves == null, "The root still holds the pages below it.");
    }

    [Fact]
    public void A_folder_with_very_many_messages_is_listed_whole_in_the_file_and_in_a_copy_of_it()
    {
        const int count = 20000;
        static string Subject(int i) => i == 7777 ? new string('L', 2000) : $"Mail {i:D5}";

        var path = _dir.File("many.pst");
        using (var file = new FileStream(path, FileMode.Create, FileAccess.ReadWrite))
        using (var output = new PstOutputStream(file))
        using (var store = StoreWriter.Create(output, new StoreSettings { MaxRowsInMemory = 3000 }))
        {
            var inbox = store.Folders.GetOrCreate("Inbox", "IPF.Note");
            for (int i = 0; i < count; i++) store.AddMessage(inbox, Mail(Subject(i), read: i % 4 == 0));
            store.Complete();
        }

        var copy = _dir.File("many-copy.pst");
        using (var pst = PstFile.Open(path))
        {
            var folder = Inbox(pst);
            Assert.Equal(count, folder.ContentCount);
            Assert.Equal(count - count / 4, folder.UnreadCount);
            Assert.Equal(Enumerable.Range(0, count).Select(Subject), folder.EnumerateMessages().Select(m => m.Subject));
            Assert.Equal(Subject(7777), folder.EnumerateMessages().ElementAt(7777).Open().Subject);
            Assert.Equal(Subject(count - 1), folder.EnumerateMessages().Last().Open().Subject);

            using var session = PstExportSession.CreateCopy(pst, copy);
            session.AddMessage(FolderPath.FromNames("Inbox"), Mail("One more", read: false));
            Assert.Empty(session.Complete().Failures);
        }

        using var copied = PstFile.Open(copy);
        Assert.Equal(Enumerable.Range(0, count).Select(Subject).Append("One more"), Inbox(copied).EnumerateMessages().Select(m => m.Subject));
        Assert.Equal(count + 1, Inbox(copied).ContentCount);

        static PstFolder Inbox(PstFile pst) =>
            pst.Store.RootFolder.GetFolders().Single(f => f.Name == "Top of Personal Folders").GetFolders().Single(f => f.Name == "Inbox");
    }

    /// <summary>A message with a message attached, that has a message attached, and so on.</summary>
    internal static MessageItem Nested(int levels)
    {
        var item = new MessageItem { Subject = $"Level {levels}", Body = "Innermost" };
        for (int level = levels - 1; level >= 0; level--)
        {
            var outer = new MessageItem { Subject = $"Level {level}", Body = $"Body {level}" };
            outer.Attachments.Add(new AttachmentItem { FileName = $"Level {level + 1}.msg", EmbeddedMessage = item });
            item = outer;
        }

        return item;
    }

    [Fact]
    public void Folders_and_items_of_every_kind_are_in_the_file()
    {
        var path = _dir.File("store.pst");
        Pst.Write(path, top =>
        {
            var inbox = top.AddFolder("Inbox");
            inbox.SpecialFolder = SpecialFolder.Inbox;
            inbox.AddMessage(Mail("Welcome", read: true));
            inbox.AddFolder("Projects").AddMessage(Mail("Plan 2027", read: false));
            top.AddFolder("Archive");

            var contacts = top.AddFolder("Contacts");
            contacts.ContainerClass = "IPF.Contact";
            contacts.Add(new ContactItem { DisplayName = "Erica Mustermann", GivenName = "Erica", Surname = "Mustermann", Email = "erica@example.com" });

            var calendar = top.AddFolder("Calendar");
            calendar.ContainerClass = "IPF.Appointment";
            calendar.Add(new AppointmentItem { Subject = "Review", StartUtc = March, EndUtc = March.AddHours(1) });

            var tasks = top.AddFolder("Tasks");
            tasks.ContainerClass = "IPF.Task";
            tasks.Add(new TaskItem { Subject = "Send the offer", DueUtc = March.AddDays(2) });

            var notes = top.AddFolder("Notes");
            notes.ContainerClass = "IPF.StickyNote";
            notes.Add(new NoteItem { Subject = "Call back", Body = "Call back on Monday" });
        });

        var store = XstSnapshot.Read(path);
        Assert.Equal(["Welcome"], store.SubjectsIn("Inbox"));
        Assert.Equal(["Plan 2027"], store.SubjectsIn("Inbox/Projects"));
        Assert.Empty(store.In("Archive"));
        Assert.Single(store.In("Contacts"));
        Assert.Equal(["Review"], store.SubjectsIn("Calendar"));
        Assert.Equal(["Send the offer"], store.SubjectsIn("Tasks"));
        Assert.Equal(["Call back"], store.SubjectsIn("Notes"));
    }

    [Fact]
    public void A_mail_keeps_sender_recipients_read_state_text_and_attachments()
    {
        var path = _dir.File("mail.pst");
        var pdf = Enumerable.Range(0, 100_000).Select(i => (byte)(i * 7)).ToArray();
        Pst.Write(path, top =>
        {
            var mail = Mail("Invoice März", read: false);
            mail.Body = "Dear Erica, the invoice for March is attached. Grüße";
            mail.Recipients.Add(new RecipientItem { DisplayName = "Erica", EmailAddress = "erica@example.com", RecipientType = PstRecipientType.To });
            mail.Recipients.Add(new RecipientItem { DisplayName = "Bob", EmailAddress = "bob@example.com", RecipientType = PstRecipientType.Cc });
            mail.DisplayTo = "Erica";
            mail.DisplayCc = "Bob";
            mail.Attachments.Add(new AttachmentItem { FileName = "invoice.pdf", Content = pdf, MimeType = "application/pdf" });
            top.AddFolder("Inbox").AddMessage(mail);
        });

        var mailRead = Assert.Single(XstSnapshot.Read(path).In("Inbox"));
        Assert.Equal("Invoice März", mailRead.Subject);
        Assert.Equal("Alice", mailRead.From);
        Assert.Equal("Erica", mailRead.To);
        Assert.Equal("Bob", mailRead.Cc);
        Assert.False(mailRead.IsRead);
        Assert.Contains("Grüße", mailRead.Body, StringComparison.Ordinal);
        var attachment = Assert.Single(mailRead.Attachments);
        Assert.Equal("invoice.pdf", attachment.FileName);
        Assert.Equal(pdf, attachment.Content);
    }

    [Fact]
    public void An_attached_mail_is_stored_as_a_message_of_its_own()
    {
        var path = _dir.File("embedded.pst");
        Pst.Write(path, top =>
        {
            var forwarded = Mail("Original question", read: true);
            forwarded.Body = "What is the plan?";
            var mail = Mail("Fwd: Original question", read: true);
            mail.Attachments.Add(new AttachmentItem { FileName = "Original question", EmbeddedMessage = forwarded });
            top.AddFolder("Inbox").AddMessage(mail);
        });

        var attachment = Assert.Single(Assert.Single(XstSnapshot.Read(path).In("Inbox")).Attachments);
        Assert.NotNull(attachment.Embedded);
        Assert.Equal("Original question", attachment.Embedded.Subject);
        Assert.Contains("What is the plan?", attachment.Embedded.Body, StringComparison.Ordinal);
    }

    [Fact]
    public void A_file_starts_with_the_header_of_a_unicode_pst()
    {
        var path = _dir.File("header.pst");
        Pst.Write(path, top => top.AddFolder("Inbox"));

        var header = File.ReadAllBytes(path).AsSpan(0, 16);
        Assert.Equal("!BDN"u8.ToArray(), header[..4].ToArray());
        Assert.Equal("SM"u8.ToArray(), header[8..10].ToArray());
        // wVer 23: a Unicode PST (MS-PST 2.2.2.6).
        Assert.Equal(23, BitConverter.ToUInt16(header[10..12]));
    }

    [Fact]
    public void The_header_is_written_once_what_it_names_was_flushed()
    {
        // The disk may keep writes in another order than they were made, up to a flush: a file cut short by a power
        // loss must not have a header that names B-trees it does not hold.
        var stream = new RecordingStream();
        using (var output = new PstOutputStream(stream, leaveOpen: true))
        {
            var writer = new NdbWriter(output);
            writer.AddNode(new Nid(NidType.NormalMessage, 1), writer.AddBlock([1, 2, 3, 4, 5, 6, 7, 8]), new Bid(0), Nid.RootFolder);
            writer.Finalize();
        }

        int header = stream.Log.FindLastIndex(e => e == "write at 0");
        int before = stream.Log.FindLastIndex(header - 1, e => e.StartsWith("write", StringComparison.Ordinal));
        Assert.Contains("flush", stream.Log.Skip(before + 1).Take(header - before - 1));
    }

    [Fact]
    public void An_output_that_cannot_be_flushed_is_closed_all_the_same()
    {
        var stream = new RecordingStream { FailFlush = true };
        var output = new PstOutputStream(stream);
        Assert.Throws<IOException>(output.Dispose);
        Assert.True(stream.Closed);
    }

    // Notes where each write is made and when the stream is flushed. A write of a span goes through the write of an
    // array for a type derived from MemoryStream.
    private sealed class RecordingStream : MemoryStream
    {
        public readonly List<string> Log = new();
        public bool FailFlush;
        public bool Closed;

        public override void Write(byte[] buffer, int offset, int count)
        {
            Log.Add("write at " + Position);
            base.Write(buffer, offset, count);
        }

        public override void Flush()
        {
            if (FailFlush) throw new IOException("There is no space left on the disk.");
            Log.Add("flush");
        }

        protected override void Dispose(bool disposing)
        {
            Closed = true;
            base.Dispose(disposing);
        }
    }

    internal static MessageItem Mail(string subject, bool read) => new()
    {
        Subject = subject,
        Body = subject,
        SenderName = "Alice",
        SenderEmail = "alice@example.com",
        Flags = read ? PstMessageFlags.Read : PstMessageFlags.None,
        DeliveryTimeUtc = March,
        SubmitTimeUtc = March,
        CreationTimeUtc = March,
        LastModificationTimeUtc = March,
    };

    internal static byte[] Utf8(string text) => Encoding.UTF8.GetBytes(text);
}

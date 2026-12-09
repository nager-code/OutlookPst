using OutlookPst.Foundation;
using OutlookPst.Ltp;
using OutlookPst.Messaging;
using OutlookPst.Tests.Support;

namespace OutlookPst.Tests;

/// <summary>
/// How an export keeps each part below the size a file may grow to: it starts a new part before an item that would
/// not fit once the part is completed. The files here may fill 64 regions, about 16 MB, instead of 47 GB.
/// </summary>
public sealed class PartSizeTests : IDisposable
{
    private const int Regions = 64;
    private static readonly long PartBytes = (long)Regions * PstConstants.AMapSpan;
    private readonly TempDirectory _dir = new();

    public void Dispose() => _dir.Dispose();

    [Fact]
    public void Many_small_items_roll_into_parts_that_are_all_complete()
    {
        const int count = 40_000;
        var path = _dir.File("small.pst");
        PstExportResult result;
        using (var session = PstExportSession.CreateWithAutoRoll(path, long.MaxValue / 4, regionLimit: Regions))
        {
            for (int i = 0; i < count; i++)
                session.AddMessage("Inbox", StoreWriterTests.Mail($"Mail {i:D5}", read: true), "IPF.Note");
            result = session.Complete();
        }

        // Before, the rows of the contents table took the part past the limit when it was completed: the part
        // failed, and was deleted.
        Assert.Empty(result.Failures);
        Assert.True(result.Parts.Count > 1, $"Expected several parts, got {result.Parts.Count}");
        var subjects = new List<string?>();
        foreach (var part in result.Parts)
        {
            long length = new FileInfo(part.Name).Length;
            Assert.True(length <= PartBytes, $"{part.Name} has {length:N0} bytes, more than {PartBytes:N0}");
            // Not much is given away to be safe.
            if (part != result.Parts[^1])
                Assert.True(length >= PartBytes * 4 / 5, $"{part.Name} has only {length:N0} bytes of {PartBytes:N0}");
            using var pst = PstFile.Open(part.Name);
            Assert.Empty(NdbProblems(pst));
            subjects.AddRange(Inbox(pst).EnumerateMessages().Select(m => m.Subject));
        }
        Assert.Equal(Enumerable.Range(0, count).Select(i => $"Mail {i:D5}"), subjects.Order());
    }

    [Fact]
    public void An_item_that_would_not_fit_starts_a_new_part_instead_of_failing()
    {
        var path = _dir.File("large.pst");
        PstExportResult result;
        using (var session = PstExportSession.CreateWithAutoRoll(path, long.MaxValue / 4, regionLimit: Regions))
        {
            // The first part is far from full after the first, but the second does not fit in it any more.
            session.AddMessage("Inbox", WithAttachment("First", 9_000_000), "IPF.Note");
            session.AddMessage("Inbox", WithAttachment("Second", 9_000_000), "IPF.Note");
            result = session.Complete();
        }

        Assert.Empty(result.Failures);
        Assert.Equal(2, result.Parts.Count);
        Assert.Equal(["First"], XstSnapshot.Read(result.Parts[0].Name).SubjectsIn("Inbox"));
        Assert.Equal(["Second"], XstSnapshot.Read(result.Parts[1].Name).SubjectsIn("Inbox"));
        AssertWhole(result);
    }

    [Fact]
    public void An_item_larger_than_a_part_may_be_is_reported_and_the_export_goes_on()
    {
        var path = _dir.File("huge.pst");
        PstExportResult result;
        using (var session = PstExportSession.CreateWithAutoRoll(path, long.MaxValue / 4, regionLimit: Regions))
        {
            session.AddMessage("Inbox", StoreWriterTests.Mail("Before", read: true), "IPF.Note");
            session.AddMessage("Inbox", WithAttachment("Huge", 20_000_000), "IPF.Note");
            session.AddMessage("Inbox", StoreWriterTests.Mail("After", read: true), "IPF.Note");
            result = session.Complete();
        }

        var failure = Assert.Single(result.Failures);
        Assert.Equal("Huge", failure.Subject);
        Assert.IsAssignableFrom<NotSupportedException>(failure.Error);
        // The part started for it is not given up: the next item goes there.
        Assert.Equal(2, result.Parts.Count);
        Assert.Equal(["Before"], XstSnapshot.Read(result.Parts[0].Name).SubjectsIn("Inbox"));
        Assert.Equal(["After"], XstSnapshot.Read(result.Parts[1].Name).SubjectsIn("Inbox"));
        AssertWhole(result);
    }

    [Fact]
    public void A_split_size_of_the_caller_is_kept_by_every_part()
    {
        var path = _dir.File("split.pst");
        const long max = 3_000_000;
        var random = new Random(7);
        PstExportResult result;
        using (var session = Pst.CreateSplit(path, max))
        {
            for (int i = 0; i < 60; i++)
                session.AddMessage("Inbox", WithAttachment($"Mail {i:D2}", random.Next(10_000, 400_000)), "IPF.Note");
            result = session.Complete();
        }

        Assert.Empty(result.Failures);
        Assert.True(result.Parts.Count > 2, $"Expected several parts, got {result.Parts.Count}");
        Assert.All(result.Parts, p => Assert.True(new FileInfo(p.Name).Length <= max, $"{p.Name}: {new FileInfo(p.Name).Length:N0} bytes"));
        var subjects = result.Parts.SelectMany(p => XstSnapshot.Read(p.Name).SubjectsIn("Inbox")).Order();
        Assert.Equal(Enumerable.Range(0, 60).Select(i => $"Mail {i:D2}"), subjects);
    }

    [Fact]
    public void A_copy_rolls_into_new_parts_when_the_items_added_do_not_fit()
    {
        var source = _dir.File("mixed.pst");
        SampleStores.WriteMixed(source);
        var copy = _dir.File("copy.pst");
        PstExportResult result;
        using (var pst = PstFile.Open(source))
        using (var session = PstExportSession.CreateCopyWithRegionLimit(pst, copy, null, 1024, null, 256, Regions))
        {
            for (int i = 0; i < 20_000; i++)
                session.AddMessage("Inbox", StoreWriterTests.Mail($"Added {i:D5}", read: true), "IPF.Note");
            result = session.Complete();
        }

        Assert.Empty(result.Failures);
        Assert.True(result.Parts.Count > 1, $"Expected several parts, got {result.Parts.Count}");
        AssertWhole(result);
        // The first part is the copy, with what the source holds; the parts after it hold what was added.
        var first = XstSnapshot.Read(result.Parts[0].Name);
        Assert.Contains("Invoice März", first.SubjectsIn("Inbox"));
        Assert.Equal(["Re: Plan 2027"], first.SubjectsIn("Sent Items"));
        var added = result.Parts.SelectMany(p => XstSnapshot.Read(p.Name).SubjectsIn("Inbox"))
            .Where(s => s?.StartsWith("Added ", StringComparison.Ordinal) == true);
        Assert.Equal(Enumerable.Range(0, 20_000).Select(i => $"Added {i:D5}"), added.Order());
    }

    [Fact]
    public void A_copy_that_holds_much_already_rolls_before_the_first_item_that_does_not_fit()
    {
        var source = _dir.File("full.pst");
        using (var session = Pst.Create(source))
        {
            session.AddMessage("Inbox", WithAttachment("In the source", 10_000_000), "IPF.Note");
            Assert.Empty(session.Complete().Failures);
        }

        var copy = _dir.File("copy.pst");
        PstExportResult result;
        using (var pst = PstFile.Open(source))
        using (var session = PstExportSession.CreateCopyWithRegionLimit(pst, copy, null, 1024, null, 256, Regions))
        {
            // Nothing was added to the copy yet, but it does not take the item any more.
            session.AddMessage("Inbox", WithAttachment("Added", 8_000_000), "IPF.Note");
            result = session.Complete();
        }

        Assert.Empty(result.Failures);
        Assert.Equal(2, result.Parts.Count);
        Assert.Equal(["In the source"], XstSnapshot.Read(result.Parts[0].Name).SubjectsIn("Inbox"));
        Assert.Equal(["Added"], XstSnapshot.Read(result.Parts[1].Name).SubjectsIn("Inbox"));
        AssertWhole(result);
    }

    [Fact]
    public void What_completing_a_store_takes_is_never_more_than_estimated()
    {
        Assert.All(new (string Name, Action<StoreWriter> Fill)[]
        {
            ("empty", _ => { }),
            ("mails", w => Add(w, "Inbox", 20_000, i => StoreWriterTests.Mail($"Mail {i}", read: true))),
            ("long values", w => Add(w, "Inbox", 5_000, i =>
            {
                var m = StoreWriterTests.Mail(new string('s', 200) + i, read: true);
                m.DisplayTo = new string('t', 500 + i % 1500);
                m.DisplayCc = new string('c', 300);
                m.SenderName = new string('n', 60);
                return m;
            })),
            ("values too long for the heap", w => Add(w, "Inbox", 1_000, i =>
            {
                var m = StoreWriterTests.Mail("To many " + i, read: true);
                m.DisplayTo = new string('t', 5_000);
                return m;
            })),
            ("folders", w =>
            {
                for (int i = 0; i < 2_000; i++)
                    w.AddMessage(w.GetOrCreateFolder($"Inbox/A folder with a longer name {i}", "IPF.Note"), StoreWriterTests.Mail("m" + i, read: true));
            }),
            ("named properties", w => Add(w, "Inbox", 1, _ =>
            {
                var m = StoreWriterTests.Mail("Named", read: true);
                for (int i = 0; i < 5_000; i++)
                    m.NamedProperties.Add(NamedProperty.String(Guid.NewGuid(), "Name number " + i, PropertyType.Integer32, BitConverter.GetBytes(i)));
                return m;
            })),
        }, c => AssertEstimated(c.Name, w => w.Begin(Output(w)), c.Fill));

        var source = _dir.File("mixed.pst");
        SampleStores.WriteMixed(source);
        using var pst = PstFile.Open(source);
        AssertEstimated("copy", w => w.BeginCopy(Output(w), pst),
            w => Add(w, "Inbox", 3_000, i => StoreWriterTests.Mail($"Added {i}", read: true)));
    }

    [Fact]
    public void An_item_never_takes_more_than_estimated()
    {
        Assert.All(new MessageItem[]
        {
            StoreWriterTests.Mail("Plain", read: true),
            WithAttachment("Attachment", 3_000_000),
            Body(),
            Recipients(),
            Attachments(),
            StoreWriterTests.Nested(StoreWriter.MaxAttachedMessageDepth),
        }, m =>
        {
            var output = new PstOutputStream(new MemoryStream());
            var writer = new StoreWriter();
            writer.Begin(output);
            var inbox = writer.GetOrCreateFolder("Inbox", "IPF.Note");
            long before = output.Position;
            long estimated = StoreWriter.EstimatedBytes(m);
            writer.AddMessage(inbox, m);
            long taken = output.Position - before;
            Assert.True(estimated >= taken, $"{m.Subject}: estimated {estimated:N0}, took {taken:N0}");
            output.Dispose();
        });

        static MessageItem Body()
        {
            var m = StoreWriterTests.Mail("Body", read: true);
            m.Body = new string('b', 2_000_000);
            m.BodyHtml = "<p>" + new string('h', 1_000_000) + "</p>";
            return m;
        }

        static MessageItem Recipients()
        {
            var m = StoreWriterTests.Mail("Recipients", read: true);
            for (int i = 0; i < 2_000; i++)
                m.Recipients.Add(new RecipientItem { DisplayName = "Person " + i, EmailAddress = $"person{i}@example.com" });
            return m;
        }

        static MessageItem Attachments()
        {
            var m = StoreWriterTests.Mail("Attachments", read: true);
            for (int i = 0; i < 500; i++)
                m.Attachments.Add(new AttachmentItem { FileName = $"file {i}.txt", Content = new byte[100] });
            return m;
        }
    }

    [Fact]
    public void An_item_that_attaches_itself_is_estimated_and_refused()
    {
        var m = StoreWriterTests.Mail("Itself", read: true);
        m.Attachments.Add(new AttachmentItem { FileName = "itself.msg", EmbeddedMessage = m });
        Assert.True(StoreWriter.EstimatedBytes(m) > 0);

        var path = _dir.File("itself.pst");
        using var session = PstExportSession.CreateWithAutoRoll(path, long.MaxValue / 4, regionLimit: Regions);
        session.AddMessage("Inbox", StoreWriterTests.Mail("Before", read: true), "IPF.Note");
        session.AddMessage("Inbox", m, "IPF.Note");
        var result = session.Complete();
        Assert.Equal("Itself", Assert.Single(result.Failures).Subject);
        Assert.Equal(["Before"], XstSnapshot.Read(path).SubjectsIn("Inbox"));
    }

    private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<StoreWriter, MemoryStream> Streams = new();

    // The output of a writer, kept with it so the test can measure what it wrote.
    private static PstOutputStream Output(StoreWriter writer)
    {
        var stream = new MemoryStream();
        Streams.Add(writer, stream);
        return new PstOutputStream(stream, leaveOpen: true);
    }

    private static void AssertEstimated(string name, Action<StoreWriter> begin, Action<StoreWriter> fill)
    {
        var writer = new StoreWriter();
        begin(writer);
        fill(writer);
        var stream = Streams.TryGetValue(writer, out var s) ? s : throw new InvalidOperationException();
        long before = stream.Position;
        long estimated = writer.BytesToComplete();
        writer.Complete();
        long taken = stream.Length - before;
        Assert.True(estimated >= taken, $"{name}: estimated {estimated:N0}, took {taken:N0}");
    }

    private static void Add(StoreWriter writer, string folder, int count, Func<int, MessageItem> item)
    {
        var state = writer.GetOrCreateFolder(folder, "IPF.Note");
        for (int i = 0; i < count; i++) writer.AddMessage(state, item(i));
    }

    private static MessageItem WithAttachment(string subject, int bytes)
    {
        var content = new byte[bytes];
        new Random(bytes).NextBytes(content);
        var mail = StoreWriterTests.Mail(subject, read: true);
        mail.Attachments.Add(new AttachmentItem { FileName = subject + ".bin", Content = content });
        return mail;
    }

    private static PstFolder Inbox(PstFile pst) =>
        pst.Store.IpmSubtree!.GetFolders().Single(f => f.Name == "Inbox");

    private static void AssertWhole(PstExportResult result)
    {
        foreach (var part in result.Parts)
        {
            long length = new FileInfo(part.Name).Length;
            Assert.True(length <= PartBytes, $"{part.Name} has {length:N0} bytes, more than {PartBytes:N0}");
            using var pst = PstFile.Open(part.Name);
            Assert.Empty(NdbProblems(pst));
            Assert.Empty(StoreConsistency.Problems(pst));
        }
    }

    // The writer marks the space it leaves before the first page of the B-trees, which it aligns to 512 bytes, as
    // used: at most 448 bytes a file that nothing uses, as in every file it writes.
    private static IEnumerable<string> NdbProblems(PstFile pst) =>
        NdbConsistency.Problems(pst).Where(p => !p.EndsWith("as used that nothing uses", StringComparison.Ordinal));
}

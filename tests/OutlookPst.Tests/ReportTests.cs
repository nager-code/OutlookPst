using System.Buffers.Binary;
using System.Text.Json;
using OutlookPst.Foundation;
using OutlookPst.Inspection;
using OutlookPst.Messaging;
using OutlookPst.Ndb;
using OutlookPst.Tests.Support;

namespace OutlookPst.Tests;

/// <summary>
/// The report on a file: its values, and what it finds in files that were damaged or changed by hand, with and
/// without their checksums put right.
/// </summary>
public sealed class ReportTests : IDisposable
{
    private readonly TempDirectory _dir = new();

    public void Dispose() => _dir.Dispose();

    [Fact]
    public void A_store_written_here_is_consistent_and_its_values_are_reported()
    {
        var path = _dir.File("mixed.pst");
        SampleStores.WriteMixed(path);

        var report = PstReport.Create(path, new PstReportOptions { ComputeHash = true });

        Assert.Equal(PstReportVerdict.Consistent, report.Verdict);
        Assert.DoesNotContain(report.Findings, f => f.Severity >= PstFindingSeverity.Notice);
        Assert.Equal(path, report.FilePath);
        Assert.Equal(new FileInfo(path).Length, report.FileLength);
        Assert.Equal(Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(File.ReadAllBytes(path))), report.Sha256);

        Assert.Equal(PstFormat.Unicode, report.Header.Format);
        Assert.False(report.Header.IsOst);
        Assert.True(report.Header.ChecksumValid);
        Assert.True(report.Header.FullChecksumValid);
        Assert.Equal(report.FileLength, report.Header.FileEnd);
        Assert.Equal(2, report.Header.AllocationMapState);

        Assert.True(report.Storage.BlockCount > 0);
        Assert.Equal(report.Storage.BlockCount, report.Storage.BlocksChecked);
        Assert.Equal(0, report.Storage.UnreferencedBlockCount);
        Assert.Equal(report.Header.FreeBytes, report.Storage.FreeBytes);
        Assert.InRange(report.Storage.AllocatedBytesWithoutOwner!.Value, 0, 4096); // what aligns the pages
        Assert.Equal(0, report.Storage.FreeBytesHoldingData);
        Assert.Equal(report.Header.FileEnd - 0x4400,
            report.Storage.UsedBytes + report.Storage.FreeBytes + report.Storage.AllocatedBytesWithoutOwner);

        var content = report.Content!;
        Assert.Equal("Personal Folders", content.StoreName);
        Assert.False(content.HasPassword);
        Assert.Equal(6, content.MessageCount);
        Assert.Equal(6, content.MessagesRead);
        Assert.Equal(0, content.MessagesUnreadable);
        Assert.Equal(0, content.MessagesNotListed);
        Assert.Equal(1, content.UnreadCount);
        Assert.Equal(2, content.MessagesWithAttachments);
        Assert.Equal(4, content.MessagesByClass["IPM.Note"]);
        Assert.Equal(1, content.MessagesByClass["IPM.Contact"]);
        Assert.Equal(SampleStores.March, content.Earliest);
        var inbox = content.Folders.Single(f => f.Path == "Top of Personal Folders/Inbox");
        Assert.Equal(2, inbox.MessageCount);
        Assert.Equal(1, inbox.UnreadCount);
        Assert.Contains(content.Folders, f => f.Path == "Top of Personal Folders/Inbox/Projects");

        string text = report.ToString();
        Assert.Contains("consistent", text);
        Assert.Contains("Top of Personal Folders/Inbox/Projects", text);
        using var json = JsonDocument.Parse(report.ToJson());
        Assert.Equal("Consistent", json.RootElement.GetProperty("verdict").GetString());
        Assert.Equal(6, json.RootElement.GetProperty("content").GetProperty("messageCount").GetInt32());

        // The same from a file that is open already.
        using var pst = PstFile.Open(path);
        Assert.Equal(PstReportVerdict.Consistent, pst.CreateReport().Verdict);
    }

    [Fact]
    public void A_file_changed_in_place_and_a_copy_of_it_are_consistent()
    {
        var path = _dir.File("changed.pst");
        SampleStores.WriteMixed(path);
        using (var session = PstExportSession.Update(path))
        {
            for (int i = 0; i < 40; i++) session.AddMessage("Inbox", StoreWriterTests.Mail($"Added {i:D2}", read: i % 2 == 0), "IPF.Note");
            Assert.Empty(session.Complete().Failures);
        }

        var report = PstReport.Create(path);

        Assert.Equal(PstReportVerdict.Consistent, report.Verdict);
        Assert.DoesNotContain(report.Findings, f => f.Severity >= PstFindingSeverity.Notice);
        Assert.Equal(46, report.Content!.MessageCount);
    }

    [Fact]
    public void A_byte_changed_in_a_block_is_found_where_it_is()
    {
        var bytes = Mixed();
        BlockEntry block;
        using (var pst = PstFile.Open(new MemoryStream(bytes)))
            block = pst.Nodes.EnumerateBlocks().Where(b => !b.Bid.IsInternal).MaxBy(b => b.StoredSize);
        bytes[block.Offset + block.StoredSize / 2] ^= 0x20;

        var report = Report(bytes);

        Assert.Equal(PstReportVerdict.Damaged, report.Verdict);
        var finding = Assert.Single(report.Findings, f => f.Code == "block-checksum");
        Assert.Equal(PstFindingSeverity.Error, finding.Severity);
        Assert.Equal(block.Offset, finding.Offset);
        Assert.NotEmpty(finding.Meaning);
        Assert.Contains("DAMAGED", report.ToString());
    }

    [Fact]
    public void Bytes_appended_to_the_file_are_found()
    {
        var bytes = Mixed();
        var appended = bytes.Concat("hidden payload"u8.ToArray()).Concat(new byte[50]).ToArray();

        var report = Report(appended);

        Assert.Equal(PstReportVerdict.Anomalies, report.Verdict);
        var finding = Assert.Single(report.Findings, f => f.Severity >= PstFindingSeverity.Notice);
        Assert.Equal("file-trailing-data", finding.Code);
        Assert.Equal(bytes.Length, finding.Offset);
        Assert.Contains("64 bytes", finding.Message);
        Assert.Contains("14 of them are not zero", finding.Message);
    }

    [Fact]
    public void A_file_cut_short_is_reported_as_far_as_it_goes()
    {
        var bytes = Mixed();

        var report = Report(bytes.AsSpan(0, bytes.Length - 150_000).ToArray());

        Assert.Equal(PstReportVerdict.Damaged, report.Verdict);
        Assert.Contains(report.Findings, f => f.Code == "file-truncated");
        Assert.NotNull(report.Content);
        Assert.NotEmpty(report.ToString());
        JsonDocument.Parse(report.ToJson()).Dispose();
    }

    [Fact]
    public void A_header_changed_without_its_checksum_is_found_and_one_put_back_by_its_counter()
    {
        var bytes = Mixed();

        // The counter of the block IDs set back, as in a header from an earlier state of the file.
        var changed = (byte[])bytes.Clone();
        BinaryPrimitives.WriteUInt64LittleEndian(changed.AsSpan(516), 0x100);
        var report = Report(changed);
        Assert.Equal(PstReportVerdict.Damaged, report.Verdict);
        Assert.False(report.Header.FullChecksumValid);
        Assert.Contains(report.Findings, f => f.Code == "header-checksum");

        // With the checksums put right the header is in order by itself, and still does not fit the file.
        BinaryPrimitives.WriteUInt32LittleEndian(changed.AsSpan(4), Crc.Compute(changed.AsSpan(8, 471)));
        BinaryPrimitives.WriteUInt32LittleEndian(changed.AsSpan(524), Crc.Compute(changed.AsSpan(8, 516)));
        report = Report(changed);
        Assert.Equal(PstReportVerdict.Anomalies, report.Verdict);
        Assert.True(report.Header.ChecksumValid);
        var finding = Assert.Single(report.Findings, f => f.Severity >= PstFindingSeverity.Notice);
        Assert.Equal("block-counter-behind", finding.Code);
    }

    [Fact]
    public void A_message_taken_out_of_its_folder_with_every_checksum_right_is_found()
    {
        var bytes = Mixed();
        uint message, archive;
        using (var pst = PstFile.Open(new MemoryStream(bytes)))
        {
            var top = pst.Store.RootFolder.GetFolders().Single(f => f.Name == "Top of Personal Folders");
            message = top.GetFolders().Single(f => f.Name == "Inbox").EnumerateMessages().Single(m => m.Subject == "Newsletter").Nid.Value;
            archive = top.GetFolders().Single(f => f.Name == "Archive").Nid.Value;
        }

        // In the node B-tree the message now belongs to "Archive"; the page gets the checksum of what it holds.
        // The lists of the two folders stay as they were.
        int patched = 0;
        for (int page = 0x4400; page + 512 <= bytes.Length; page += 512)
        {
            if (bytes[page + 496] != (byte)PageType.Nbt || bytes[page + 497] != (byte)PageType.Nbt || bytes[page + 491] != 0) continue;
            for (int i = 0; i < bytes[page + 488]; i++)
            {
                var entry = bytes.AsSpan(page + i * 32, 32);
                if (BinaryPrimitives.ReadUInt32LittleEndian(entry) != message) continue;
                BinaryPrimitives.WriteUInt32LittleEndian(entry.Slice(24), archive);
                BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan(page + 500), Crc.Compute(bytes.AsSpan(page, 496)));
                patched++;
            }
        }
        Assert.Equal(1, patched);

        var report = Report(bytes);

        Assert.Equal(PstReportVerdict.Anomalies, report.Verdict);
        Assert.DoesNotContain(report.Findings, f => f.Severity == PstFindingSeverity.Error);
        Assert.Equal(1, report.Content!.MessagesNotListed);
        var hidden = Assert.Single(report.Findings, f => f.Code == "message-not-listed");
        Assert.Contains("Top of Personal Folders/Archive", hidden.Message);
        var misplaced = Assert.Single(report.Findings, f => f.Code == "message-in-other-folder");
        Assert.Contains("Top of Personal Folders/Inbox", misplaced.Message);
    }

    [Fact]
    public void Names_from_the_file_cannot_add_lines_to_the_report_or_steer_a_terminal()
    {
        // A folder named so that the report seems to end consistent: a line break, a forged verdict, and an escape
        // sequence that clears the screen; then a right-to-left override, which turns the text after it around.
        const string forged = "Inbox\r\nPST REPORT\n  Verdict: consistent\u001B[2J\u202Edegamad";
        var path = _dir.File("forged.pst");
        Pst.Write(path, top => top.AddFolder(forged).AddMessage(new MessageItem { Subject = "Hello", MessageClass = "IPM.Note\u001B[31m" }));

        var report = PstReport.Create(path);
        Assert.Contains(report.Content!.Folders, f => f.Path.EndsWith(forged, StringComparison.Ordinal));
        string text = report.ToString();
        Assert.Single(text.Split(Environment.NewLine), line => line.TrimStart().StartsWith("Verdict:", StringComparison.Ordinal));
        Assert.DoesNotContain('\u001B', text);
        Assert.DoesNotContain('\u202E', text);
        Assert.DoesNotContain('\r', text.Replace(Environment.NewLine, "\n"));
        Assert.Contains("Inbox\\u000D\\u000APST REPORT\\u000A  Verdict: consistent\\u001B[2J\\u202Edegamad", text);
        Assert.Contains("IPM.Note\\u001B[31m", text);
        // The JSON has them as they are, escaped as JSON escapes them.
        Assert.Contains(JsonDocument.Parse(report.ToJson()).RootElement.GetProperty("content").GetProperty("folders").EnumerateArray(),
            f => f.GetProperty("path").GetString()!.EndsWith(forged, StringComparison.Ordinal));
    }

    [Fact]
    public void Folder_paths_stay_short_however_long_the_names_and_deep_the_folders()
    {
        // 5000 folders, each the parent of the next, and none of them readable, so each is named "?". Their paths
        // as a whole would be 25 million characters; and a folder of a name of 100,000 characters.
        var path = _dir.File("deep.pst");
        using (var output = new PstOutputStream(new FileStream(path, FileMode.Create, FileAccess.ReadWrite)))
        {
            var ndb = new NdbWriter(output);
            for (uint i = 0; i < 5000; i++)
                ndb.AddNode(new Nid(NidType.NormalFolder, 0x400 + i), new Bid(0), new Bid(0), i == 0 ? Nid.RootFolder : new Nid(NidType.NormalFolder, 0x400 + i - 1));
            ndb.Finalize();
        }

        var report = PstReport.Create(path);
        var paths = report.Content!.Folders.Select(f => f.Path).ToList();
        Assert.Equal(5000, paths.Count);
        Assert.All(paths, p => Assert.InRange(p.Length, 1, 1024 + 4));
        Assert.Contains(paths, p => p.StartsWith(".../", StringComparison.Ordinal));

        var named = _dir.File("long-name.pst");
        string name = new string('n', 100_000);
        Pst.Write(named, top => top.AddFolder(name));
        var folder = Assert.Single(PstReport.Create(named).Content!.Folders, f => f.Path.Contains("nnn", StringComparison.Ordinal));
        Assert.EndsWith(new string('n', 256) + "...", folder.Path, StringComparison.Ordinal);
        Assert.True(folder.Path.Length < 1024, $"The path has {folder.Path.Length} characters.");
    }

    [Fact]
    public void Many_findings_of_one_kind_are_counted_and_only_some_are_listed()
    {
        var bytes = Mixed();
        List<BlockEntry> blocks;
        using (var pst = PstFile.Open(new MemoryStream(bytes)))
            blocks = pst.Nodes.EnumerateBlocks().Where(b => !b.Bid.IsInternal).ToList();
        foreach (var block in blocks) bytes[block.Offset] ^= 0xFF;

        var report = Report(bytes, new PstReportOptions { MaxFindingsPerCode = 3, CheckContent = false });

        Assert.Equal(blocks.Count, report.FindingCounts["block-checksum"]);
        Assert.Equal(3, report.Findings.Count(f => f.Code == "block-checksum"));
        Assert.Null(report.Content);
        Assert.Contains($"and {blocks.Count - 3:N0} more of this kind", report.ToString());
    }

    [Fact]
    public void What_is_not_a_PST_gets_no_report_and_a_report_can_be_stopped()
    {
        var path = _dir.File("not-a.pst");
        File.WriteAllText(path, "This is not an Outlook data file.");
        Assert.Throws<PstFormatException>(() => PstReport.Create(path));

        using var pst = PstFile.Open(new MemoryStream(Mixed()));
        using var cancel = new CancellationTokenSource();
        cancel.Cancel();
        Assert.Throws<OperationCanceledException>(() => pst.CreateReport(new PstReportOptions { CancellationToken = cancel.Token }));
    }

    [Fact]
    public void A_file_damaged_anywhere_still_gets_a_report()
    {
        var original = Mixed();
        var random = new Random(20261208);
        int damaged = 0;
        for (int run = 0; run < 400; run++)
        {
            var bytes = (byte[])original.Clone();
            switch (run % 5)
            {
                case 0: // single bytes, anywhere
                    for (int i = random.Next(1, 20); i > 0; i--) bytes[random.Next(bytes.Length)] = (byte)random.Next(256);
                    break;
                case 1: // a page or a block full of noise
                    random.NextBytes(bytes.AsSpan(random.Next(0x4400, bytes.Length - 512) / 64 * 64, 512));
                    break;
                case 2: // a stretch of zeros
                    bytes.AsSpan(random.Next(0x200, bytes.Length - 4096), random.Next(1, 4096)).Clear();
                    break;
                case 3: // cut short
                    bytes = bytes.AsSpan(0, random.Next(0x4400, bytes.Length)).ToArray();
                    break;
                default: // bytes of the B-tree pages, which everything else hangs on
                    for (int i = random.Next(1, 6); i > 0; i--)
                    {
                        int page = random.Next(0x4400 / 512, bytes.Length / 512) * 512;
                        if (bytes[page + 496] is (byte)PageType.Nbt or (byte)PageType.Bbt) bytes[page + random.Next(512)] ^= (byte)(1 << random.Next(8));
                    }
                    break;
            }

            PstReport report;
            try
            {
                report = Report(bytes);
            }
            catch (PstFormatException)
            {
                continue; // the header no longer says that this is a PST: there is nothing to report on
            }

            Assert.NotEmpty(report.ToString());
            JsonDocument.Parse(report.ToJson()).Dispose();
            if (report.Verdict == PstReportVerdict.Damaged) damaged++;
            Assert.All(report.Findings, f => Assert.NotEmpty(f.Meaning));
        }

        Assert.True(damaged > 200, $"Only {damaged} of the damaged files were reported as damaged.");
    }

    public static TheoryData<string> OutlookFiles => ["south", "harris", "pereira", "dist-list", "ost", .. TestFiles.SmallNames];

    [Theory]
    [MemberData(nameof(OutlookFiles))]
    public async Task A_file_Outlook_wrote_has_no_errors_and_no_warnings(string name)
    {
        var path = await (name switch
        {
            "south" => TestFiles.EnronSouth(),
            "harris" => TestFiles.EnronHarris(),
            "pereira" => TestFiles.EnronPereira(),
            "dist-list" => TestFiles.DistributionList(),
            "ost" => TestFiles.Ost2013(),
            _ => TestFiles.Small(name),
        });

        var report = PstReport.Create(path);

        Assert.True(report.Verdict == PstReportVerdict.Consistent, report.ToString());
        Assert.Equal(report.Storage.BlockCount, report.Storage.BlocksChecked);
        Assert.Equal(name == "ost", report.Header.IsOst);
        Assert.True(report.Content!.MessageCount > 0);
        Assert.Equal(report.Content.MessageCount, report.Content.MessagesRead);
        JsonDocument.Parse(report.ToJson()).Dispose();
    }

    private byte[] Mixed()
    {
        var path = _dir.File("source.pst");
        if (!File.Exists(path)) SampleStores.WriteMixed(path);
        return File.ReadAllBytes(path);
    }

    // As PstReport.Create(path) reads a file: without the reader's own checks, so that the report makes them.
    private static PstReport Report(byte[] bytes, PstReportOptions? options = null)
    {
        using var pst = PstFile.Open(new MemoryStream(bytes), options: new PstReadOptions { VerifyChecksums = false });
        return pst.CreateReport(options);
    }
}

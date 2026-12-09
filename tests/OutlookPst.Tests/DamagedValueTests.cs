using System.Buffers.Binary;
using OutlookPst.Foundation;
using OutlookPst.Inspection;
using OutlookPst.Ltp;
using OutlookPst.Messaging;
using OutlookPst.Ndb;
using OutlookPst.Tests.Support;

namespace OutlookPst.Tests;

/// <summary>
/// Single values that are damaged or were written wrong by other software: they count as missing where the library
/// reads them for its own use, and fail neither a message nor the list of a folder.
/// </summary>
public sealed class DamagedValueTests : IDisposable
{
    private static readonly DateTime Marker = new(2021, 7, 3, 11, 22, 33, DateTimeKind.Utc);

    private readonly TempDirectory _dir = new();

    public void Dispose() => _dir.Dispose();

    [Theory]
    [InlineData(0xFFFFFFFFFFFFFFFFUL)]
    [InlineData(0x7FFFFFFFFFFFFFFFUL)]
    public void A_time_in_the_list_of_a_folder_that_is_no_time_reads_as_missing_and_the_report_reads_on(ulong bad)
    {
        var bytes = Damaged(inTable: true, bad);

        using var pst = PstFile.Open(new MemoryStream(bytes));
        var rows = Inbox(pst).EnumerateMessages().ToList();
        Assert.Equal(3, rows.Count);
        Assert.Null(rows.Single(r => r.Subject == "Mail 1").ReceivedTime);
        Assert.All(rows.Where(r => r.Subject != "Mail 1"), r => Assert.Equal(SampleStores.March, r.ReceivedTime));
        // The message itself has the time right.
        Assert.Equal(Marker, rows.Single(r => r.Subject == "Mail 1").Open().ReceivedTime);

        var report = pst.CreateReport();
        Assert.Equal(PstReportVerdict.Consistent, report.Verdict);
        Assert.DoesNotContain(report.Findings, f => f.Severity >= PstFindingSeverity.Notice);
        var inbox = report.Content!.Folders.Single(f => f.Path.EndsWith("Inbox", StringComparison.Ordinal));
        Assert.Equal(3, inbox.MessageCount);
        Assert.Equal(1, inbox.UnreadCount);
        Assert.Equal(SampleStores.March, inbox.Earliest);
        Assert.Equal(0, report.Content.MessagesNotListed);
    }

    [Fact]
    public void A_time_in_a_message_that_is_no_time_reads_as_missing_and_the_message_is_read()
    {
        var bytes = Damaged(inTable: false, 0xFFFFFFFFFFFFFFFFUL);

        using var pst = PstFile.Open(new MemoryStream(bytes));
        var message = Inbox(pst).EnumerateMessages().Single(r => r.Subject == "Mail 1").Open();
        Assert.Null(message.ReceivedTime);
        Assert.Equal("Mail 1", message.Subject);

        // Who asks for the value itself is told what is wrong with it.
        var value = message.Properties.Values.Single(v => v.Tag.Id == PropertyTags.MessageDeliveryTime);
        Assert.Throws<PstFormatException>(() => value.GetDateTime());

        var report = pst.CreateReport();
        Assert.Equal(0, report.Content!.MessagesUnreadable);
        Assert.Equal(report.Content.MessageCount, report.Content.MessagesRead);
        Assert.DoesNotContain(report.Findings, f => f.Code == "message-unreadable");
    }

    [Theory]
    [InlineData(new byte[] { 1, 2, 3, 4 })]
    [InlineData(new byte[] { 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12 })]
    public void A_time_of_the_wrong_size_reads_as_missing(byte[] data)
    {
        var value = new PropertyValue(new PropertyTag(PropertyTags.MessageDeliveryTime, PropertyType.Time), data, null!);

        Assert.Null(ValueReader.Time(value));
        Assert.Throws<PstFormatException>(() => value.GetDateTime());
    }

    [Fact]
    public void A_row_whose_values_cannot_be_read_is_counted_and_reported_once_and_its_message_stays_listed()
    {
        var path = Write();
        var bytes = File.ReadAllBytes(path);
        int damaged = 0;
        uint target;
        using (var pst = PstFile.Open(path))
        {
            var inboxNid = Inbox(pst).Nid;
            target = Inbox(pst).EnumerateMessages().Single(r => r.Subject == "Mail 1").Nid.Value;
            Assert.True(pst.Nodes.TryGetNode(new Nid(NidType.ContentsTable, inboxNid.Index), out var tableNode));
            var column = TableContext.Read(tableNode).Columns.Single(c => c.Tag.Id == PropertyTags.MessageClass);

            // The row of the message starts with its ID; its class is a reference into the heap of the table (an HID,
            // whose low five bits are zero). It is made to name an item the heap does not have.
            var id = new byte[4];
            BinaryPrimitives.WriteUInt32LittleEndian(id, target);
            foreach (var block in Blocks(tableNode))
            {
                var span = bytes.AsSpan((int)block.Offset, block.StoredSize);
                for (int at = span.IndexOf(id); at >= 0 && at + column.Offset + 4 <= span.Length; at = NextIndex(span, id, at))
                {
                    uint hid = BinaryPrimitives.ReadUInt32LittleEndian(span.Slice(at + column.Offset));
                    if (hid == 0 || (hid & 0x1F) != 0) continue;
                    BinaryPrimitives.WriteUInt32LittleEndian(span.Slice(at + column.Offset), 0x07E0); // item 63 of page 0
                    damaged++;
                }
                if (damaged > 0) FixBlockCrc(bytes, block);
            }
        }
        Assert.Equal(1, damaged);

        using var damagedPst = PstFile.Open(new MemoryStream(bytes));
        var report = damagedPst.CreateReport();

        var finding = Assert.Single(report.Findings, f => f.Severity >= PstFindingSeverity.Notice);
        Assert.Equal("row-unreadable", finding.Code);
        Assert.Equal(PstFindingSeverity.Warning, finding.Severity);
        Assert.Contains("has 1 row whose values cannot be read", finding.Message, StringComparison.Ordinal);
        Assert.Contains($"message 0x{target:X}", finding.Message, StringComparison.Ordinal);
        var inbox = report.Content!.Folders.Single(f => f.Path.EndsWith("Inbox", StringComparison.Ordinal));
        Assert.Equal(3, inbox.MessageCount);
        Assert.Equal(0, report.Content.MessagesNotListed);
        Assert.Equal(1, report.Content.MessagesByClass["(none)"]);
    }

    private static int NextIndex(Span<byte> span, byte[] pattern, int after)
    {
        int next = span.Slice(after + 1).IndexOf(pattern);
        return next < 0 ? -1 : after + 1 + next;
    }

    // Three mails in the Inbox; the second has the marker as its time of delivery, which is replaced by a value that
    // is no time, in the list of the Inbox or in the message.
    private byte[] Damaged(bool inTable, ulong bad)
    {
        var path = Write();
        var bytes = File.ReadAllBytes(path);
        var blocks = new List<BlockEntry>();
        using (var pst = PstFile.Open(path))
        {
            var inbox = Inbox(pst);
            if (inTable)
            {
                Assert.True(pst.Nodes.TryGetNode(new Nid(NidType.ContentsTable, inbox.Nid.Index), out var table));
                blocks.AddRange(Blocks(table));
            }
            else
            {
                foreach (var summary in inbox.EnumerateMessages())
                {
                    Assert.True(pst.Nodes.TryGetNode(summary.Nid, out var message));
                    blocks.AddRange(Blocks(message));
                }
            }
        }

        var marker = new byte[8];
        BinaryPrimitives.WriteInt64LittleEndian(marker, Marker.ToFileTimeUtc());
        int replaced = 0;
        foreach (var block in blocks)
        {
            var span = bytes.AsSpan((int)block.Offset, block.StoredSize);
            bool changed = false;
            for (int at; (at = span.IndexOf(marker)) >= 0; changed = true, replaced++)
                BinaryPrimitives.WriteUInt64LittleEndian(span.Slice(at), bad);
            if (changed) FixBlockCrc(bytes, block);
        }
        Assert.Equal(1, replaced);
        return bytes;
    }

    private string Write()
    {
        var path = _dir.File($"{Guid.NewGuid():N}.pst");
        Pst.Write(path, top =>
        {
            var inbox = top.AddFolder("Inbox");
            for (int i = 0; i < 3; i++)
            {
                var mail = SampleStores.Mail("Mail " + i, read: i != 1);
                if (i == 1) mail.DeliveryTimeUtc = Marker;
                inbox.AddMessage(mail);
            }
        });
        return path;
    }

    private static PstFolder Inbox(PstFile pst) => pst.Store.IpmSubtree!.GetFolders().Single(f => f.Name == "Inbox");

    private static IEnumerable<BlockEntry> Blocks(Node node)
    {
        var data = node.ReadData();
        for (int i = 0; i < data.BlockCount; i++) yield return data.GetBlockEntry(i);
        foreach (var sid in node.SubnodeIds)
        {
            var sub = node.GetSubnode(sid).ReadData();
            for (int i = 0; i < sub.BlockCount; i++) yield return sub.GetBlockEntry(i);
        }
    }

    private static void FixBlockCrc(byte[] bytes, BlockEntry block)
    {
        long trailer = block.Offset + (block.StoredSize + 16 + 63) / 64 * 64 - 16;
        Assert.Equal(block.StoredSize, BinaryPrimitives.ReadUInt16LittleEndian(bytes.AsSpan((int)trailer)));
        BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan((int)trailer + 4), Crc.Compute(bytes.AsSpan((int)block.Offset, block.StoredSize)));
    }
}

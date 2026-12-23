using System;
using System.Buffers.Binary;
using System.Linq;
using OutlookPst.Foundation;
using OutlookPst.Ndb;

namespace OutlookPst.Inspection;

/// <summary>
/// Looks at the header: its checksums and fixed values, the end of the file against its length, and, once everything in
/// use is known, its counters.
/// </summary>
internal sealed class HeaderStage(InspectionContext context) : InspectionStage(context)
{
    public void Read()
    {
        var h = Reader.Header;
        var header = Context.Report.Header;
        header.Format = h.Format;
        header.IsOst = h.IsOst;
        header.Version = h.Version;
        header.ClientVersion = h.ClientVersion;
        header.Encoding = h.Encoding;
        header.FileEnd = ToLong(h.IbFileEof);
        header.LastAllocationMap = ToLong(h.IbAMapLast);
        header.FreeBytes = ToLong(h.CbAMapFree);
        header.FreePageBytes = ToLong(h.CbPMapFree);
        header.AllocationMapState = h.AMapValid;
        header.NextBlockId = h.BidNextB;
        header.NextPageId = h.BidNextP;
        header.ChangeCount = h.DwUnique;
        header.NodeTreeRoot = ToLong(h.BrefNbt.Ib);
        header.BlockTreeRoot = ToLong(h.BrefBbt.Ib);

        bool ansi = h.Format == PstFormat.Ansi;
        var raw = new byte[ansi ? HeaderLayout.AnsiSize : PstConstants.HeaderSize];
        Reader.ReadRaw(0, raw); // the reader has read as much before
        header.PlatformCreate = raw[HeaderLayout.PlatformCreate];
        header.PlatformAccess = raw[HeaderLayout.PlatformAccess];
        header.ChecksumValid = HeaderLayout.ComputePartialCrc(raw) == BinaryPrimitives.ReadUInt32LittleEndian(raw.AsSpan(HeaderLayout.PartialCrc));
        if (!ansi)
            header.FullChecksumValid = HeaderLayout.ComputeFullCrc(raw) == BinaryPrimitives.ReadUInt32LittleEndian(raw.AsSpan(HeaderLayout.FullCrc));
        if (!header.ChecksumValid || header.FullChecksumValid == false)
            Add("header-checksum", PstFindingSeverity.Error, PstFindingArea.Header,
                $"The header does not match its checksum.", 0);

        int sentinelAt = ansi ? HeaderLayout.AnsiSentinel : HeaderLayout.Sentinel;
        byte sentinel = raw[sentinelAt];
        if (sentinel != 0x80)
            Add("header-values", PstFindingSeverity.Notice, PstFindingArea.Header,
                $"The sentinel byte of the header is 0x{sentinel:X2}; Outlook writes 0x80.", sentinelAt);

        if (h.IbFileEof > (ulong)FileLength)
            Add("file-truncated", PstFindingSeverity.Error, PstFindingArea.Header,
                $"The file is {FileLength:N0} bytes long; its header says it ends at {h.IbFileEof:N0}: {h.IbFileEof - (ulong)FileLength:N0} bytes are missing.",
                FileLength);
        else if (h.IbFileEof < (ulong)FileLength)
            ReportTrailingData((long)h.IbFileEof);

        if (h.AMapValid == 0)
            Add("maps-not-valid", PstFindingSeverity.Notice, PstFindingArea.Header,
                $"The header marks the allocation maps as not valid.");
    }

    // What lies after the end the header names: nothing of the file refers to it.
    private void ReportTrailingData(long end)
    {
        long length = FileLength - end;
        long holding = 0;
        var buffer = new byte[1 << 16];
        for (long at = end; at < FileLength; at += buffer.Length)
        {
            Cancel();
            var chunk = buffer.AsSpan(0, (int)Math.Min(buffer.Length, FileLength - at));
            Reader.ReadRaw(at, chunk);
            holding += chunk.Length - chunk.Count((byte)0);
        }

        Add("file-trailing-data", holding > 0 ? PstFindingSeverity.Warning : PstFindingSeverity.Notice, PstFindingArea.Header,
            $"The file goes on for {length:N0} bytes after the end its header names; {holding:N0} of them are not zero.", end);
    }

    // The header hands out the IDs of blocks, pages and nodes; each counter must lie above everything in use.
    public void CheckCounters()
    {
        var h = Reader.Header;
        var storage = Storage;
        if (Blocks.Count > 0 && (storage.HighestBlockId >> 2) >= (h.BidNextB >> 2))
            Add("block-counter-behind", PstFindingSeverity.Warning, PstFindingArea.Header,
                $"The header gives 0x{h.BidNextB:X} as the next block ID; block 0x{storage.HighestBlockId:X} is in use.");

        foreach (var group in Nodes.GroupBy(n => n.Nid.Type))
        {
            int type = (int)group.Key;
            if (h.Rgnid == null || type >= h.Rgnid.Length) continue;
            uint highest = group.Max(n => n.Nid.Index);
            // IDs below 0x400 are those the format gives to fixed nodes: the counters start above them.
            // Outlook keeps the last ID it gave, so the highest in use may equal the counter.
            if (highest >= 0x400 && highest > h.Rgnid[type])
                Add("node-counter-behind", PstFindingSeverity.Warning, PstFindingArea.Header,
                    $"The header has given IDs up to 0x{h.Rgnid[type]:X} to nodes of the kind {group.Key}; 0x{highest:X} is in use.");
        }
    }
}

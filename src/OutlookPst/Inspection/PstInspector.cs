using System;
using System.Buffers.Binary;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.CompilerServices;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using OutlookPst.Foundation;
using OutlookPst.Ltp;
using OutlookPst.Messaging;
using OutlookPst.Ndb;

namespace OutlookPst.Inspection;

/// <summary>
/// Makes a <see cref="PstReport"/>: reads the file from the header down to the messages, and where the reader would
/// stop at the first damaged part, notes it and goes on.
/// </summary>
internal sealed class PstInspector
{
    // The layout of a Unicode PST with 512-byte pages (MS-PST 2.2.2.7.2): an allocation map every 496 * 8 units of
    // 64 bytes, the first at 0x4400.
    private const long FirstRegion = PstConstants.FirstAMapOffset;
    private const int MapBytes = PstConstants.AMapDataBytes;
    private const int Unit = PstConstants.BlockAlignment;
    private const int Page = PstConstants.PageSize;
    private const long RegionSpan = PstConstants.AMapSpan;
    private const int MaxTreeDepth = NdbReader.MaxTreeDepth;

    // The most of a folder's name and of its path that the report keeps. A name comes from the file, and with blocks
    // that folders share it can be as long as a value may be (MaxValueLength) in each of them; a path joins up to 256
    // names. A longer name is cut at its end, a longer path at its start, each marked with an ellipsis.
    private const int MaxNameLength = 256;
    private const int MaxPathLength = 1024;
    // The most distinct message classes the report keeps apart; the rest fall under "(other)". A file can give each
    // message its own class made of shared blocks, so without a cap the count of classes it holds has no bound.
    private const int MaxClasses = 1000;

    // What Outlook acts on by itself, which attackers have used (docs/security-review-2026-12-known-patterns.md).
    private const ushort FolderWebViewInfo = 0x36DF;        // PR_FOLDER_WEBVIEWINFO: the home page of a folder
    private const ushort AttachPathname = 0x3708;           // PidTagAttachPathname
    private const ushort AttachLongPathname = 0x370D;       // PidTagAttachLongPathname
    private const uint ReminderFileParameter = 0x851F;      // PidLidReminderFileParameter, in PSETID_Common
    // The class of the associated message in which Outlook keeps the custom forms of a folder.
    private const string FormsClass = "IPM.Microsoft.FolderDesign.FormsDescription";

    private readonly PstFile _pst;
    private readonly NdbReader _reader;
    private readonly FormatLayout _layout;
    private readonly PstReportOptions _options;
    private readonly PstReport _report = new PstReport();
    private readonly List<PstFinding> _findings = new List<PstFinding>();
    private readonly Dictionary<string, int> _counts = new Dictionary<string, int>(StringComparer.Ordinal);
    private readonly List<NodeEntry> _nodes = new List<NodeEntry>();
    private readonly List<BlockEntry> _blocks = new List<BlockEntry>();
    private readonly long _fileLength;
    private int[] _references = Array.Empty<int>();

    // Which lists of subnodes each list of subnodes leads to: the lists of the subnodes it lists (SLBLOCK), or the
    // lists it is made of (SIBLOCK).
    private readonly Dictionary<ulong, List<ulong>> _subnodeLists = new Dictionary<ulong, List<ulong>>();
    private byte[]? _used;      // one bit per 64-byte unit from FirstRegion on, in the order of the allocation maps
    private long _spaceEnd;     // where the space the maps cover ends
    private ulong _highestPageId;
    // The ID of PidLidReminderFileParameter in this file; 0 when the file has none.
    private ushort _reminderFile;

    public PstInspector(PstFile pst, PstReportOptions options)
    {
        _pst = pst;
        _reader = pst.Nodes;
        _layout = _reader.Layout;
        _options = options;
        _fileLength = _reader.FileLength;
    }

    public PstReport Run()
    {
        _report.Created = DateTime.UtcNow;
        _report.FilePath = _pst.FilePath;
        _report.FileLength = _fileLength;
        if (_pst.FilePath is { } path)
        {
            try { _report.FileModified = File.GetLastWriteTimeUtc(path); }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }
        }

        ReadHeader();
        PrepareSpace();
        Stage("B-trees", PstFindingArea.Structure, ReadTrees);
        Stage("blocks", PstFindingArea.Structure, ReadBlocks);
        Stage("allocation maps", PstFindingArea.Space, CompareSpace);
        CheckCounters();
        if (_options.CheckContent) Stage("content", PstFindingArea.Content, ReadContent);
        if (_options.ComputeHash) Stage("hash", PstFindingArea.Structure, ComputeHash);

        // The gravest first; findings of one kind together, in the order they were found.
        var firstOfCode = new Dictionary<string, int>(StringComparer.Ordinal);
        for (int i = 0; i < _findings.Count; i++) firstOfCode.TryAdd(_findings[i].Code, i);
        _report.Findings = _findings
            .Select((finding, index) => (finding, index))
            .OrderByDescending(f => f.finding.Severity).ThenBy(f => firstOfCode[f.finding.Code]).ThenBy(f => f.index)
            .Select(f => f.finding).ToList();
        _report.FindingCounts = _counts;
        return _report;
    }

    // ---------------------------------------------------------------------------------------------------------------
    // Findings

    // The message is written the same way whatever the culture of the machine: the report is compared, stored and
    // read by programs, and "266,360 bytes" must not become "266.360 bytes" on one machine and "266 360" on another.
    // Taking only an interpolated string (no string) keeps a message from being put together in the current culture.
    private void Add(string code, PstFindingSeverity severity, PstFindingArea area,
        InvariantMessage message, long? offset = null)
    {
        int count = _counts.GetValueOrDefault(code) + 1;
        _counts[code] = count;
        string text = message.ToStringAndClear();
        if (count <= Math.Max(1, _options.MaxFindingsPerCode))
            _findings.Add(new PstFinding(code, severity, area, text, Meanings.Of(code), offset));
    }

    // A part of a message that is put together before it goes in.
    private static string Invariant(InvariantMessage text) => text.ToStringAndClear();

    /// <summary>A message of a finding, formatted in the invariant culture.</summary>
    [InterpolatedStringHandler]
    internal ref struct InvariantMessage
    {
        private DefaultInterpolatedStringHandler _inner;

        public InvariantMessage(int literalLength, int formattedCount) =>
            _inner = new DefaultInterpolatedStringHandler(literalLength, formattedCount, CultureInfo.InvariantCulture);

        public void AppendLiteral(string value) => _inner.AppendLiteral(value);

        public void AppendFormatted<T>(T value) => _inner.AppendFormatted(value);

        public void AppendFormatted<T>(T value, string? format) => _inner.AppendFormatted(value, format);

        public void AppendFormatted<T>(T value, int alignment) => _inner.AppendFormatted(value, alignment);

        public void AppendFormatted<T>(T value, int alignment, string? format) => _inner.AppendFormatted(value, alignment, format);

        public void AppendFormatted(ReadOnlySpan<char> value) => _inner.AppendFormatted(value);

        public void AppendFormatted(string? value) => _inner.AppendFormatted(value);

        public string ToStringAndClear() => _inner.ToStringAndClear();
    }

    // A part of the report that fails as a whole is a finding, and the parts after it are still made.
    private void Stage(string name, PstFindingArea area, Action stage)
    {
        try
        {
            stage();
        }
        catch (Exception ex) when (ex is not OperationCanceledException and not OutOfMemoryException)
        {
            Add("report-incomplete", PstFindingSeverity.Error, area,
                $"The {name} could not be read to the end: {ex.Message}", (ex as PstFormatException)?.Offset);
        }
    }

    private void Cancel() => _options.CancellationToken.ThrowIfCancellationRequested();

    // ---------------------------------------------------------------------------------------------------------------
    // Header

    private void ReadHeader()
    {
        var h = _reader.Header;
        var header = _report.Header;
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
        _reader.ReadRaw(0, raw); // the reader has read as much before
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

        if (h.IbFileEof > (ulong)_fileLength)
            Add("file-truncated", PstFindingSeverity.Error, PstFindingArea.Header,
                $"The file is {_fileLength:N0} bytes long; its header says it ends at {h.IbFileEof:N0}: {h.IbFileEof - (ulong)_fileLength:N0} bytes are missing.",
                _fileLength);
        else if (h.IbFileEof < (ulong)_fileLength)
            ReportTrailingData((long)h.IbFileEof);

        if (h.AMapValid == 0)
            Add("maps-not-valid", PstFindingSeverity.Notice, PstFindingArea.Header,
                $"The header marks the allocation maps as not valid.");
    }

    // What lies after the end the header names: nothing of the file refers to it.
    private void ReportTrailingData(long end)
    {
        long length = _fileLength - end;
        long holding = 0;
        var buffer = new byte[1 << 16];
        for (long at = end; at < _fileLength; at += buffer.Length)
        {
            Cancel();
            var chunk = buffer.AsSpan(0, (int)Math.Min(buffer.Length, _fileLength - at));
            _reader.ReadRaw(at, chunk);
            holding += chunk.Length - chunk.Count((byte)0);
        }

        Add("file-trailing-data", holding > 0 ? PstFindingSeverity.Warning : PstFindingSeverity.Notice, PstFindingArea.Header,
            $"The file goes on for {length:N0} bytes after the end its header names; {holding:N0} of them are not zero.", end);
    }

    private static long ToLong(ulong value) => value > long.MaxValue ? long.MaxValue : (long)value;

    // ---------------------------------------------------------------------------------------------------------------
    // Space

    private void PrepareSpace()
    {
        if (!_options.CheckSpace) return;
        if (_layout.Format != PstFormat.Unicode)
        {
            Add("space-not-checked", PstFindingSeverity.Information, PstFindingArea.Space,
                $"The allocation maps are compared with the space in use only in Unicode PST files with 512-byte pages; this file has another format.");
            return;
        }

        long end = Math.Min(ToLong(_reader.Header.IbFileEof), _fileLength);
        if (end <= FirstRegion) return;
        _spaceEnd = end;
        long units = (end - FirstRegion + Unit - 1) / Unit;
        _used = new byte[(units + 7) / 8];

        // The maps themselves: an allocation map at the start of each region, a page map with every eighth, and the
        // two kinds of free maps where the format puts them.
        int regions = (int)((end - FirstRegion + RegionSpan - 1) / RegionSpan);
        for (int r = 0; r < regions; r++)
        {
            long offset = FirstRegion + r * RegionSpan;
            Mark(offset, Page, null);
            offset += Page;
            if (r % 8 == 0)
            {
                Mark(offset, Page, null);
                offset += Page;
            }
            if (r >= 128 && (r - 128) % 496 == 0)
            {
                Mark(offset, Page, null);
                offset += Page;
            }
            if (r >= 8192 && (r - 8192) % 31744 == 0) Mark(offset, Page, null);
        }
    }

    // Takes the space of a page or block; says so when another one has it already.
    private void Mark(long offset, long size, string? what)
    {
        if (_used == null || offset < FirstRegion || offset % Unit != 0) return;
        bool overlap = false;
        long first = (offset - FirstRegion) / Unit, last = Math.Min((offset + size - 1 - FirstRegion) / Unit, (long)_used.Length * 8 - 1);
        for (long unit = first; unit <= last; unit++)
        {
            ref byte cell = ref _used[unit >> 3];
            byte bit = (byte)(0x80 >> (int)(unit & 7));
            if ((cell & bit) != 0) overlap = true;
            cell |= bit;
        }

        if (overlap && what != null)
            Add("space-overlap", PstFindingSeverity.Error, PstFindingArea.Space,
                $"{what} lies where another page or block lies.", offset);
    }

    private void CompareSpace()
    {
        if (_used == null) return;
        var storage = _report.Storage;
        long usedUnits = 0;
        foreach (byte cell in _used) usedUnits += System.Numerics.BitOperations.PopCount(cell);
        storage.UsedBytes = usedUnits * Unit;

        // Maps the header calls not valid are rebuilt by Outlook when it opens the file: what they say does not count.
        if (_reader.Header.AMapValid == 0) return;

        long totalUnits = (_spaceEnd - FirstRegion + Unit - 1) / Unit;
        int regions = (int)((_spaceEnd - FirstRegion + RegionSpan - 1) / RegionSpan);
        long free = 0, holding = 0, withoutOwner = 0, withoutOwnerHolding = 0;
        var page = new byte[Page];
        var region = _options.ScanFreeSpace ? new byte[RegionSpan] : null;
        for (int r = 0; r < regions; r++)
        {
            Cancel();
            long start = FirstRegion + r * RegionSpan;
            if (start + Page > _fileLength) break;
            _reader.ReadRaw(start, page);
            if (page[MapBytes] != (byte)PageType.AMap || page[MapBytes + 1] != (byte)PageType.AMap)
            {
                Add("map-missing", PstFindingSeverity.Error, PstFindingArea.Space,
                    $"There is no allocation map where the one of region {r} belongs.", start);
                continue;
            }

            if (BinaryPrimitives.ReadUInt32LittleEndian(page.AsSpan(MapBytes + 4)) != Crc.Compute(page.AsSpan(0, MapBytes)))
                Add("map-checksum", PstFindingSeverity.Error, PstFindingArea.Space,
                    $"The allocation map of region {r} does not match its checksum.", start);

            long firstUnit = (long)r * MapBytes * 8;
            int units = (int)Math.Min(MapBytes * 8, totalUnits - firstUnit);
            int regionLength = (int)Math.Min(RegionSpan, _spaceEnd - start);
            bool read = false;
            int freeInUse = 0, regionWithoutOwner = 0;
            for (int unit = 0; unit < units; unit++)
            {
                byte bit = (byte)(0x80 >> (unit & 7));
                bool marked = (page[unit >> 3] & bit) != 0;
                bool used = (_used[(firstUnit + unit) >> 3] & bit) != 0;
                if (marked && used) continue;
                if (!marked && used)
                {
                    freeInUse++;
                    continue;
                }

                if (marked) regionWithoutOwner++;
                else free += Unit;
                if (region == null || (long)unit * Unit + Unit > regionLength) continue;
                if (!read)
                {
                    _reader.ReadRaw(start, region.AsSpan(0, regionLength));
                    read = true;
                }
                if (region.AsSpan(unit * Unit, Unit).IndexOfAnyExcept((byte)0) < 0) continue;
                if (marked) withoutOwnerHolding += Unit;
                else holding += Unit;
            }

            withoutOwner += (long)regionWithoutOwner * Unit;
            if (freeInUse > 0)
                Add("space-free-in-use", PstFindingSeverity.Error, PstFindingArea.Space,
                    $"The allocation map of region {r} shows {(long)freeInUse * Unit:N0} bytes as free that pages or blocks take.", start);
        }

        storage.FreeBytes = free;
        storage.AllocatedBytesWithoutOwner = withoutOwner;
        if (region != null) storage.FreeBytesHoldingData = holding;
        // Empty space that is set aside can hide nothing: writers leave some where they align what follows.
        if (withoutOwner > 0)
            Add("space-without-owner", region != null && withoutOwnerHolding == 0 ? PstFindingSeverity.Information : PstFindingSeverity.Notice, PstFindingArea.Space,
                $"The allocation maps mark {withoutOwner:N0} bytes as in use that no page and no block takes{(region != null ? Invariant($"; {withoutOwnerHolding:N0} of them hold data.") : ".")}");
        if (ToLong(_reader.Header.CbAMapFree) != free)
            Add("free-count", PstFindingSeverity.Notice, PstFindingArea.Space,
                $"The header counts {_reader.Header.CbAMapFree:N0} free bytes, the allocation maps show {free:N0}.");
        if (holding > 0)
            Add("free-space-holds-data", PstFindingSeverity.Information, PstFindingArea.Space,
                $"{holding:N0} of the {free:N0} free bytes still hold earlier data.");
    }

    // ---------------------------------------------------------------------------------------------------------------
    // B-trees

    private void ReadTrees()
    {
        var storage = _report.Storage;
        var h = _reader.Header;

        var (nodePages, nodeDepth, nodesInOrder) = WalkTree(h.BrefNbt, PageType.Nbt, (page, offset) =>
            _nodes.Add(_reader.ParseNodeEntry(page.AsSpan(offset))));
        storage.NodeTreePages = nodePages;
        storage.NodeTreeDepth = nodeDepth;
        if (!nodesInOrder) _nodes.Sort((a, b) => a.Nid.Value.CompareTo(b.Nid.Value));

        var (blockPages, blockDepth, blocksInOrder) = WalkTree(h.BrefBbt, PageType.Bbt, (page, offset) =>
        {
            try
            {
                _blocks.Add(_reader.ParseBlockEntry(page.AsSpan(offset)));
            }
            catch (PstFormatException ex)
            {
                Add("block-outside-file", PstFindingSeverity.Error, PstFindingArea.Structure, $"{Sentence(ex.Message)}");
            }
        });
        storage.BlockTreePages = blockPages;
        storage.BlockTreeDepth = blockDepth;
        if (!blocksInOrder) _blocks.Sort((a, b) => Key(a.Bid).CompareTo(Key(b.Bid)));
        storage.HighestPageId = _highestPageId;

        storage.NodeCount = _nodes.Count;
        storage.NodesByType = _nodes.GroupBy(n => n.Nid.Type).ToDictionary(g => g.Key, g => g.Count());
    }

    // Walks a B-tree from its root, checks every page and hands every leaf entry on. A page that cannot be used is
    // noted and left out with all below it.
    private (int Pages, int Depth, bool InOrder) WalkTree(Bref root, PageType type, Action<byte[], int> leaf)
    {
        string tree = type == PageType.Nbt ? "node" : "block";
        int pageSize = _layout.PageSize, trailer = pageSize - _layout.PageTrailerSize;
        int pages = 0, depth = 0;
        bool inOrder = true, anyLeaf = false;
        ulong lastLeafKey = 0;
        var visited = new HashSet<ulong>();
        var pending = new Stack<(Bref Bref, int Level, ulong Key)>();
        pending.Push((root, -1, 0));
        var page = new byte[pageSize];
        while (pending.Count > 0)
        {
            Cancel();
            var (bref, expectedLevel, parentKey) = pending.Pop();
            if (bref.Ib > (ulong)Math.Max(0, _fileLength - pageSize))
            {
                Add("page-outside-file", PstFindingSeverity.Error, PstFindingArea.Structure,
                    $"A page of the {tree} B-tree is said to lie at 0x{bref.Ib:X}, beyond the end of the file.");
                continue;
            }

            long ib = (long)bref.Ib;
            if (!visited.Add(bref.Ib))
            {
                Add("tree-page-twice", PstFindingSeverity.Error, PstFindingArea.Structure,
                    $"The {tree} B-tree reaches the page at 0x{ib:X} twice.", ib);
                continue;
            }

            _reader.ReadRaw(ib, page);
            if (page[trailer] != (byte)type || page[trailer + 1] != (byte)type)
            {
                Add("page-type", PstFindingSeverity.Error, PstFindingArea.Structure,
                    $"Where a page of the {tree} B-tree belongs lies a page of type 0x{page[trailer]:X2}.", ib);
                continue;
            }

            ushort signature = BinaryPrimitives.ReadUInt16LittleEndian(page.AsSpan(trailer + 2));
            uint crc;
            ulong bid;
            if (_layout.Format == PstFormat.Ansi)
            {
                bid = BinaryPrimitives.ReadUInt32LittleEndian(page.AsSpan(trailer + 4));
                crc = BinaryPrimitives.ReadUInt32LittleEndian(page.AsSpan(trailer + 8));
            }
            else
            {
                crc = BinaryPrimitives.ReadUInt32LittleEndian(page.AsSpan(trailer + 4));
                bid = BinaryPrimitives.ReadUInt64LittleEndian(page.AsSpan(trailer + 8));
            }

            if (bid != bref.Bid.Value)
                Add("page-id", PstFindingSeverity.Error, PstFindingArea.Structure,
                    $"The page of the {tree} B-tree at 0x{ib:X} says it is page 0x{bid:X}; the tree refers to it as 0x{bref.Bid.Value:X}.", ib);
            if (signature != Signature.Compute(bref.Ib, bid))
                Add("page-signature", PstFindingSeverity.Error, PstFindingArea.Structure,
                    $"The signature of the page of the {tree} B-tree at 0x{ib:X} does not fit its place and ID.", ib);
            bool crcMatches = Crc.Compute(page.AsSpan(0, trailer)) == crc ||
                (_layout.Format == PstFormat.Ansi && Crc.Compute(page.AsSpan(0, _layout.BtEntriesSize)) == crc);
            if (!crcMatches)
                Add("page-checksum", PstFindingSeverity.Error, PstFindingArea.Structure,
                    $"The page of the {tree} B-tree at 0x{ib:X} does not match its checksum.", ib);

            var meta = page.AsSpan(_layout.BtEntriesSize);
            int count, entrySize, level;
            if (_layout.WideEntryCounts)
            {
                count = BinaryPrimitives.ReadUInt16LittleEndian(meta);
                entrySize = meta[4];
                level = meta[5];
            }
            else
            {
                count = meta[0];
                entrySize = meta[2];
                level = meta[3];
            }

            int leafSize = type == PageType.Nbt ? _layout.NbtEntrySize : _layout.BbtEntrySize;
            int minSize = level > 0 ? _layout.BtEntrySize : leafSize;
            if (entrySize < minSize || (long)count * entrySize > _layout.BtEntriesSize || level > MaxTreeDepth ||
                (expectedLevel >= 0 && level != expectedLevel))
            {
                Add("tree-layout", PstFindingSeverity.Error, PstFindingArea.Structure,
                    $"The page of the {tree} B-tree at 0x{ib:X} claims {count} entries of {entrySize} bytes on level {level}{(expectedLevel >= 0 ? Invariant($", where level {expectedLevel} belongs.") : ".")}", ib);
                continue;
            }

            pages++;
            depth = Math.Max(depth, level + 1);
            if (bid > _highestPageId) _highestPageId = bid;
            Mark(ib, pageSize, $"The page of the {tree} B-tree at 0x{ib:X}");

            ulong previous = 0;
            bool pageInOrder = true;
            for (int i = 0; i < count; i++)
            {
                ulong key = KeyAt(page, i * entrySize, type);
                if ((i > 0 && key <= previous) || (i == 0 && expectedLevel >= 0 && key < parentKey)) pageInOrder = false;
                previous = key;
            }
            if (!pageInOrder)
                Add("tree-order", PstFindingSeverity.Error, PstFindingArea.Structure,
                    $"The keys of the page of the {tree} B-tree at 0x{ib:X} are not in order.", ib);

            if (level == 0)
            {
                for (int i = 0; i < count; i++)
                {
                    ulong key = KeyAt(page, i * entrySize, type);
                    if (anyLeaf && key <= lastLeafKey) inOrder = false;
                    anyLeaf = true;
                    lastLeafKey = key;
                    leaf(page, i * entrySize);
                }
            }
            else
            {
                // Pushed in reverse, so the children come off the stack in the order of their keys.
                for (int i = count - 1; i >= 0; i--)
                    pending.Push((_layout.ReadBref(page.AsSpan(i * entrySize + _layout.BidSize)), level - 1, KeyAt(page, i * entrySize, type)));
            }
        }

        return (pages, depth, inOrder);
    }

    private ulong KeyAt(byte[] page, int offset, PageType type)
    {
        ulong raw = _layout.ReadId(page.AsSpan(offset));
        return type == PageType.Nbt ? (uint)raw : raw & ~Bid.ReservedMask;
    }

    private static ulong Key(Bid bid) => bid.Value & ~Bid.ReservedMask;

    // ---------------------------------------------------------------------------------------------------------------
    // Blocks

    private void ReadBlocks()
    {
        var storage = _report.Storage;
        _references = new int[_blocks.Count];
        int trailerSize = _layout.BlockTrailerSize;
        var buffer = new byte[_layout.BlockSpan(_layout.MaxBlockDataSize)];
        ulong highest = 0;

        for (int i = 0; i < _blocks.Count; i++)
        {
            if ((i & 0xFF) == 0) Cancel();
            var entry = _blocks[i];
            ulong key = Key(entry.Bid);
            if (key > highest) highest = key;
            storage.BlockCount++;
            if (entry.Bid.IsInternal) storage.InternalBlockCount++;
            else storage.DataBlockCount++;
            if (entry.IsCompressed) storage.CompressedBlockCount++;
            storage.StoredBytes += entry.StoredSize;
            storage.DataBytes += entry.Size;

            if (entry.StoredSize <= 0 || entry.StoredSize > _layout.MaxBlockDataSize || entry.Size > _layout.MaxBlockDataSize ||
                (entry.IsCompressed && !_layout.HasCompressedBlocks))
            {
                Add("block-size", PstFindingSeverity.Error, PstFindingArea.Structure,
                    $"Block 0x{key:X} is said to hold {entry.StoredSize} bytes ({entry.Size} unpacked), which no block can.", entry.Offset);
                continue;
            }

            int span = (int)_layout.BlockSpan(entry.StoredSize);
            if (entry.Offset < 0 || entry.Offset % _layout.BlockAlignment != 0 || entry.Offset > _fileLength - span)
            {
                Add("block-outside-file", PstFindingSeverity.Error, PstFindingArea.Structure,
                    $"Block 0x{key:X} is said to lie at 0x{entry.Offset:X}, which is beyond the end of the file or off the grid of the format.");
                continue;
            }

            Mark(entry.Offset, span, $"Block 0x{key:X}");
            bool intact = true;
            if (_options.CheckBlocks)
            {
                _reader.ReadRaw(entry.Offset, buffer.AsSpan(0, span));
                intact = CheckBlock(entry, key, buffer.AsSpan(0, entry.StoredSize), buffer.AsSpan(span - trailerSize, trailerSize));
                storage.BlocksChecked++;
            }

            if (!entry.Bid.IsInternal) continue;
            try
            {
                // A list of blocks is stored as it is, unless the file compresses its blocks.
                byte[] list = _options.CheckBlocks && !entry.IsCompressed && intact
                    ? buffer.AsSpan(0, entry.StoredSize).ToArray()
                    : _reader.ReadBlock(entry);
                ReadList(list, key, entry.Offset);
            }
            catch (PstFormatException ex)
            {
                Add("block-list", PstFindingSeverity.Error, PstFindingArea.Structure,
                    $"The list of blocks in block 0x{key:X} cannot be read: {ex.Message}", entry.Offset);
            }
        }

        storage.HighestBlockId = highest;
        foreach (var node in _nodes)
        {
            Refer(node.DataBid.Value, node.Nid, 0);
            Refer(node.SubnodeBid.Value, node.Nid, 0);
        }

        FindSubnodeLoops();

        for (int i = 0; i < _blocks.Count; i++)
        {
            var entry = _blocks[i];
            int references = _references[i];
            if (references == 0)
            {
                storage.UnreferencedBlockCount++;
                storage.UnreferencedBlockBytes += entry.StoredSize;
                Add("block-unreferenced", PstFindingSeverity.Notice, PstFindingArea.Structure,
                    $"Nothing refers to block 0x{Key(entry.Bid):X} ({entry.StoredSize:N0} bytes).", entry.Offset);
            }
            else if (entry.RefCount != references + 1)
            {
                Add("block-reference-count", PstFindingSeverity.Warning, PstFindingArea.Structure,
                    $"Block 0x{Key(entry.Bid):X} counts {entry.RefCount - 1} references; {references} refer to it.", entry.Offset);
            }
        }
    }

    // BLOCKTRAILER (MS-PST 2.2.2.8.1): cb, wSig, then dwCRC and bid (Unicode) or bid and dwCRC (ANSI).
    private bool CheckBlock(BlockEntry entry, ulong key, ReadOnlySpan<byte> stored, ReadOnlySpan<byte> trailer)
    {
        int cb = BinaryPrimitives.ReadUInt16LittleEndian(trailer);
        ushort signature = BinaryPrimitives.ReadUInt16LittleEndian(trailer.Slice(2));
        uint crc;
        ulong bid;
        if (_layout.Format == PstFormat.Ansi)
        {
            bid = BinaryPrimitives.ReadUInt32LittleEndian(trailer.Slice(4));
            crc = BinaryPrimitives.ReadUInt32LittleEndian(trailer.Slice(8));
        }
        else
        {
            crc = BinaryPrimitives.ReadUInt32LittleEndian(trailer.Slice(4));
            bid = BinaryPrimitives.ReadUInt64LittleEndian(trailer.Slice(8));
        }

        bool intact = true;
        if ((bid & ~Bid.ReservedMask) != key)
        {
            Add("block-id", PstFindingSeverity.Error, PstFindingArea.Structure,
                $"Where block 0x{key:X} belongs lies a block that says it is 0x{bid:X}.", entry.Offset);
            intact = false;
        }
        else if (cb != entry.StoredSize)
        {
            Add("block-size", PstFindingSeverity.Error, PstFindingArea.Structure,
                $"Block 0x{key:X} says it holds {cb} bytes; the block B-tree says {entry.StoredSize}.", entry.Offset);
            intact = false;
        }

        if (signature != Signature.Compute((ulong)entry.Offset, bid))
        {
            Add("block-signature", PstFindingSeverity.Error, PstFindingArea.Structure,
                $"The signature of block 0x{key:X} does not fit its place and ID.", entry.Offset);
            intact = false;
        }

        if (Crc.Compute(stored) != crc)
        {
            Add("block-checksum", PstFindingSeverity.Error, PstFindingArea.Structure,
                $"Block 0x{key:X} ({entry.StoredSize:N0} bytes) does not match its checksum.", entry.Offset);
            intact = false;
        }

        return intact;
    }

    // XBLOCK and XXBLOCK list the blocks of a node's data, SLBLOCK and SIBLOCK those of its subnodes
    // (MS-PST 2.2.2.8.3.2, 2.2.2.8.3.3).
    private void ReadList(byte[] data, ulong from, long offset)
    {
        int w = _layout.BidSize;
        if (data.Length < 8)
        {
            Add("block-list", PstFindingSeverity.Error, PstFindingArea.Structure, $"Block 0x{from:X} is too short for a list of blocks.", offset);
            return;
        }

        int count = BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(2));
        int start, size;
        switch (data[0], data[1])
        {
            case (0x01, 1 or 2):
                start = 8;
                size = w;
                break;
            case (0x02, 0):
                start = _layout.SubnodeHeaderSize;
                size = _layout.SlEntrySize;
                break;
            case (0x02, 1):
                start = _layout.SubnodeHeaderSize;
                size = _layout.SiEntrySize;
                break;
            default:
                Add("block-list", PstFindingSeverity.Error, PstFindingArea.Structure,
                    $"Block 0x{from:X} is marked as a list of blocks, and is of the unknown kind {data[0]}/{data[1]}.", offset);
                return;
        }

        if (start + (long)count * size > data.Length)
        {
            Add("block-list", PstFindingSeverity.Error, PstFindingArea.Structure,
                $"Block 0x{from:X} claims to list {count} entries, more than it has room for.", offset);
            return;
        }

        for (int i = 0; i < count; i++)
        {
            var entry = data.AsSpan(start + i * size);
            if (data[0] == 0x01)
            {
                Refer(_layout.ReadId(entry), null, from);
            }
            else
            {
                ulong id = _layout.ReadId(entry.Slice(w));
                Refer(id, null, from);
                if (data[1] == 0)
                {
                    id = _layout.ReadId(entry.Slice(2 * w));
                    Refer(id, null, from);
                }

                if ((id & Bid.InternalMask) != 0) LeadsTo(from, id & ~Bid.ReservedMask);
            }
        }
    }

    private void LeadsTo(ulong list, ulong next)
    {
        if (!_subnodeLists.TryGetValue(list, out var lists)) _subnodeLists[list] = lists = new List<ulong>();
        lists.Add(next);
    }

    // A list of subnodes that leads back to itself holds a message attached, through its attachments, to itself: a
    // reader that follows the attachments never comes to an end. Each such loop is found once, where it closes.
    private void FindSubnodeLoops()
    {
        var state = new Dictionary<ulong, bool>(); // false: on the path being followed; true: done
        var path = new Stack<(ulong List, int Next)>();
        foreach (ulong root in _subnodeLists.Keys)
        {
            if (state.ContainsKey(root)) continue;
            state[root] = false;
            path.Push((root, 0));
            while (path.Count > 0)
            {
                var (list, next) = path.Pop();
                var lists = _subnodeLists.GetValueOrDefault(list);
                if (lists is null || next >= lists.Count)
                {
                    state[list] = true;
                    continue;
                }

                path.Push((list, next + 1));
                ulong to = lists[next];
                if (!state.TryGetValue(to, out bool done))
                {
                    state[to] = false;
                    path.Push((to, 0));
                }
                else if (!done)
                {
                    Add("subnode-loop", PstFindingSeverity.Error, PstFindingArea.Structure,
                        $"The list of subnodes in block 0x{list:X} leads back to block 0x{to:X}, which leads to it: a message is attached to itself.");
                }
            }
        }
    }

    private void Refer(ulong bid, Nid? fromNode, ulong fromBlock)
    {
        if (bid == 0) return;
        int index = FindBlock(bid & ~Bid.ReservedMask);
        if (index >= 0)
        {
            _references[index]++;
            return;
        }

        string from = fromNode is { } nid ? $"Node 0x{nid.Value:X}" : $"Block 0x{fromBlock:X}";
        Add("block-missing", PstFindingSeverity.Error, PstFindingArea.Structure,
            $"{from} refers to block 0x{bid:X}, which the block B-tree does not list.");
    }

    private int FindBlock(ulong key)
    {
        int lo = 0, hi = _blocks.Count - 1;
        while (lo <= hi)
        {
            int mid = (lo + hi) >>> 1;
            ulong k = Key(_blocks[mid].Bid);
            if (k == key) return mid;
            if (k < key) lo = mid + 1;
            else hi = mid - 1;
        }
        return -1;
    }

    // ---------------------------------------------------------------------------------------------------------------
    // Counters

    // The header hands out the IDs of blocks, pages and nodes; each counter must lie above everything in use.
    private void CheckCounters()
    {
        var h = _reader.Header;
        var storage = _report.Storage;
        if (_blocks.Count > 0 && (storage.HighestBlockId >> 2) >= (h.BidNextB >> 2))
            Add("block-counter-behind", PstFindingSeverity.Warning, PstFindingArea.Header,
                $"The header gives 0x{h.BidNextB:X} as the next block ID; block 0x{storage.HighestBlockId:X} is in use.");

        foreach (var group in _nodes.GroupBy(n => n.Nid.Type))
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

    // ---------------------------------------------------------------------------------------------------------------
    // Content

    private sealed class FolderInfo
    {
        public FolderInfo(NodeEntry node) => Node = node;
        public NodeEntry Node { get; }
        public string Name = "?";
        public string? Path;
        public int Count;
        public int Unread;
        public bool Read;
        public bool HomePage;
        public HashSet<uint> Listed = new HashSet<uint>();
        // The folders whose node names this one as their parent, in the order of the folders.
        public readonly List<FolderInfo> Children = new List<FolderInfo>();
        public PstReportFolder? Report;
    }

    private void ReadContent()
    {
        var content = new PstReportContent();
        _report.Content = content;
        var nodes = new Dictionary<uint, NodeEntry>(_nodes.Count);
        foreach (var node in _nodes) nodes[node.Nid.Value] = node;
        var encoding = _reader.Options.AnsiEncoding;

        ReadStore(content, nodes);
        try
        {
            content.NamedPropertyCount = _pst.NamedProperties.Count;
            if (_pst.NamedProperties.TryGetId(PropertyName.FromLid(PropertySets.Common, ReminderFileParameter), out ushort id))
                _reminderFile = id;
        }
        catch (Exception ex) when (IsDamage(ex))
        {
            Add("named-properties-unreadable", PstFindingSeverity.Error, PstFindingArea.Content,
                $"The map of the named properties cannot be read: {ex.Message}");
        }

        // The folders, from the node B-tree: also those no other folder lists.
        var folders = new Dictionary<uint, FolderInfo>();
        foreach (var node in _nodes)
        {
            if (node.Nid.Type is not (NidType.NormalFolder or NidType.SearchFolder)) continue;
            Cancel();
            var folder = new FolderInfo(node);
            folders[node.Nid.Value] = folder;
            try
            {
                var pc = PropertyContext.Read(_reader.OpenNode(node));
                folder.Name = NameOf(Find(pc, PropertyTags.DisplayName), encoding);
                folder.Count = ValueReader.Int32(Find(pc, PropertyTags.ContentCount)) ?? 0;
                folder.Unread = ValueReader.Int32(Find(pc, PropertyTags.ContentUnreadCount)) ?? 0;
                folder.HomePage = pc.Contains(FolderWebViewInfo);
                folder.Read = true;
            }
            catch (Exception ex) when (IsDamage(ex))
            {
                Add("folder-unreadable", PstFindingSeverity.Error, PstFindingArea.Content,
                    $"The folder 0x{node.Nid.Value:X} cannot be read: {ex.Message}");
            }
        }

        foreach (var folder in folders.Values)
        {
            Cancel();
            PathOf(folder, folders, 0);
            // Grouped once, so that each folder's subfolders are compared with what it lists without going through
            // all folders for each of them.
            if (folder.Node.ParentNid != folder.Node.Nid && folders.TryGetValue(folder.Node.ParentNid.Value, out var parent))
                parent.Children.Add(folder);
        }
        foreach (var folder in folders.Values.OrderBy(f => f.Path, StringComparer.Ordinal))
        {
            Cancel();
            ReadFolder(folder, folders, nodes, content, encoding);
        }

        content.Folders = folders.Values.Select(f => f.Report!).OrderBy(f => f.Path, StringComparer.Ordinal).ToList();
        content.FolderCount = folders.Values.Count(f => f.Node.Nid.Type == NidType.NormalFolder);
        content.SearchFolderCount = folders.Count - content.FolderCount;

        // The messages, from the node B-tree: also those no folder lists.
        DateTime now = DateTime.UtcNow;
        foreach (var node in _nodes)
        {
            if (node.Nid.Type == NidType.AssocMessage) content.AssociatedMessageCount++;
            if (node.Nid.Type != NidType.NormalMessage) continue;
            content.MessageCount++;
            if ((content.MessageCount & 0xFF) == 0) Cancel();
            string where;
            if (!folders.TryGetValue(node.ParentNid.Value, out var parent))
            {
                where = $"0x{node.ParentNid.Value:X}";
                Add("message-without-folder", PstFindingSeverity.Warning, PstFindingArea.Content,
                    $"Message 0x{node.Nid.Value:X} belongs to folder 0x{node.ParentNid.Value:X}, which the file does not have.");
            }
            else
            {
                where = $"'{parent.Path}'";
                if (parent.Node.Nid.Type == NidType.NormalFolder && !parent.Listed.Contains(node.Nid.Value))
                {
                    content.MessagesNotListed++;
                    Add("message-not-listed", PstFindingSeverity.Warning, PstFindingArea.Content,
                        $"Message 0x{node.Nid.Value:X} is in the file as a message of the folder {where}, which does not list it.");
                }
            }

            if (_options.ReadMessages) ReadMessage(node, where, content, now);
        }
    }

    private void ReadStore(PstReportContent content, Dictionary<uint, NodeEntry> nodes)
    {
        if (!nodes.ContainsKey(Nid.MessageStore.Value))
        {
            Add("store-missing", PstFindingSeverity.Error, PstFindingArea.Content, $"The file has no message store.");
            return;
        }

        try
        {
            var store = _pst.Store;
            content.StoreName = NameOf(Find(store.Properties, PropertyTags.DisplayName), store.AnsiEncoding);
            if (ValueReader.Binary(Find(store.Properties, PropertyTags.RecordKey)) is { } key)
                content.StoreKey = Convert.ToHexString(key);
            content.HasPassword = (ValueReader.Int32(Find(store.Properties, PropertyTags.PstPassword)) ?? 0) != 0;
            if (content.HasPassword)
                Add("store-password", PstFindingSeverity.Information, PstFindingArea.Content, $"The store has a password.");
        }
        catch (Exception ex) when (IsDamage(ex))
        {
            Add("store-unreadable", PstFindingSeverity.Error, PstFindingArea.Content, $"The message store cannot be read: {ex.Message}");
        }
    }

    private static string PathOf(FolderInfo folder, Dictionary<uint, FolderInfo> folders, int depth)
    {
        if (folder.Path != null) return folder.Path;
        uint parent = folder.Node.ParentNid.Value;
        if (folder.Node.Nid == Nid.RootFolder || parent == folder.Node.Nid.Value) return folder.Path = string.Empty;
        // A chain of parents that does not end is cut; so is one that leads out of the file.
        if (depth > 256 || !folders.TryGetValue(parent, out var parentFolder)) return folder.Path = "?/" + folder.Name;
        folder.Path = "?"; // seen: a folder that is its own ancestor ends here
        string above = PathOf(parentFolder, folders, depth + 1);
        string path = above.Length == 0 ? folder.Name : above + "/" + folder.Name;
        if (path.Length > MaxPathLength)
        {
            int start = path.Length - (MaxPathLength - 1);
            if (char.IsLowSurrogate(path[start])) start++;
            path = string.Concat("\u2026", path.AsSpan(start));
        }
        return folder.Path = path;
    }

    private static string NameOf(PropertyValue? value, System.Text.Encoding encoding)
    {
        if (value == null || value.Type is not (PropertyType.String or PropertyType.String8)) return string.Empty;
        string name = value.GetString(encoding, MaxNameLength, out bool cut);
        if (!cut) return name;
        int keep = Math.Min(name.Length, MaxNameLength - 1);
        if (char.IsHighSurrogate(name[keep - 1])) keep--;
        return string.Concat(name.AsSpan(0, keep), "\u2026");
    }

    private void ReadFolder(FolderInfo folder, Dictionary<uint, FolderInfo> folders, Dictionary<uint, NodeEntry> nodes,
        PstReportContent content, System.Text.Encoding encoding)
    {
        var nid = folder.Node.Nid;
        bool search = nid.Type == NidType.SearchFolder;
        string name = $"'{folder.Path}'";
        var report = new PstReportFolder(folder.Path!, nid);
        folder.Report = report;

        if (nid != Nid.RootFolder && !folders.ContainsKey(folder.Node.ParentNid.Value))
            Add("folder-without-parent", PstFindingSeverity.Warning, PstFindingArea.Content,
                $"The folder {name} (0x{nid.Value:X}) belongs to folder 0x{folder.Node.ParentNid.Value:X}, which the file does not have.");
        if (folder.HomePage)
            Add("folder-home-page", PstFindingSeverity.Notice, PstFindingArea.Content,
                $"The folder {name} has a home page (PR_FOLDER_WEBVIEWINFO).");

        var tableNid = new Nid(search ? NidType.SearchContentsTable : NidType.ContentsTable, nid.Index);
        if (nodes.TryGetValue(tableNid.Value, out var tableNode))
        {
            // A row whose values cannot be read still names its message: it is counted, and the message is listed.
            int rowsDamaged = 0;
            string? rowDamage = null;
            try
            {
                foreach (var row in TableContext.Read(_reader.OpenNode(tableNode)).Rows)
                {
                    uint id = row.RowId;
                    report.MessageCount++;
                    if ((report.MessageCount & 0xFF) == 0) Cancel();
                    var flags = PstMessageFlags.Read;
                    long size = 0;
                    DateTime? time = null;
                    string messageClass = "(none)";
                    try
                    {
                        flags = (PstMessageFlags?)ValueReader.Int32(Cell(row, PropertyTags.MessageFlags)) ?? PstMessageFlags.Read;
                        size = ValueReader.Int64(Cell(row, PropertyTags.MessageSize)) ?? 0;
                        time = ValueReader.Time(Cell(row, PropertyTags.MessageDeliveryTime)) ?? ValueReader.Time(Cell(row, PropertyTags.ClientSubmitTime));
                        if (!search)
                        {
                            messageClass = NameOf(Cell(row, PropertyTags.MessageClass), encoding);
                            if (messageClass.Length == 0) messageClass = "(none)";
                        }
                    }
                    catch (Exception ex) when (IsDamage(ex))
                    {
                        if (rowsDamaged++ == 0) rowDamage = $"message 0x{id:X}: {ex.Message}";
                    }
                    if ((flags & PstMessageFlags.Read) == 0) report.UnreadCount++;
                    report.MessageBytes += Math.Max(0, size);
                    if (time is { } t && t.Year > 1601)
                    {
                        if (report.Earliest == null || t < report.Earliest) report.Earliest = t;
                        if (report.Latest == null || t > report.Latest) report.Latest = t;
                    }

                    if (!nodes.TryGetValue(id, out var message))
                    {
                        if (search)
                            Add("search-folder-stale", PstFindingSeverity.Information, PstFindingArea.Content,
                                $"The search folder {name} lists message 0x{id:X}, which the file does not have.");
                        else
                            Add("row-without-message", PstFindingSeverity.Warning, PstFindingArea.Content,
                                $"The folder {name} lists message 0x{id:X}, which the file does not have.");
                        continue;
                    }

                    if (search) continue;
                    folder.Listed.Add(id);
                    if (message.ParentNid != nid)
                        Add("message-in-other-folder", PstFindingSeverity.Warning, PstFindingArea.Content,
                            $"The folder {name} lists message 0x{id:X}, which belongs to folder 0x{message.ParentNid.Value:X}.");
                    if ((flags & PstMessageFlags.HasAttachments) != 0) content.MessagesWithAttachments++;
                    var byClass = (Dictionary<string, int>)content.MessagesByClass;
                    if (!byClass.ContainsKey(messageClass) && byClass.Count >= MaxClasses) messageClass = "(other)";
                    byClass[messageClass] = byClass.GetValueOrDefault(messageClass) + 1;
                }
            }
            catch (Exception ex) when (IsDamage(ex))
            {
                Add("table-unreadable", PstFindingSeverity.Error, PstFindingArea.Content,
                    $"The list of the messages of the folder {name} cannot be read to its end: {ex.Message}");
            }
            if (rowsDamaged > 0)
                Add("row-unreadable", PstFindingSeverity.Warning, PstFindingArea.Content,
                    $"The list of the messages of the folder {name} has {rowsDamaged:N0} {(rowsDamaged == 1 ? "row" : "rows")} whose values cannot be read, first {rowDamage}");

            if (folder.Read && report.MessageCount != folder.Count)
                Add("folder-count", PstFindingSeverity.Warning, PstFindingArea.Content,
                    $"The folder {name} counts {folder.Count:N0} messages; its list has {report.MessageCount:N0}.");
            else if (folder.Read && report.UnreadCount != folder.Unread)
                Add("folder-unread-count", PstFindingSeverity.Notice, PstFindingArea.Content,
                    $"The folder {name} counts {folder.Unread:N0} unread messages; its list has {report.UnreadCount:N0}.");
        }
        else if (folder.Read && folder.Count != 0)
        {
            Add("folder-count", PstFindingSeverity.Warning, PstFindingArea.Content,
                $"The folder {name} counts {folder.Count:N0} messages and has no list of them.");
        }

        if (!search)
        {
            content.UnreadCount += report.UnreadCount;
            content.MessageBytes += report.MessageBytes;
            if (report.Earliest is { } earliest && (content.Earliest == null || earliest < content.Earliest)) content.Earliest = earliest;
            if (report.Latest is { } latest && (content.Latest == null || latest > content.Latest)) content.Latest = latest;
        }

        if (nodes.TryGetValue(new Nid(NidType.AssocContentsTable, nid.Index).Value, out var associated))
        {
            // Outlook finds the rules and forms of a folder by the class of its associated messages, in this list.
            int rules = 0, forms = 0;
            try
            {
                var table = TableContext.Read(_reader.OpenNode(associated));
                report.AssociatedCount = table.RowCount;
                foreach (var row in table.Rows)
                {
                    string messageClass = NameOf(Cell(row, PropertyTags.MessageClass), encoding);
                    if (IsRuleClass(messageClass)) rules++;
                    else if (messageClass.Equals(FormsClass, StringComparison.OrdinalIgnoreCase)) forms++;
                }
            }
            catch (Exception ex) when (IsDamage(ex))
            {
                Add("table-unreadable", PstFindingSeverity.Error, PstFindingArea.Content,
                    $"The list of the associated messages of the folder {name} cannot be read: {ex.Message}");
            }
            if (rules > 0)
                Add("folder-rules", PstFindingSeverity.Information, PstFindingArea.Content,
                    $"The folder {name} holds {rules:N0} {(rules == 1 ? "rule" : "rules")}.");
            if (forms > 0)
                Add("folder-forms", PstFindingSeverity.Notice, PstFindingArea.Content,
                    $"The folder {name} holds {forms:N0} {(forms == 1 ? "description" : "descriptions")} of custom forms.");
        }

        if (search || !nodes.TryGetValue(new Nid(NidType.HierarchyTable, nid.Index).Value, out var hierarchy)) return;
        try
        {
            var listed = new HashSet<uint>();
            foreach (var row in TableContext.Read(_reader.OpenNode(hierarchy)).Rows) listed.Add(row.RowId);
            foreach (var child in folder.Children)
            {
                if (!listed.Remove(child.Node.Nid.Value))
                    Add("folder-not-listed", PstFindingSeverity.Warning, PstFindingArea.Content,
                        $"The folder '{child.Path}' (0x{child.Node.Nid.Value:X}) is in the file as a folder of {name}, which does not list it.");
            }

            foreach (uint id in listed)
                Add("row-without-folder", PstFindingSeverity.Warning, PstFindingArea.Content,
                    $"The folder {name} lists the folder 0x{id:X}, which is not below it{(folders.ContainsKey(id) ? "." : ": the file does not have it.")}");
        }
        catch (Exception ex) when (IsDamage(ex))
        {
            Add("table-unreadable", PstFindingSeverity.Error, PstFindingArea.Content,
                $"The list of the folders of the folder {name} cannot be read: {ex.Message}");
        }
    }

    // The classes of the associated messages that hold rules: those of the server (MS-OXORULE 2.2.4, 2.2.6) and the
    // one in which Outlook keeps the rules it runs itself.
    private static bool IsRuleClass(string messageClass) =>
        messageClass.Equals("IPM.Rule.Version2.Message", StringComparison.OrdinalIgnoreCase)
        || messageClass.Equals("IPM.ExtendedRule.Message", StringComparison.OrdinalIgnoreCase)
        || messageClass.Equals("IPM.RuleOrganizer", StringComparison.OrdinalIgnoreCase);

    private void ReadMessage(NodeEntry node, string where, PstReportContent content, DateTime now)
    {
        Node messageNode;
        try
        {
            messageNode = _reader.OpenNode(node);
            var pc = PropertyContext.Read(messageNode);
            content.MessagesRead++;
            var created = ValueReader.Time(Find(pc, PropertyTags.CreationTime));
            var modified = ValueReader.Time(Find(pc, PropertyTags.LastModificationTime));
            var delivered = ValueReader.Time(Find(pc, PropertyTags.MessageDeliveryTime));
            var submitted = ValueReader.Time(Find(pc, PropertyTags.ClientSubmitTime));
            if (modified is { } m && m.Year > 1601 && (content.LastModification == null || m > content.LastModification))
                content.LastModification = m;

            if (created is { } c && modified is { } changed && c.Year > 1601 && changed.Year > 1601 && changed < c.AddMinutes(-1))
                Add("message-times", PstFindingSeverity.Notice, PstFindingArea.Content,
                    $"Message 0x{node.Nid.Value:X} in {where} was last changed at {changed:u}, before it was created at {c:u}.");

            DateTime limit = now.AddDays(1);
            foreach (var time in new[] { created, modified, delivered, submitted })
            {
                if (time is not { } t || t <= limit) continue;
                Add("message-in-future", PstFindingSeverity.Notice, PstFindingArea.Content,
                    $"Message 0x{node.Nid.Value:X} in {where} carries the time {t:u}, which has not come yet.");
                break;
            }

            // CVE-2023-23397: the sound of a reminder, which Outlook plays when it is due.
            if (_reminderFile != 0 && NameOf(Find(pc, _reminderFile), _reader.Options.AnsiEncoding) is { Length: > 0 } sound && IsRemote(sound))
                Add("reminder-sound-remote", PstFindingSeverity.Warning, PstFindingArea.Content,
                    $"Message 0x{node.Nid.Value:X} in {where} plays the sound of its reminder from '{sound}'.");
        }
        catch (Exception ex) when (IsDamage(ex))
        {
            content.MessagesUnreadable++;
            Add("message-unreadable", PstFindingSeverity.Error, PstFindingArea.Content,
                $"Message 0x{node.Nid.Value:X} in {where} cannot be read: {ex.Message}");
            return;
        }

        ReadAttachments(node, messageNode, where);
    }

    // The attachments of a message, for names that mislead and for files they only refer to. Only those of the message
    // itself: the attachments of a message attached to it are not looked at.
    private void ReadAttachments(NodeEntry node, Node messageNode, string where)
    {
        var encoding = _reader.Options.AnsiEncoding;
        try
        {
            if (!messageNode.TryGetSubnode(Nid.AttachmentTable, out var tableNode)) return;
            foreach (var row in TableContext.Read(tableNode).Rows)
            {
                var nid = new Nid(row.RowId);
                if (!messageNode.TryGetSubnode(nid, out var attachmentNode))
                {
                    Add("attachment-unreadable", PstFindingSeverity.Error, PstFindingArea.Content,
                        $"Message 0x{node.Nid.Value:X} in {where} lists attachment 0x{nid.Value:X}, which it does not have.");
                    continue;
                }

                var pc = PropertyContext.Read(attachmentNode);
                string attachment = $"Attachment 0x{nid.Value:X} of message 0x{node.Nid.Value:X} in {where}";
                int method = ValueReader.Int32(Find(pc, PropertyTags.AttachMethod)) ?? 0;
                string fileName = NameOf(Find(pc, PropertyTags.AttachLongFilename), encoding);
                if (fileName.Length == 0) fileName = NameOf(Find(pc, PropertyTags.AttachFilename), encoding);
                string displayName = NameOf(Find(pc, PropertyTags.DisplayName), encoding);
                // The name of an attached message is its subject, in which a slash is no path.
                if (AttachmentNames.IsSuspicious(fileName) || displayName.Any(AttachmentNames.IsHidden))
                    Add("attachment-name", PstFindingSeverity.Warning, PstFindingArea.Content,
                        $"{attachment} is named '{(AttachmentNames.IsSuspicious(fileName) ? fileName : displayName)}'.");

                // By reference (2), by reference to be resolved (3), by reference only (4): a path in place of the
                // content. By web reference (7) is how Outlook attaches a link to a file in the cloud, by its URL.
                string path = NameOf(Find(pc, AttachLongPathname), encoding);
                if (path.Length == 0) path = NameOf(Find(pc, AttachPathname), encoding);
                if (path.Length > 0 && (method is 2 or 3 or 4 || (method == 7 && !IsWeb(path))))
                    Add("attachment-by-reference", PstFindingSeverity.Warning, PstFindingArea.Content,
                        $"{attachment} refers to the file '{path}'{(IsRemote(path) ? ", on another machine" : "")}.");
            }
        }
        catch (Exception ex) when (IsDamage(ex))
        {
            Add("attachment-unreadable", PstFindingSeverity.Error, PstFindingArea.Content,
                $"The attachments of message 0x{node.Nid.Value:X} in {where} cannot be read: {ex.Message}");
        }
    }

    // A path to a file on another machine: a UNC path (\\server\share, with either slash) or a URL, which Windows
    // follows without asking, and to which it may send the credentials of the user.
    private static bool IsRemote(string path)
    {
        var text = path.AsSpan().TrimStart();
        if (text.Length >= 2 && text[0] is '\\' or '/' && text[1] is '\\' or '/') return true;
        return text.StartsWith("file:", StringComparison.OrdinalIgnoreCase) || text.Contains("://", StringComparison.Ordinal);
    }

    private static bool IsWeb(string path)
    {
        var text = path.AsSpan().TrimStart();
        return text.StartsWith("https://", StringComparison.OrdinalIgnoreCase) || text.StartsWith("http://", StringComparison.OrdinalIgnoreCase);
    }

    private static PropertyValue? Find(PropertyContext pc, ushort id) => pc.TryGetValue(id, out var value) ? value : null;

    private static PropertyValue? Cell(TableRow row, ushort id) => row.TryGetValue(id, out var value) ? value : null;

    // What reading a damaged part throws. The reader keeps to PstFormatException and PstValueTooLargeException when
    // it checks checksums; the report reads without, so that a part whose checksum is wrong is still looked at, and
    // then takes whatever comes of it as damage.
    private static bool IsDamage(Exception ex) => ex is not OperationCanceledException and not OutOfMemoryException;

    private static string Sentence(string message) => message.EndsWith('.') ? message : message + ".";

    // ---------------------------------------------------------------------------------------------------------------
    // Hash

    private void ComputeHash()
    {
        using var hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        var buffer = new byte[1 << 20];
        for (long at = 0; at < _fileLength; at += buffer.Length)
        {
            Cancel();
            var chunk = buffer.AsSpan(0, (int)Math.Min(buffer.Length, _fileLength - at));
            _reader.ReadRaw(at, chunk);
            hash.AppendData(chunk);
        }

        _report.Sha256 = Convert.ToHexString(hash.GetHashAndReset());
    }

    // ---------------------------------------------------------------------------------------------------------------
    // What the findings mean

    private static class Meanings
    {
        private static readonly Dictionary<string, string> All = new Dictionary<string, string>(StringComparer.Ordinal)
        {
            ["report-incomplete"] = "A part of the file is damaged so that what depends on it could not be looked at. The values of that part are incomplete.",
            ["header-checksum"] = "The header was changed without its checksum, or was damaged. Outlook refuses such a file. A header edited by hand, for instance to point to an older state of the file, shows this unless the checksum was recomputed.",
            ["header-values"] = "A field Outlook always writes the same way holds another value: the file was written or changed by other software.",
            ["file-truncated"] = "The end of the file is missing: a copy or download that was cut off, or a file cut by hand. What lay there cannot be read.",
            ["file-trailing-data"] = "Outlook ends the file where the header says. Bytes after that are not part of the store and no reader shows them: they were appended, by a faulty tool, by a transfer that padded the file, or to carry data along with it.",
            ["maps-not-valid"] = "Outlook marks the maps so while it works on the file and when it could not close it in order (a crash, a copy taken while Outlook was open). It rebuilds them when it next opens the file. What the maps say was not compared.",
            ["space-not-checked"] = "Not a fault of the file: this part of the report does not cover its format.",
            ["space-overlap"] = "Two parts of the file claim the same bytes, so one of them holds what belongs to the other. This is damage; a block copied over another by hand shows it too.",
            ["map-missing"] = "An allocation map was overwritten or the file was cut and joined. Outlook repairs the maps, but cannot tell what else lay there.",
            ["map-checksum"] = "The allocation map was changed without its checksum, or was damaged.",
            ["space-free-in-use"] = "The maps would let Outlook write new data over data that is in use. A file left so by a crash or by software that writes blocks without marking them.",
            ["space-without-owner"] = "Space set aside that nothing in the file uses. Writers leave some where they align what follows, and Outlook leaves some behind after a crash; where it holds data, it is also a place for data that no reader shows.",
            ["free-count"] = "The header and the maps were not written together: the file was not closed in order, or was written by software that does not keep the count.",
            ["free-space-holds-data"] = "Outlook does not clear the space it frees. What was deleted or changed is still there until it is written over, and can be recovered with the right tools: compacting the file in Outlook removes it.",
            ["page-outside-file"] = "A B-tree refers to a page that is not there: the file is cut off, or the reference was damaged or changed.",
            ["tree-page-twice"] = "A B-tree page is referred to from two places, which no B-tree does: the tree is damaged.",
            ["page-type"] = "A page of the B-tree was overwritten by something else, or the reference to it was changed.",
            ["page-id"] = "The page at this place is not the one the tree means: it was moved, or replaced by another page, for instance an older copy of it.",
            ["page-signature"] = "The signature is computed from where the page lies and what its ID is. A page copied from another place or another file does not fit.",
            ["page-checksum"] = "The page was changed without its checksum, or was damaged. Outlook's own writes always keep the checksum; a hex editor does not.",
            ["tree-layout"] = "The page does not describe itself as a page of this tree can: it is damaged.",
            ["tree-order"] = "A B-tree keeps its keys in order. Where they are not, entries can be hidden from a search for them: a damaged or hand-built tree.",
            ["block-size"] = "The block B-tree and the block disagree on its size, or the size is impossible: the entry or the block was damaged or changed.",
            ["block-outside-file"] = "The block B-tree refers to a block that is not there: the file is cut off, or the entry was damaged or changed.",
            ["block-id"] = "The block at this place is not the one the tree means: it was overwritten or replaced by another block.",
            ["block-signature"] = "The signature is computed from where the block lies and what its ID is. A block copied from another place or another file does not fit.",
            ["block-checksum"] = "The content of the block was changed without its checksum, or was damaged: a failing disk, a broken transfer, or a change with a hex editor. Outlook's own writes always keep the checksum. What the block holds (part of a message, an attachment, a table) cannot be trusted.",
            ["block-list"] = "A block that lists other blocks is damaged: the data of a node cannot be put together.",
            ["subnode-loop"] = "The subnodes of a message lead back to a message they belong to, so the message is attached to itself, at no end of depth. Outlook does not write this; damage or a file put together by hand does. Readers that follow attachments without a limit never finish; this library stops after 64 levels.",
            ["block-missing"] = "Something refers to a block the file does not have: the data it stands for is lost, or the block was taken out of the block B-tree.",
            ["block-unreferenced"] = "A block that belongs to nothing. Outlook frees a block some time after the last reference to it goes, so files it wrote have a few; more are left by a crash or by software that deletes without freeing. Such a block can hold what was deleted, or data that was put there and that no reader shows.",
            ["block-reference-count"] = "The count kept with the block and the references to it disagree. With too low a count Outlook can free a block that is still in use; a sign of a file not closed in order or written by other software.",
            ["block-counter-behind"] = "The counter must be above every ID in use, or the next block written gets the ID of an existing one. It lags when the header is older than the rest of the file (a header put back from an earlier copy) or was written by faulty software.",
            ["node-counter-behind"] = "The counter must be above every ID in use, or the next item made gets the ID of an existing one. It lags when the header is older than the rest of the file or was written by faulty software.",
            ["store-missing"] = "The node every store starts from is not there: the file cannot be opened as a mailbox.",
            ["store-unreadable"] = "The node every store starts from is damaged.",
            ["store-password"] = "The password protects nothing: the file holds only a checksum of it and is not encrypted with it. Outlook asks for it; other readers, this one included, do not.",
            ["named-properties-unreadable"] = "Without this map the properties defined by name (categories, appointment and contact fields) cannot be told apart.",
            ["folder-unreadable"] = "The properties of the folder are damaged. Its messages may still be in the file.",
            ["folder-without-parent"] = "The folder is in the file, and nothing shows it: its parent was deleted without it, or its node was changed.",
            ["table-unreadable"] = "A table of the folder is damaged. Outlook shows the folder empty or incomplete; the items themselves may still be in the file.",
            ["folder-count"] = "The folder and its list are written together. They differ after a crash, or when items were added to or taken from one of them by other means.",
            ["folder-unread-count"] = "The count of unread messages was not kept in step with the list: harmless, and a sign of a file not closed in order or written by other software.",
            ["row-unreadable"] = "A row of the list of a folder is damaged: Outlook shows the line without some of its columns, or not at all. The message itself may be whole.",
            ["row-without-message"] = "The list names a message that is gone: it was removed from the file without its row, so Outlook shows a line it cannot open.",
            ["search-folder-stale"] = "Outlook fills a search folder in the background and brings it up to date when it is opened: a row for a message that is gone is what is left of a deleted message, until then.",
            ["message-in-other-folder"] = "A message shown in a folder it does not belong to: the list or the message was changed without the other.",
            ["message-not-listed"] = "The message is whole and Outlook does not show it: it was taken out of the list of its folder and left in the file. Outlook itself removes both; a crash between the two steps leaves this, and so does hiding a message by hand.",
            ["message-without-folder"] = "The message is in the file and its folder is not: the folder was removed without its content, so nothing shows the message.",
            ["folder-not-listed"] = "The folder is whole and Outlook does not show it: it was taken out of the list of its parent and left in the file.",
            ["row-without-folder"] = "The list of subfolders names a folder that is gone or belongs elsewhere: the list or the folder was changed without the other.",
            ["message-unreadable"] = "The properties of the message are damaged: Outlook cannot open it.",
            ["message-times"] = "Outlook sets the time of the last change at or after the time of creation. The reverse comes from a clock that was set back, from an import that set the times, or from times changed by hand.",
            ["message-in-future"] = "A time that has not come yet comes from a wrong clock on the machine that wrote it, or from a time set by hand.",
            ["attachment-unreadable"] = "The attachment table of the message or one of its attachments is damaged: Outlook shows the message without some of its attachments.",
            ["folder-home-page"] = "Outlook can show a web page in place of the items of a folder. Until its update of October 2017 it ran script in that page with its own rights (CVE-2017-11774), and attackers set a home page in a mailbox to keep a foothold in it. Home pages are off by default today and rare: one in a file from elsewhere is worth a look.",
            ["folder-rules"] = "Rules that Outlook or the server runs on the messages of the mailbox, kept as associated messages of the folder. Rules are common; they can also forward mail or, in an older Outlook, start a program, which attackers use to keep a foothold in a mailbox. The report does not read what the rules do.",
            ["folder-forms"] = "Custom forms published in the folder, kept as associated messages. A form can carry script that Outlook runs when an item of its class is opened, which attackers use to keep a foothold in a mailbox; since 2017 Outlook runs such script only when it is allowed to. Forms are rare in personal files.",
            ["reminder-sound-remote"] = "When the reminder is due, Outlook plays the sound file the message names. A file on another machine makes Windows connect to that machine and send it the credentials of the user, without the message being opened (CVE-2023-23397, fixed in March 2023). Outlook names only local sound files: the message was made to do this.",
            ["attachment-by-reference"] = "The attachment holds no content but the path of a file, which is opened when the attachment is; mail programs seldom make such attachments. A path to another machine makes Windows connect to it and send it the credentials of the user; a local path opens whatever lies there.",
            ["attachment-name"] = "The name holds a path, a control character or a character that turns the direction text is shown in. A program that saves the attachment under its name can write outside the folder it means to, and a name such as \"Rechnung\" U+202E \"fdp.exe\" shows as \"Rechnungexe.pdf\" while it starts a program. PstAttachment.SafeFileName gives a name to save it under.",
        };

        public static string Of(string code) => All.TryGetValue(code, out var meaning) ? meaning : string.Empty;
    }
}

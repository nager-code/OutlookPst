using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.Json;
using System.Threading;
using OutlookPst.Foundation;
using OutlookPst.Messaging;
using OutlookPst.Ndb;

namespace OutlookPst.Inspection;

/// <summary>How much a finding of a <see cref="PstReport"/> weighs.</summary>
public enum PstFindingSeverity
{
    /// <summary>Worth knowing, and nothing out of order: the store has a password, the free space holds earlier data.</summary>
    Information,

    /// <summary>Unusual, and common enough in files that are in order: the file was not closed properly.</summary>
    Notice,

    /// <summary>
    /// What a file Outlook wrote and nobody touched does not show: parts of it disagree, something is there that
    /// nothing refers to, a counter runs behind. The file can still be read.
    /// </summary>
    Warning,

    /// <summary>Damage: a checksum that does not match, a part that cannot be read, a reference that leads nowhere.</summary>
    Error,
}

/// <summary>The part of the file a finding is about.</summary>
public enum PstFindingArea
{
    /// <summary>The header at the start of the file.</summary>
    Header,

    /// <summary>The pages and blocks the file is made of, and the two B-trees that list them.</summary>
    Structure,

    /// <summary>The allocation maps and the space of the file.</summary>
    Space,

    /// <summary>The store, its folders and its messages.</summary>
    Content,
}

/// <summary>What a report says of the file in one word.</summary>
public enum PstReportVerdict
{
    /// <summary>
    /// Nothing was found that is out of order. That is not proof that nobody changed the file: see
    /// <see cref="PstReport"/>.
    /// </summary>
    Consistent,

    /// <summary>The file can be read, and shows what a file Outlook wrote and nobody touched does not show.</summary>
    Anomalies,

    /// <summary>The file is damaged.</summary>
    Damaged,
}

/// <summary>One thing a <see cref="PstReport"/> found.</summary>
public sealed class PstFinding
{
    internal PstFinding(string code, PstFindingSeverity severity, PstFindingArea area, string message, string meaning, long? offset)
    {
        Code = code;
        Severity = severity;
        Area = area;
        Message = message;
        Meaning = meaning;
        Offset = offset;
    }

    /// <summary>The kind of finding, a name that stays the same from version to version, such as <c>block-checksum</c>.</summary>
    public string Code { get; }

    /// <summary>How much the finding weighs.</summary>
    public PstFindingSeverity Severity { get; }

    /// <summary>The part of the file the finding is about.</summary>
    public PstFindingArea Area { get; }

    /// <summary>What was found, with the numbers of this file.</summary>
    public string Message { get; }

    /// <summary>What a finding of this kind comes from: what damages a file this way, and what changing it by hand leaves.</summary>
    public string Meaning { get; }

    /// <summary>Where in the file, when the finding has a place.</summary>
    public long? Offset { get; }

    /// <inheritdoc/>
    public override string ToString() => $"{Severity}: {Message}";
}

/// <summary>What a <see cref="PstReport"/> looks at. Everything is looked at unless it is turned off.</summary>
public sealed class PstReportOptions
{
    /// <summary>
    /// Reads every block and checks its checksum and signature. This reads the whole file; without it only the two
    /// B-trees are read, and a block that was changed is not noticed.
    /// </summary>
    public bool CheckBlocks { get; init; } = true;

    /// <summary>Compares the allocation maps with the space the pages and blocks take (Unicode PST files only).</summary>
    public bool CheckSpace { get; init; } = true;

    /// <summary>Reads the free space, to say how much of it still holds earlier data. Needs <see cref="CheckSpace"/>.</summary>
    public bool ScanFreeSpace { get; init; } = true;

    /// <summary>
    /// Reads the store, the folders and their tables, and compares what they say of each other. Also notes folders
    /// with a home page, rules or custom forms.
    /// </summary>
    public bool CheckContent { get; init; } = true;

    /// <summary>
    /// Opens every message, to find those that cannot be read and those whose times are out of order, and reads its
    /// attachments, for misleading names and attachments that refer to a file. Also notes a reminder whose sound is on
    /// another machine (CVE-2023-23397). Needs <see cref="CheckContent"/>.
    /// </summary>
    public bool ReadMessages { get; init; } = true;

    /// <summary>Gives the SHA-256 of the file, which reads the whole file once more.</summary>
    public bool ComputeHash { get; init; }

    /// <summary>
    /// How many findings of one kind are listed. A file that is damaged in one way is often damaged so in thousands
    /// of places; <see cref="PstReport.FindingCounts"/> has the full count.
    /// </summary>
    public int MaxFindingsPerCode { get; init; } = 20;

    /// <summary>Stops the report: <see cref="PstReport.Create(PstFile,PstReportOptions)"/> then throws <see cref="OperationCanceledException"/>.</summary>
    public CancellationToken CancellationToken { get; init; }
}

/// <summary>What the header of the file says.</summary>
public sealed class PstReportHeader
{
    internal PstReportHeader() { }

    /// <summary>The format of the file: ANSI (Outlook 97 to 2002), Unicode (Outlook 2003 and later) or Unicode with 4 KB pages (OST of Outlook 2013 and later).</summary>
    public PstFormat Format { get; internal set; }

    /// <summary>Whether the file is an offline store (OST) rather than a personal store (PST).</summary>
    public bool IsOst { get; internal set; }

    /// <summary>The version of the format (<c>wVer</c>): 14 or 15 for ANSI, 21 to 23 for Unicode, 36 for 4 KB pages.</summary>
    public int Version { get; internal set; }

    /// <summary>The version of the client that wrote the file (<c>wVerClient</c>); Outlook writes 19.</summary>
    public int ClientVersion { get; internal set; }

    /// <summary>The platform that created the file (<c>bPlatformCreate</c>); Outlook writes 1.</summary>
    public int PlatformCreate { get; internal set; }

    /// <summary>The platform that last wrote the file (<c>bPlatformAccess</c>); Outlook writes 1.</summary>
    public int PlatformAccess { get; internal set; }

    /// <summary>How the data blocks are encoded: not at all, by permutation ("compressible encryption") or cyclic ("high encryption"). Neither protects the content.</summary>
    public BlockEncoding Encoding { get; internal set; }

    /// <summary>Whether the checksum of the header matches (<c>dwCRCPartial</c>).</summary>
    public bool ChecksumValid { get; internal set; }

    /// <summary>Whether the second checksum of the header matches (<c>dwCRCFull</c>); null in ANSI files, which have none.</summary>
    public bool? FullChecksumValid { get; internal set; }

    /// <summary>Where the header says the file ends (<c>ibFileEof</c>).</summary>
    public long FileEnd { get; internal set; }

    /// <summary>Where the last allocation map lies (<c>ibAMapLast</c>).</summary>
    public long LastAllocationMap { get; internal set; }

    /// <summary>The free bytes the header counts (<c>cbAMapFree</c>).</summary>
    public long FreeBytes { get; internal set; }

    /// <summary>The free bytes in pages the header counts (<c>cbPMapFree</c>).</summary>
    public long FreePageBytes { get; internal set; }

    /// <summary>
    /// Whether the allocation maps are valid (<c>fAMapValid</c>): 0 when the file was not closed properly or is being
    /// written, 1 or 2 when they are.
    /// </summary>
    public int AllocationMapState { get; internal set; }

    /// <summary>The ID the next block gets (<c>bidNextB</c>). It only grows: its size says how many blocks the file has ever had.</summary>
    public ulong NextBlockId { get; internal set; }

    /// <summary>The ID the next page gets (<c>bidNextP</c>).</summary>
    public ulong NextPageId { get; internal set; }

    /// <summary>How often the header was written (<c>dwUnique</c>): a count of the changes made to the file.</summary>
    public uint ChangeCount { get; internal set; }

    /// <summary>Where the root page of the node B-tree lies.</summary>
    public long NodeTreeRoot { get; internal set; }

    /// <summary>Where the root page of the block B-tree lies.</summary>
    public long BlockTreeRoot { get; internal set; }
}

/// <summary>What the file is made of: nodes, blocks, pages and space.</summary>
public sealed class PstReportStorage
{
    internal PstReportStorage() { }

    /// <summary>The nodes the node B-tree lists.</summary>
    public int NodeCount { get; internal set; }

    /// <summary>The nodes by their kind.</summary>
    public IReadOnlyDictionary<NidType, int> NodesByType { get; internal set; } = new Dictionary<NidType, int>();

    /// <summary>The blocks the block B-tree lists.</summary>
    public long BlockCount { get; internal set; }

    /// <summary>The blocks that hold data.</summary>
    public long DataBlockCount { get; internal set; }

    /// <summary>The blocks that list other blocks.</summary>
    public long InternalBlockCount { get; internal set; }

    /// <summary>The blocks that are stored compressed (4 KB files only).</summary>
    public long CompressedBlockCount { get; internal set; }

    /// <summary>The bytes the blocks hold as they are stored.</summary>
    public long StoredBytes { get; internal set; }

    /// <summary>The bytes the blocks hold once unpacked.</summary>
    public long DataBytes { get; internal set; }

    /// <summary>The blocks that were read and checked.</summary>
    public long BlocksChecked { get; internal set; }

    /// <summary>The blocks nothing refers to: what is left of something that was deleted, or something put there.</summary>
    public long UnreferencedBlockCount { get; internal set; }

    /// <summary>The bytes of the blocks nothing refers to.</summary>
    public long UnreferencedBlockBytes { get; internal set; }

    /// <summary>The highest block ID in use.</summary>
    public ulong HighestBlockId { get; internal set; }

    /// <summary>The highest page ID in use.</summary>
    public ulong HighestPageId { get; internal set; }

    /// <summary>The pages of the node B-tree.</summary>
    public int NodeTreePages { get; internal set; }

    /// <summary>The levels of the node B-tree.</summary>
    public int NodeTreeDepth { get; internal set; }

    /// <summary>The pages of the block B-tree.</summary>
    public int BlockTreePages { get; internal set; }

    /// <summary>The levels of the block B-tree.</summary>
    public int BlockTreeDepth { get; internal set; }

    /// <summary>The bytes the pages and blocks take, counted from the pages and blocks; null when the space was not checked.</summary>
    public long? UsedBytes { get; internal set; }

    /// <summary>The bytes the allocation maps show as free; null when the space was not checked.</summary>
    public long? FreeBytes { get; internal set; }

    /// <summary>
    /// The free bytes that still hold data: what is left of items that were deleted or changed. Outlook does not
    /// clear the space it frees, so most files that were used have some. Null when the free space was not read.
    /// </summary>
    public long? FreeBytesHoldingData { get; internal set; }

    /// <summary>The bytes the allocation maps mark as in use that no page and no block takes; null when the space was not checked.</summary>
    public long? AllocatedBytesWithoutOwner { get; internal set; }
}

/// <summary>A folder of the store, as a report lists it.</summary>
public sealed class PstReportFolder
{
    internal PstReportFolder(string path, Nid nid)
    {
        Path = path;
        Nid = nid;
    }

    /// <summary>The names of the folders from the root down to this one, joined with "/".</summary>
    public string Path { get; }

    /// <summary>The node of the folder.</summary>
    public Nid Nid { get; }

    /// <summary>Whether the folder is a search folder.</summary>
    public bool IsSearchFolder => Nid.Type == NidType.SearchFolder;

    /// <summary>The messages the folder lists.</summary>
    public int MessageCount { get; internal set; }

    /// <summary>The messages the folder lists that are unread.</summary>
    public int UnreadCount { get; internal set; }

    /// <summary>The associated messages of the folder: views, rules, settings.</summary>
    public int AssociatedCount { get; internal set; }

    /// <summary>The sizes of the messages the folder lists, added up.</summary>
    public long MessageBytes { get; internal set; }

    /// <summary>The earliest time a message of the folder was received or sent (UTC).</summary>
    public DateTime? Earliest { get; internal set; }

    /// <summary>The latest time a message of the folder was received or sent (UTC).</summary>
    public DateTime? Latest { get; internal set; }
}

/// <summary>What the store holds.</summary>
public sealed class PstReportContent
{
    internal PstReportContent() { }

    /// <summary>The name of the store.</summary>
    public string? StoreName { get; internal set; }

    /// <summary>The key of the store (PidTagRecordKey), in hexadecimal: it is given when the store is made and names it in every entry ID.</summary>
    public string? StoreKey { get; internal set; }

    /// <summary>
    /// Whether the store has a password. The password protects nothing: the file holds only a checksum of it, the
    /// content is not encrypted with it, and every reader that does not ask for it reads the file.
    /// </summary>
    public bool HasPassword { get; internal set; }

    /// <summary>The folders, search folders not counted.</summary>
    public int FolderCount { get; internal set; }

    /// <summary>The search folders.</summary>
    public int SearchFolderCount { get; internal set; }

    /// <summary>The messages (mails, appointments, contacts, tasks, notes) the file has.</summary>
    public int MessageCount { get; internal set; }

    /// <summary>The associated messages the file has: views, rules, settings.</summary>
    public int AssociatedMessageCount { get; internal set; }

    /// <summary>The messages the folders list as unread.</summary>
    public int UnreadCount { get; internal set; }

    /// <summary>The messages the folders list that have attachments.</summary>
    public int MessagesWithAttachments { get; internal set; }

    /// <summary>The sizes of the messages the folders list, added up.</summary>
    public long MessageBytes { get; internal set; }

    /// <summary>The earliest time a message was received or sent (UTC).</summary>
    public DateTime? Earliest { get; internal set; }

    /// <summary>The latest time a message was received or sent (UTC).</summary>
    public DateTime? Latest { get; internal set; }

    /// <summary>The latest time a message was changed (UTC): about when the store was last worked with.</summary>
    public DateTime? LastModification { get; internal set; }

    /// <summary>The messages by their class (IPM.Note, IPM.Appointment, ...).</summary>
    public IReadOnlyDictionary<string, int> MessagesByClass { get; internal set; } = new Dictionary<string, int>();

    /// <summary>The folders, in the order of their paths.</summary>
    public IReadOnlyList<PstReportFolder> Folders { get; internal set; } = Array.Empty<PstReportFolder>();

    /// <summary>The named properties the store defines.</summary>
    public int NamedPropertyCount { get; internal set; }

    /// <summary>The messages that were opened.</summary>
    public int MessagesRead { get; internal set; }

    /// <summary>The messages that could not be opened.</summary>
    public int MessagesUnreadable { get; internal set; }

    /// <summary>The messages no folder lists: they are in the file, and Outlook does not show them.</summary>
    public int MessagesNotListed { get; internal set; }
}

/// <summary>
/// A report on a PST or OST file: what its header says, what it is made of, what it holds, and what is out of order
/// in it.
/// </summary>
/// <remarks>
/// <para>The report checks the file against itself: every checksum and signature, the two B-trees, the references
/// between blocks, the allocation maps against the space in use, and what the store, the folders and the messages
/// say of each other. It names what does not agree, and for each finding what it can come from.</para>
/// <para><b>What it can and cannot say about manipulation.</b> A PST has checksums against accidents, not signatures
/// against intent: nothing in it is secret, so whoever changes a file with care, with Outlook itself or with a tool
/// that writes the format correctly, leaves a file in which everything agrees. A report without findings therefore
/// says that the file is consistent, not that it is what it once was. What the report does find is a change that
/// was not carried through: bytes changed without their checksum, a block moved or replaced, an older header put
/// back, data appended or hidden in space that nothing uses, a message taken out of its folder's list and left in
/// the file, times that contradict each other. A finding of this kind is a reason to look closer, not a proof:
/// a crash or a failing disk leaves some of the same traces. To prove that a file is unchanged, compare its hash
/// (<see cref="PstReportOptions.ComputeHash"/>) with one taken earlier.</para>
/// </remarks>
public sealed class PstReport
{
    internal PstReport() { }

    /// <summary>
    /// Makes a report on the file at <paramref name="path"/>. The file is only read. A damaged file is reported as
    /// far as it can be read. The file is opened with <see cref="System.IO.FileShare.Read"/>, so no other process may
    /// change its bytes while the report is made: the report, and the hash it may compute, describe one fixed file.
    /// </summary>
    /// <exception cref="PstFormatException">The file is not a PST or OST file at all.</exception>
    /// <exception cref="OperationCanceledException">The report was stopped through <see cref="PstReportOptions.CancellationToken"/>.</exception>
    public static PstReport Create(string path, PstReportOptions? options = null)
    {
        if (path == null) throw new ArgumentNullException(nameof(path));
        // FileShare.Read: a writer cannot change the file under the report, so its result and hash match one file.
        // Without the reader's own checks: the report makes them itself, and goes on where the reader would stop.
        using var pst = PstFile.Open(path, System.IO.FileShare.Read, new PstReadOptions { VerifyChecksums = false });
        return Create(pst, options);
    }

    /// <summary>
    /// Makes a report on a file that is open. A file opened with <see cref="PstReadOptions.VerifyChecksums"/> (the
    /// default) is reported up to its first damaged part; to see all of a damaged file, open it without, or use
    /// <see cref="Create(string,PstReportOptions)"/>.
    /// </summary>
    /// <exception cref="OperationCanceledException">The report was stopped through <see cref="PstReportOptions.CancellationToken"/>.</exception>
    public static PstReport Create(PstFile pst, PstReportOptions? options = null)
    {
        if (pst == null) throw new ArgumentNullException(nameof(pst));
        return new PstInspector(pst, options ?? new PstReportOptions()).Run();
    }

    /// <summary>The path of the file, when it was opened from one.</summary>
    public string? FilePath { get; internal set; }

    /// <summary>The length of the file in bytes.</summary>
    public long FileLength { get; internal set; }

    /// <summary>When the file was last written, by the file system (UTC); null when the file was not opened from a path.</summary>
    public DateTime? FileModified { get; internal set; }

    /// <summary>The SHA-256 of the file in hexadecimal, when <see cref="PstReportOptions.ComputeHash"/> asked for it.</summary>
    public string? Sha256 { get; internal set; }

    /// <summary>When the report was made (UTC).</summary>
    public DateTime Created { get; internal set; }

    /// <summary>What the header says.</summary>
    public PstReportHeader Header { get; } = new PstReportHeader();

    /// <summary>What the file is made of.</summary>
    public PstReportStorage Storage { get; } = new PstReportStorage();

    /// <summary>What the store holds; null when the content was not looked at.</summary>
    public PstReportContent? Content { get; internal set; }

    /// <summary>
    /// What was found, the gravest first. At most <see cref="PstReportOptions.MaxFindingsPerCode"/> of a kind are
    /// listed; <see cref="FindingCounts"/> counts them all.
    /// </summary>
    public IReadOnlyList<PstFinding> Findings { get; internal set; } = Array.Empty<PstFinding>();

    /// <summary>How many findings there are of each kind (<see cref="PstFinding.Code"/>).</summary>
    public IReadOnlyDictionary<string, int> FindingCounts { get; internal set; } = new Dictionary<string, int>();

    /// <summary>The gravest finding decides: damaged with an error, anomalies with a warning, consistent otherwise.</summary>
    public PstReportVerdict Verdict =>
        Findings.Any(f => f.Severity == PstFindingSeverity.Error) ? PstReportVerdict.Damaged
        : Findings.Any(f => f.Severity == PstFindingSeverity.Warning) ? PstReportVerdict.Anomalies
        : PstReportVerdict.Consistent;

    /// <summary>The report as text, for people.</summary>
    public override string ToString()
    {
        using var writer = new StringWriter(CultureInfo.InvariantCulture);
        WriteTo(writer);
        return writer.ToString();
    }

    /// <summary>Writes the report as text, for people.</summary>
    /// <remarks>
    /// What the file gives, such as names, paths and message classes, is written with control characters, line breaks
    /// and the characters that change the direction of text as <c>\uXXXX</c>: a name cannot add a line to the report,
    /// or make a terminal show something other than what is written.
    /// </remarks>
    public void WriteTo(TextWriter writer)
    {
        if (writer == null) throw new ArgumentNullException(nameof(writer));
        var inv = CultureInfo.InvariantCulture;
        void Line(string name, string? value) => writer.WriteLine("  " + (name + ":").PadRight(30) + (value == null ? "-" : Printable(value)));
        string N(long value) => value.ToString("N0", inv);
        string Time(DateTime? value) => value is { } t ? t.ToString("yyyy-MM-dd HH:mm:ss 'UTC'", inv) : "-";
        string Bytes(long? value) => value is { } v ? $"{N(v)} bytes" : "not checked";
        // A name or class from the file in quotes, so where it begins and ends is plain even when it is empty or ends in
        // space, and with what could forge a line or steer a terminal escaped (see Printable).
        string Q(string? value) => "\"" + Printable(value ?? string.Empty) + "\"";

        writer.WriteLine("PST REPORT");
        Line("Verdict", Verdict switch
        {
            PstReportVerdict.Damaged => "DAMAGED",
            PstReportVerdict.Anomalies => "ANOMALIES",
            _ => "consistent (no proof that the file is unchanged)",
        });
        Line("Findings", string.Join(", ", new[] { PstFindingSeverity.Error, PstFindingSeverity.Warning, PstFindingSeverity.Notice, PstFindingSeverity.Information }
            .Select(s => $"{CountOf(s)} {Label(s)}")));
        writer.WriteLine();

        writer.WriteLine("FILE");
        Line("Path", FilePath);
        Line("Length", $"{N(FileLength)} bytes");
        Line("Last written", Time(FileModified));
        if (Sha256 != null) Line("SHA-256", Sha256);
        Line("Report made", Time(Created));
        writer.WriteLine();

        var h = Header;
        writer.WriteLine("HEADER");
        Line("Kind", (h.IsOst ? "OST" : "PST") + ", " + h.Format switch
        {
            PstFormat.Ansi => "ANSI (Outlook 97 to 2002)",
            PstFormat.Unicode => "Unicode (Outlook 2003 and later)",
            _ => "Unicode with 4 KB pages (Outlook 2013 and later)",
        });
        Line("Format version", h.Version.ToString(inv));
        Line("Client version", h.ClientVersion.ToString(inv));
        Line("Platform created/written", $"{h.PlatformCreate}/{h.PlatformAccess}");
        Line("Block encoding", h.Encoding.ToString());
        Line("Header checksum", (h.ChecksumValid ? "valid" : "INVALID") + (h.FullChecksumValid is { } full ? (full ? ", full valid" : ", full INVALID") : ""));
        Line("End of file by header", $"{N(h.FileEnd)} (0x{h.FileEnd:X})");
        Line("Free by header", $"{N(h.FreeBytes)} bytes");
        Line("Allocation maps", h.AllocationMapState == 0 ? "not valid (0)" : $"valid ({h.AllocationMapState})");
        Line("Next block ID", $"0x{h.NextBlockId:X}");
        Line("Next page ID", $"0x{h.NextPageId:X}");
        Line("Changes counted", N(h.ChangeCount));
        writer.WriteLine();

        var s = Storage;
        writer.WriteLine("STORAGE");
        Line("Nodes", N(s.NodeCount));
        Line("Blocks", $"{N(s.BlockCount)} ({N(s.DataBlockCount)} data, {N(s.InternalBlockCount)} lists" +
            (s.CompressedBlockCount > 0 ? $", {N(s.CompressedBlockCount)} compressed" : "") + ")");
        Line("Blocks checked", N(s.BlocksChecked));
        Line("Bytes in blocks", $"{N(s.StoredBytes)} stored, {N(s.DataBytes)} unpacked");
        Line("Blocks nothing refers to", $"{N(s.UnreferencedBlockCount)} ({N(s.UnreferencedBlockBytes)} bytes)");
        Line("Node B-tree", $"{N(s.NodeTreePages)} pages, {s.NodeTreeDepth} levels");
        Line("Block B-tree", $"{N(s.BlockTreePages)} pages, {s.BlockTreeDepth} levels");
        Line("Highest block/page ID", $"0x{s.HighestBlockId:X} / 0x{s.HighestPageId:X}");
        Line("In use", Bytes(s.UsedBytes));
        Line("Free by maps", Bytes(s.FreeBytes));
        Line("Free, holding earlier data", s.FreeBytesHoldingData is { } remains ? $"{N(remains)} bytes" : "not read");
        Line("Allocated without owner", Bytes(s.AllocatedBytesWithoutOwner));
        writer.WriteLine();

        if (Content is { } c)
        {
            writer.WriteLine("CONTENT");
            Line("Store", Q(c.StoreName));
            Line("Store key", c.StoreKey);
            Line("Password", c.HasPassword ? "set (protects nothing)" : "none");
            Line("Folders", $"{N(c.FolderCount)}, and {N(c.SearchFolderCount)} search folders");
            Line("Messages", $"{N(c.MessageCount)}, and {N(c.AssociatedMessageCount)} associated");
            Line("Unread", N(c.UnreadCount));
            Line("With attachments", N(c.MessagesWithAttachments));
            Line("Size of messages", $"{N(c.MessageBytes)} bytes");
            Line("Earliest message", Time(c.Earliest));
            Line("Latest message", Time(c.Latest));
            Line("Last change", Time(c.LastModification));
            Line("Named properties", N(c.NamedPropertyCount));
            Line("Messages opened", $"{N(c.MessagesRead)}, {N(c.MessagesUnreadable)} unreadable");
            Line("Messages no folder lists", N(c.MessagesNotListed));
            if (c.MessagesByClass.Count > 0)
            {
                writer.WriteLine("  By class:");
                foreach (var (name, count) in c.MessagesByClass.OrderByDescending(p => p.Value).ThenBy(p => p.Key, StringComparer.Ordinal))
                    writer.WriteLine($"    {N(count),12}  {Q(name)}");
            }
            if (c.Folders.Count > 0)
            {
                writer.WriteLine("  Folders (messages, unread, bytes, path):");
                foreach (var f in c.Folders)
                    writer.WriteLine($"    {N(f.MessageCount),10} {N(f.UnreadCount),8} {N(f.MessageBytes),14}  {(f.Path.Length == 0 ? "(root)" : Q(f.Path))}{(f.IsSearchFolder ? " [search]" : "")}");
            }
            writer.WriteLine();
        }

        writer.WriteLine("FINDINGS");
        if (Findings.Count == 0) writer.WriteLine("  none");
        foreach (var kind in Findings.GroupBy(f => f.Code, StringComparer.Ordinal))
        {
            foreach (var f in kind)
                writer.WriteLine($"  [{Label(f.Severity)}] {f.Code}: {Printable(f.Message)}" + (f.Offset is { } at ? $" (at 0x{at:X})" : ""));
            int more = FindingCounts.GetValueOrDefault(kind.Key) - kind.Count();
            if (more > 0) writer.WriteLine($"      ... and {N(more)} more of this kind");
            writer.WriteLine("      Meaning: " + kind.First().Meaning);
        }
    }

    // Text from the file, with what could change how the report reads on a terminal written as \uXXXX: control
    // characters (C0, DEL, C1), line and paragraph separators, and the marks, embeddings, overrides and isolates
    // that change the direction of text.
    private static string Printable(string text)
    {
        int first = 0;
        while (first < text.Length && !Hidden(text[first])) first++;
        if (first == text.Length) return text;
        var result = new StringBuilder(text.Length + 16);
        result.Append(text, 0, first);
        for (int i = first; i < text.Length; i++)
        {
            char c = text[i];
            if (Hidden(c)) result.Append("\\u").Append(((int)c).ToString("X4", CultureInfo.InvariantCulture));
            else result.Append(c);
        }
        return result.ToString();
    }

    private static bool Hidden(char c) => AttachmentNames.IsHidden(c);

    /// <summary>The report as JSON, for programs.</summary>
    public string ToJson(bool indented = true)
    {
        using var stream = new MemoryStream();
        using (var json = new Utf8JsonWriter(stream, new JsonWriterOptions { Indented = indented }))
            WriteJson(json);
        return Encoding.UTF8.GetString(stream.GetBuffer(), 0, (int)stream.Length);
    }

    /// <summary>Writes the report as one JSON object.</summary>
    public void WriteJson(Utf8JsonWriter json)
    {
        if (json == null) throw new ArgumentNullException(nameof(json));
        void Time(string name, DateTime? value)
        {
            if (value is { } t) json.WriteString(name, t.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", CultureInfo.InvariantCulture));
            else json.WriteNull(name);
        }
        void Number(string name, long? value)
        {
            if (value is { } v) json.WriteNumber(name, v);
            else json.WriteNull(name);
        }

        json.WriteStartObject();
        json.WriteString("verdict", Verdict.ToString());
        json.WriteStartObject("file");
        json.WriteString("path", FilePath);
        json.WriteNumber("length", FileLength);
        Time("modified", FileModified);
        json.WriteString("sha256", Sha256);
        Time("reportCreated", Created);
        json.WriteEndObject();

        var h = Header;
        json.WriteStartObject("header");
        json.WriteString("format", h.Format.ToString());
        json.WriteBoolean("isOst", h.IsOst);
        json.WriteNumber("version", h.Version);
        json.WriteNumber("clientVersion", h.ClientVersion);
        json.WriteNumber("platformCreate", h.PlatformCreate);
        json.WriteNumber("platformAccess", h.PlatformAccess);
        json.WriteString("encoding", h.Encoding.ToString());
        json.WriteBoolean("checksumValid", h.ChecksumValid);
        if (h.FullChecksumValid is { } full) json.WriteBoolean("fullChecksumValid", full);
        else json.WriteNull("fullChecksumValid");
        json.WriteNumber("fileEnd", h.FileEnd);
        json.WriteNumber("lastAllocationMap", h.LastAllocationMap);
        json.WriteNumber("freeBytes", h.FreeBytes);
        json.WriteNumber("freePageBytes", h.FreePageBytes);
        json.WriteNumber("allocationMapState", h.AllocationMapState);
        json.WriteNumber("nextBlockId", h.NextBlockId);
        json.WriteNumber("nextPageId", h.NextPageId);
        json.WriteNumber("changeCount", h.ChangeCount);
        json.WriteNumber("nodeTreeRoot", h.NodeTreeRoot);
        json.WriteNumber("blockTreeRoot", h.BlockTreeRoot);
        json.WriteEndObject();

        var s = Storage;
        json.WriteStartObject("storage");
        json.WriteNumber("nodeCount", s.NodeCount);
        json.WriteStartObject("nodesByType");
        foreach (var (type, count) in s.NodesByType.OrderBy(p => (int)p.Key)) json.WriteNumber(type.ToString(), count);
        json.WriteEndObject();
        json.WriteNumber("blockCount", s.BlockCount);
        json.WriteNumber("dataBlockCount", s.DataBlockCount);
        json.WriteNumber("internalBlockCount", s.InternalBlockCount);
        json.WriteNumber("compressedBlockCount", s.CompressedBlockCount);
        json.WriteNumber("storedBytes", s.StoredBytes);
        json.WriteNumber("dataBytes", s.DataBytes);
        json.WriteNumber("blocksChecked", s.BlocksChecked);
        json.WriteNumber("unreferencedBlockCount", s.UnreferencedBlockCount);
        json.WriteNumber("unreferencedBlockBytes", s.UnreferencedBlockBytes);
        json.WriteNumber("highestBlockId", s.HighestBlockId);
        json.WriteNumber("highestPageId", s.HighestPageId);
        json.WriteNumber("nodeTreePages", s.NodeTreePages);
        json.WriteNumber("nodeTreeDepth", s.NodeTreeDepth);
        json.WriteNumber("blockTreePages", s.BlockTreePages);
        json.WriteNumber("blockTreeDepth", s.BlockTreeDepth);
        Number("usedBytes", s.UsedBytes);
        Number("freeBytes", s.FreeBytes);
        Number("freeBytesHoldingData", s.FreeBytesHoldingData);
        Number("allocatedBytesWithoutOwner", s.AllocatedBytesWithoutOwner);
        json.WriteEndObject();

        if (Content is { } c)
        {
            json.WriteStartObject("content");
            json.WriteString("storeName", c.StoreName);
            json.WriteString("storeKey", c.StoreKey);
            json.WriteBoolean("hasPassword", c.HasPassword);
            json.WriteNumber("folderCount", c.FolderCount);
            json.WriteNumber("searchFolderCount", c.SearchFolderCount);
            json.WriteNumber("messageCount", c.MessageCount);
            json.WriteNumber("associatedMessageCount", c.AssociatedMessageCount);
            json.WriteNumber("unreadCount", c.UnreadCount);
            json.WriteNumber("messagesWithAttachments", c.MessagesWithAttachments);
            json.WriteNumber("messageBytes", c.MessageBytes);
            Time("earliest", c.Earliest);
            Time("latest", c.Latest);
            Time("lastModification", c.LastModification);
            json.WriteNumber("namedPropertyCount", c.NamedPropertyCount);
            json.WriteNumber("messagesRead", c.MessagesRead);
            json.WriteNumber("messagesUnreadable", c.MessagesUnreadable);
            json.WriteNumber("messagesNotListed", c.MessagesNotListed);
            json.WriteStartObject("messagesByClass");
            foreach (var (name, count) in c.MessagesByClass.OrderBy(p => p.Key, StringComparer.Ordinal)) json.WriteNumber(name, count);
            json.WriteEndObject();
            json.WriteStartArray("folders");
            foreach (var f in c.Folders)
            {
                json.WriteStartObject();
                json.WriteString("path", f.Path);
                json.WriteNumber("nid", f.Nid.Value);
                json.WriteBoolean("isSearchFolder", f.IsSearchFolder);
                json.WriteNumber("messageCount", f.MessageCount);
                json.WriteNumber("unreadCount", f.UnreadCount);
                json.WriteNumber("associatedCount", f.AssociatedCount);
                json.WriteNumber("messageBytes", f.MessageBytes);
                Time("earliest", f.Earliest);
                Time("latest", f.Latest);
                json.WriteEndObject();
            }
            json.WriteEndArray();
            json.WriteEndObject();
        }
        else
        {
            json.WriteNull("content");
        }

        json.WriteStartObject("findingCounts");
        foreach (var (code, count) in FindingCounts.OrderBy(p => p.Key, StringComparer.Ordinal)) json.WriteNumber(code, count);
        json.WriteEndObject();
        json.WriteStartArray("findings");
        foreach (var f in Findings)
        {
            json.WriteStartObject();
            json.WriteString("code", f.Code);
            json.WriteString("severity", f.Severity.ToString());
            json.WriteString("area", f.Area.ToString());
            json.WriteString("message", f.Message);
            json.WriteString("meaning", f.Meaning);
            Number("offset", f.Offset);
            json.WriteEndObject();
        }
        json.WriteEndArray();
        json.WriteEndObject();
        json.Flush();
    }

    private int CountOf(PstFindingSeverity severity)
    {
        var codes = Findings.Where(f => f.Severity == severity).Select(f => f.Code).Distinct(StringComparer.Ordinal);
        return codes.Sum(code => FindingCounts.GetValueOrDefault(code));
    }

    private static string Label(PstFindingSeverity severity) => severity switch
    {
        PstFindingSeverity.Error => "error",
        PstFindingSeverity.Warning => "warning",
        PstFindingSeverity.Notice => "notice",
        _ => "info",
    };
}

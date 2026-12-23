using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using OutlookPst.Foundation;
using OutlookPst.Ltp;
using OutlookPst.Ndb;

namespace OutlookPst.Messaging;

/// <summary>Opaque handle to a folder within a streaming export (see <see cref="StoreWriter"/>).</summary>
internal sealed class FolderState
{
    internal Nid Nid;
    internal Nid ParentNid;
    internal string Name = string.Empty;
    internal string? ContainerClass;
    internal int MessageCount;
    internal int UnreadCount;
    internal readonly List<FolderState> Children = new List<FolderState>();
    internal readonly List<ContentsRow> Rows = new List<ContentsRow>();
    // The runs of rows that were moved to the row spool, oldest first; they come before Rows.
    internal readonly List<(long Offset, int Count)> SpooledRows = new List<(long, int)>();
    // For a folder taken over from the file being copied: what that file holds of it. Null for a new folder.
    internal CopiedFolder? Source;
    // What the folder is remembered under by its path (see FolderPath.Key): "" for the top of the folders, null for a
    // folder no path leads to, such as the second of two folders of the same name.
    internal string? Key;
}

internal struct ContentsRow
{
    public uint RowId;
    public string MessageClass;
    public string Subject;
    public string Sender;
    public string DisplayTo;
    public string DisplayCc;
    public string ConversationTopic;
    public byte[]? ConversationIndex;
    public int Flags;
    public int Importance;
    public int Sensitivity;
    public long DeliveryFileTime;
    public long SubmitFileTime;
    public long LastModFileTime;
    public int Size;
}

/// <summary>
/// Assembles a complete Unicode PST message store (MS-PST 2.4) and streams it through the NDB writer.
/// Two ways to drive it: the graph one-shot <see cref="Write"/> (build an <see cref="IpmSubtree"/> tree
/// then write), or the streaming API (<see cref="Begin"/> → <see cref="GetOrCreateFolder"/>/
/// <see cref="AddMessage"/> → <see cref="Complete"/>) used by <see cref="PstExportSession"/> so that
/// message bodies are written to disk as they arrive and only lightweight per-folder/per-node metadata
/// is retained in memory.
/// </summary>
internal sealed partial class StoreWriter : IDisposable
{
    /// <summary>
    /// The largest value a single attachment, or a whole message, may have: MAPI states sizes as
    /// signed 32-bit numbers, so nothing larger can be described in the file.
    /// </summary>
    public const long MaxItemBytes = int.MaxValue - (1 << 20);

    private RowSpool? _rowSpool;
    private int _rowsInMemory;
    private bool _spoolFailed;

    // What completing the store still writes apart from the B-trees, at most: the folders with their property
    // contexts and tables, and the rows of their contents tables (see BytesToComplete).
    private long _pendingFolderBytes;
    private long _pendingRowBytes;

    /// <summary>The allocation map regions the items of a new file may fill; fewer in the tests.</summary>
    internal int RegionLimit { get; set; } = PstConstants.MaxAMapRegions;

    /// <summary>
    /// The directory where the temporary file of the folder listings is made (see <see cref="MaxRowsInMemory"/>); the
    /// directory for temporary files when null. See <see cref="PstExportSession.SpoolDirectory"/>.
    /// </summary>
    public string? SpoolDirectory { get; set; }

    /// <summary>
    /// Where the IDs of the store and the search keys of messages come from. A generator of test files that must be
    /// the same on every run gives IDs of its own.
    /// </summary>
    internal Func<Guid> NewGuid { get; set; } = Guid.NewGuid;

    /// <summary>
    /// How many rows of the folder listings are kept in memory before they are moved to a temporary
    /// file. Each message adds a row holding its subject, sender and recipient names; the rows are
    /// only needed when the file is completed.
    /// </summary>
    public int MaxRowsInMemory { get; set; } = DefaultMaxRowsInMemory;

    internal const int DefaultMaxRowsInMemory = 20000;

    /// <summary>
    /// True when undoing a failed item itself failed, so the output may hold part of that item. The
    /// file can then not be completed into a valid store.
    /// </summary>
    public bool IsDamaged { get; private set; }

    private static readonly Bid NoBid = new Bid(0);
    private static readonly Nid NoNid = new Nid(0);
    private const int NativeBodyPlain = 1;
    private const int NativeBodyHtml = 3;
    private const string DeletedItemsName = "Deleted Items";

    private readonly FolderItem _ipmSubtree = new FolderItem { Name = "Top of Personal Folders" };

    // Where the store goes: a new file (_writer), or the file changed in place (_updater, in StoreWriter.Copy.cs).
    private NdbOutput _ndb = null!;
    private NdbWriter? _writer;
    private NamedPropertyRegistry _named = null!;
    private byte[] _storeUid = null!;
    private FolderState _topState = null!, _deletedState = null!, _finderState = null!, _searchRoot = null!;
    private readonly List<FolderState> _allFolders = new List<FolderState>();
    private readonly Dictionary<string, FolderState> _folderByPath = new Dictionary<string, FolderState>(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<SpecialFolder, FolderState> _specialFolders = new Dictionary<SpecialFolder, FolderState>();
    private uint _nextFolderIdx;
    private uint _nextMessageIdx;
    private uint _nextRecipientRowId;
    private bool _begun;

    /// <summary>Display name for the store (shown as the root node in Outlook).</summary>
    public string StoreDisplayName { get; set; } = "Personal Folders";

    /// <summary>The IPM subtree folder users add their folders and messages to (graph API).</summary>
    public FolderItem IpmSubtree => _ipmSubtree;

    // ----- Graph one-shot API -----

    /// <summary>Writes the PST from the in-memory <see cref="IpmSubtree"/> graph.</summary>
    public PstHeader Write(PstOutputStream output)
    {
        Begin(output);
        MapGraph(_ipmSubtree, _topState, string.Empty);
        return Complete();
    }

    // A folder of the graph goes where the folder path to it leads, as with GetOrCreateFolder: a "Deleted Items" at
    // the top is the store's own, and two folders of the same name side by side are one, as Outlook keeps them.
    private void MapGraph(FolderItem graphFolder, FolderState state, string key)
    {
        foreach (var msg in graphFolder.Messages) AddMessage(state, msg);
        foreach (var sub in graphFolder.Subfolders)
        {
            string childKey = FolderPath.Key(key, sub.Name);
            if (!_folderByPath.TryGetValue(childKey, out var child))
            {
                child = NewChild(state, sub.Name, sub.ContainerClass);
                child.Key = childKey;
                _folderByPath[childKey] = child;
            }
            else if (!string.IsNullOrEmpty(sub.ContainerClass) && TakesContainerClass(child))
            {
                child.ContainerClass = sub.ContainerClass;
            }
            if (sub.SpecialFolder.HasValue) SetSpecialFolder(child, sub.SpecialFolder.Value);
            MapGraph(sub, child, childKey);
        }
    }

    // ----- Streaming API -----

    /// <summary>Begins a streaming export: sets up the NDB writer and the standard folder skeleton.</summary>
    public void Begin(PstOutputStream output)
    {
        if (_begun) throw new InvalidOperationException("This StoreWriter has already begun.");
        _begun = true;
        _ndb = _writer = new NdbWriter(output, RegionLimit);
        _named = new NamedPropertyRegistry();
        _storeUid = NewGuid().ToByteArray();
        _nextFolderIdx = 0x401;
        _nextMessageIdx = 0x10000;
        _nextRecipientRowId = 1;

        var root = NewFolder("Root", Nid.RootFolder, Nid.RootFolder, null);
        _topState = NewChild(root, "Top of Personal Folders", null);
        _topState.Key = string.Empty;
        _deletedState = NewChild(_topState, DeletedItemsName, null);
        // A mailbox's own "Deleted Items" lands in the built-in folder instead of next to it.
        _deletedState.Key = FolderPath.Key(string.Empty, DeletedItemsName);
        _folderByPath[_deletedState.Key] = _deletedState;
        _finderState = NewChild(root, "Finder", null);

        // Search root (NID_SEARCH_FOLDER 0x2223): a search folder that is a child of the root folder,
        // so it appears in the root hierarchy, but it is NOT added to _allFolders — search folders use
        // a search-contents table (0x2230), not the normal folder-table triple. Built in BuildStoreSkeleton.
        _searchRoot = new FolderState { Nid = Nid.SearchRoot, ParentNid = root.Nid, Name = "Search Root" };
        root.Children.Add(_searchRoot);
    }

    /// <summary>
    /// Resolves (creating as needed) a folder by '/'- or '\'-separated path under the IPM subtree, or by a path
    /// <see cref="FolderPath"/> built. <paramref name="containerClass"/> is given only to a folder made in this
    /// change that is still empty and has neither a class nor a role: never to a folder of the file copied or
    /// changed, nor to Deleted Items.
    /// </summary>
    /// <exception cref="ArgumentException">
    /// The path starts at a folder by its node ID (<see cref="FolderPath.FromNid"/>) that is not one of the folders
    /// of the file copied or changed below the top of its folders.
    /// </exception>
    public FolderState GetOrCreateFolder(string path, string? containerClass = null) => GetFolder(path, containerClass, create: true)!;

    /// <summary>
    /// The folder at <paramref name="path"/>, as <see cref="GetOrCreateFolder"/> finds it; null where it would have
    /// to be made, and <paramref name="create"/> is false.
    /// </summary>
    internal FolderState? GetFolder(string path, string? containerClass, bool create)
    {
        var names = FolderPath.Parse(path, out var start);
        var current = start.Kind switch
        {
            FolderPath.StartKind.Role => FolderWithRole(start.Role, create),
            FolderPath.StartKind.Nid => CopiedFolder(start.Nid) ?? throw new ArgumentException(
                $"The file has no folder 0x{start.Nid.Value:X} at or below the top of its folders that can take items.", nameof(path)),
            _ => _topState,
        };
        if (current == null) return null;

        string? key = current.Key;
        foreach (var name in names)
        {
            FolderState? next;
            if (key != null)
            {
                key = FolderPath.Key(key, name);
                _folderByPath.TryGetValue(key, out next);
            }
            else
            {
                // Below a folder no path leads to, such as the second of two of the same name, its own folders count.
                next = current.Children.Find(c => c.Source?.IsSearchFolder != true && string.Equals(c.Name, name, StringComparison.OrdinalIgnoreCase));
            }

            if (next == null)
            {
                if (!create) return null;
                next = NewChild(current, name, null);
                if (key != null)
                {
                    next.Key = key;
                    _folderByPath[key] = next;
                }
            }
            current = next;
        }
        if (!string.IsNullOrEmpty(containerClass) && TakesContainerClass(current))
            current.ContainerClass = containerClass;
        return current;
    }

    // The folder with a role. A store always has its deleted items folder; the folder of another role is, if no
    // folder has the role, the one of its English name at the top, which is made if need be and given the role.
    private FolderState? FolderWithRole(SpecialFolder kind, bool create)
    {
        if (_specialFolders.TryGetValue(kind, out var folder)) return folder;
        if (kind == SpecialFolder.DeletedItems) return _deletedState;
        if (!create) return null;
        folder = GetFolder(FolderPath.FromNames(EnglishName(kind)), null, create: true)!;
        SetSpecialFolder(folder, kind);
        return folder;
    }

    private static string EnglishName(SpecialFolder kind) => kind switch
    {
        SpecialFolder.Inbox => "Inbox",
        SpecialFolder.Outbox => "Outbox",
        SpecialFolder.SentItems => "Sent Items",
        SpecialFolder.DeletedItems => DeletedItemsName,
        SpecialFolder.Drafts => "Drafts",
        SpecialFolder.Calendar => "Calendar",
        SpecialFolder.Contacts => "Contacts",
        SpecialFolder.Tasks => "Tasks",
        SpecialFolder.Notes => "Notes",
        SpecialFolder.Journal => "Journal",
        _ => throw new ArgumentOutOfRangeException(nameof(kind), kind, "There is no such folder role."),
    };

    // A folder of the file copied or changed, at or below the top of its folders and no search folder.
    private FolderState? CopiedFolder(Nid nid) => _copiedFolders.TryGetValue(nid.Value, out var folder) ? folder : null;

    /// <summary>
    /// The path <see cref="FolderPath.FromNames"/> gives for <paramref name="folder"/>, from the top of the folders;
    /// null for a folder that is not below the top, or one with a name on the way that such a path cannot give.
    /// </summary>
    internal string? PathOf(FolderState folder)
    {
        if (folder.Key != null) return FolderPath.FromKey(folder.Key);
        var byNid = new Dictionary<uint, FolderState>();
        foreach (var f in _allFolders) byNid.TryAdd(f.Nid.Value, f);
        var names = new List<string>();
        var seen = new HashSet<uint>();
        FolderState? current = folder;
        while (current != null && current != _topState && seen.Add(current.Nid.Value))
        {
            names.Add(current.Name);
            current = byNid.TryGetValue(current.ParentNid.Value, out var parent) ? parent : null;
        }
        // A folder whose name a path cannot give, empty or with the separator of paths in it, has no path.
        if (current != _topState || !names.TrueForAll(FolderPath.CanName)) return null;
        names.Reverse();
        return FolderPath.FromNames(names.ToArray());
    }

    // The class the items of a folder ask for (IPF.Contact for a contact) goes only to a folder that does not say
    // yet what it holds: one made in this change, still empty, without a class and without a role. A folder of the
    // file copied or changed, the built-in Deleted Items, or a folder that holds other items keeps what it is.
    private bool TakesContainerClass(FolderState folder) =>
        string.IsNullOrEmpty(folder.ContainerClass)
        && folder.Source == null
        && folder != _deletedState
        && folder.MessageCount == 0
        && !_specialFolders.ContainsValue(folder);

    /// <summary>
    /// Gives <paramref name="folder"/> the role of one of Outlook's standard folders, so Outlook shows
    /// and uses it as such (the Inbox, Sent Items, the default calendar and so on). A role has one
    /// folder: naming another replaces the earlier one. A folder without a container class gets the
    /// one that goes with the role.
    /// </summary>
    public void SetSpecialFolder(FolderState folder, SpecialFolder kind)
    {
        if (folder == null) throw new ArgumentNullException(nameof(folder));
        _specialFolders[kind] = folder;
        if (string.IsNullOrEmpty(folder.ContainerClass))
            folder.ContainerClass = DefaultContainerClass(kind);
    }

    private static string DefaultContainerClass(SpecialFolder kind)
    {
        switch (kind)
        {
            case SpecialFolder.Calendar: return ContainerClasses.Appointments;
            case SpecialFolder.Contacts: return ContainerClasses.Contacts;
            case SpecialFolder.Tasks: return ContainerClasses.Tasks;
            case SpecialFolder.Notes: return ContainerClasses.Notes;
            case SpecialFolder.Journal: return ContainerClasses.Journal;
            default: return ContainerClasses.Mail;
        }
    }

    // A folder named as the deleted items folder takes the place of the built-in one, which is
    // dropped unless something was put in it.
    private void ResolveDeletedItems()
    {
        if (!_specialFolders.TryGetValue(SpecialFolder.DeletedItems, out var named) || named == _deletedState) return;
        if (_deletedState.MessageCount == 0 && _deletedState.Children.Count == 0)
        {
            _allFolders.Remove(_deletedState);
            _topState.Children.Remove(_deletedState);
            foreach (var key in _folderByPath.Where(kv => kv.Value == _deletedState).Select(kv => kv.Key).ToList())
                _folderByPath.Remove(key);
        }
        _deletedState = named;
    }

    /// <summary>Streams a message into <paramref name="folder"/>, releasing its body/attachment bytes after write.</summary>
    /// <remarks>
    /// If writing the message fails, for instance because an attachment cannot be read, everything
    /// written for it is undone before the exception is passed on: the store is as it was, and the
    /// next message can be added. Only when the undoing fails is the store left damaged
    /// (<see cref="IsDamaged"/>).
    /// </remarks>
    public void AddMessage(FolderState folder, MessageItem m)
    {
        if (folder == null) throw new ArgumentNullException(nameof(folder));
        if (m == null) throw new ArgumentNullException(nameof(m));
        if (IsDamaged) throw new InvalidOperationException("The store is damaged by an earlier failure and cannot take more items.");
        ValidateSize(m);
        ValidateDepth(m);

        var mark = _ndb.CreateMark();
        uint recipientRowId = _nextRecipientRowId;
        try
        {
            AddMessageCore(folder, m);
        }
        catch
        {
            try
            {
                _ndb.RollbackTo(mark);
                _nextRecipientRowId = recipientRowId;
            }
            catch
            {
                IsDamaged = true;
            }
            throw;
        }

        // Only now, when the message is in the file for good: moving rows out of memory is no part of adding it.
        if (_rowsInMemory >= Math.Max(1, MaxRowsInMemory) && !_spoolFailed) SpoolRows();
    }

    // Sizes are 32-bit in the format, so an item that cannot be described is refused before any of
    // it is written.
    private static void ValidateSize(MessageItem m)
    {
        long total = 0;
        foreach (var attachment in m.Attachments)
        {
            long length = attachment.OpenContent != null ? attachment.ContentLength : attachment.Content.Length;
            if (length > MaxItemBytes)
                throw new NotSupportedException($"The attachment '{attachment.FileName}' is {length:N0} bytes; the largest an Outlook data file can hold is {MaxItemBytes:N0} bytes.");
            total += length;
        }
        if (total > MaxItemBytes)
            throw new NotSupportedException($"The attachments of '{m.Subject}' are {total:N0} bytes in all; the largest message an Outlook data file can hold is {MaxItemBytes:N0} bytes.");
    }

    // A message attached to a message is written from within the writing of that message, one level of the stack
    // for each. An item nested deeper than any mail is, by a mistake or by intent, is refused before any of it is
    // written, instead of ending the process with a stack overflow.
    private static void ValidateDepth(MessageItem m)
    {
        var pending = new Stack<(MessageItem Item, int Depth)>();
        pending.Push((m, 0));
        while (pending.Count > 0)
        {
            var (item, depth) = pending.Pop();
            foreach (var attachment in item.Attachments)
            {
                if (attachment.EmbeddedMessage == null) continue;
                if (depth >= PstConstants.MaxAttachedMessageDepth)
                    throw new NotSupportedException($"'{m.Subject}' holds messages attached to messages more than {PstConstants.MaxAttachedMessageDepth} deep.");
                pending.Push((attachment.EmbeddedMessage, depth + 1));
            }
        }
    }

    private void AddMessageCore(FolderState folder, MessageItem m)
    {
        m.Nid = new Nid(NidType.NormalMessage, _nextMessageIdx++);
        int flags = EffectiveFlags(m);
        string topic = m.ConversationTopic ?? Conversation.StripSubjectPrefixes(m.Subject);
        var (pcBid, subBid, messageSize) = StageMessage(m, flags, topic);
        _ndb.AddNode(m.Nid, pcBid, subBid, folder.Nid);

        // The row first: what fails here (a date no file time can hold) must fail before the folder counts it.
        var row = new ContentsRow
        {
            RowId = m.Nid.Value,
            MessageClass = m.MessageClass,
            Subject = m.Subject,
            Sender = m.SenderName,
            DisplayTo = m.DisplayTo,
            DisplayCc = m.DisplayCc,
            ConversationTopic = topic,
            ConversationIndex = m.ConversationIndex,
            Flags = flags,
            Importance = (int)m.Importance,
            Sensitivity = (int)m.Sensitivity,
            DeliveryFileTime = m.DeliveryTimeUtc.ToFileTimeUtc(),
            SubmitFileTime = m.SubmitTimeUtc.ToFileTimeUtc(),
            LastModFileTime = m.LastModificationTimeUtc.ToFileTimeUtc(),
            Size = messageSize, // must equal the message's PidTagMessageSize (scanpst compares them)
        };
        folder.MessageCount++;
        if ((m.Flags & PstMessageFlags.Read) == 0) folder.UnreadCount++;
        folder.Rows.Add(row);
        _rowsInMemory++;
        _pendingRowBytes += RowBytes(row);
    }

    // ----- What is still to be written -----

    // At most what the property context of a folder, its three tables and its row in the hierarchy table of its
    // parent take, apart from the rows of its contents table (a new folder takes about 1.3 KB).
    private static long FolderBytes(string name) => 4096 + 4L * name.Length;

    // At most what a row of a message in a contents table of a copied folder takes, whose values are not known
    // before the table is written. Outlook keeps long values of a row (the names of many recipients) in subnodes.
    private const long CopiedRowBytes = 2048;

    // At most what the store's own nodes take: its property context, the search and receive folder tables, the
    // nodes of the search root and the finder.
    private const long StoreBytes = 128 * 1024;

    // At most what a row adds to the contents table of its folder: its cells, its record in the row index, and
    // each value of variable length in the heap, with half as much again for the room a heap page may leave unused
    // (two values of a little more than a third of a page fill no more than two thirds of it), or, when it is too
    // long for the heap, in a block and a subnode of its own.
    private static long RowBytes(in ContentsRow row) =>
        ContentsRowBytes + 8 + Variable(16) // the conversation ID
        + Variable(row.MessageClass) + Variable(row.Subject) + Variable(row.Sender) + Variable(row.DisplayTo)
        + Variable(row.DisplayCc) + Variable(row.ConversationTopic) + Variable(row.ConversationIndex?.Length ?? 0);

    private static long Variable(string? text) => Variable(2L * (text?.Length ?? 0));

    private static long Variable(long bytes) => bytes <= HeapOnNodeBuilder.MaxItemSize
        ? (bytes + 2) * 3 / 2
        : bytes + (bytes / PstConstants.MaxBlockDataSize + 2) * (PstConstants.BlockTrailerSize + PstConstants.BlockAlignment) + 64;

    /// <summary>
    /// At most how many bytes completing the store adds to a new file: the folders, their tables with the rows of
    /// every message added, the store's own nodes, the names of the named properties and the two B-trees. An export
    /// rolls into a new part before this would no longer fit. 0 for a file changed in place, which does not roll.
    /// </summary>
    internal long BytesToComplete()
    {
        if (_writer == null) return 0;
        long data = _pendingFolderBytes + _pendingRowBytes + StoreBytes + _named.EncodedBytes;
        long folders = _allFolders.Count;
        // Tables and property contexts take many blocks that are not full: one for every 2 KB is more than they take.
        return _writer.BytesToFinish(data, blocks: data / 2048 + 4 * folders + 64, nodes: 4 * folders + 32);
    }

    /// <summary>
    /// At most about how many bytes writing <paramref name="m"/> adds to a new file: its attachments, with the
    /// messages attached to it, its texts and its properties, and the blocks they take. An export rolls into a new
    /// part before an item that would not fit. Never fails: what <see cref="AddMessage"/> refuses (an item nested
    /// too deeply, a list holding null) is counted as far as it can be, and refused there.
    /// </summary>
    internal static long EstimatedBytes(MessageItem m)
    {
        if (m == null) throw new ArgumentNullException(nameof(m));
        long bytes = 0;
        // Iterative, and no deeper than AddMessage allows, as an item may attach itself.
        var pending = new Stack<(MessageItem Item, int Depth)>();
        pending.Push((m, 0));
        while (pending.Count > 0)
        {
            var (item, depth) = pending.Pop();
            // The property context, the tables of recipients and attachments, and what is not counted below.
            bytes += 8 * 1024 + (item.ConversationIndex?.Length ?? 0) + 2 * (
                Length(item.MessageClass) + Length(item.Subject) + Length(item.Body) + Length(item.BodyHtml)
                + Length(item.DisplayTo) + Length(item.DisplayCc) + Length(item.DisplayBcc) + Length(item.SenderName)
                + Length(item.SenderEmail) + Length(item.ConversationTopic) + Length(item.InReplyTo)
                + Length(item.References) + Length(item.TransportHeaders) + Length(item.InternetMessageId));
            foreach (string category in item.Categories) bytes += 16 + 2 * Length(category);
            foreach (var recipient in item.Recipients.Concat(item.ReplyTo))
                bytes += 512 + 4 * (Length(recipient?.DisplayName) + Length(recipient?.EmailAddress));
            foreach (var property in item.Properties) bytes += 16 + (property?.ValueLength ?? 0);
            foreach (var named in item.NamedProperties) bytes += 16 + (named?.Data.Length ?? 0);
            foreach (var attachment in item.Attachments)
            {
                if (attachment == null) continue;
                bytes += 1024 + 2 * (Length(attachment.FileName) + Length(attachment.MimeType) + Length(attachment.ContentId));
                if (attachment.EmbeddedMessage != null)
                {
                    if (depth < PstConstants.MaxAttachedMessageDepth) pending.Push((attachment.EmbeddedMessage, depth + 1));
                }
                else
                {
                    bytes += attachment.OpenContent != null ? Math.Max(0, attachment.ContentLength) : attachment.Content?.Length ?? 0;
                }
            }
        }
        // Block trailers and alignment, the blocks that list the blocks of a long value, the pages of the
        // allocation maps, and the end of a region a block does not fit in.
        return bytes + bytes / 16;
    }

    private static long Length(string? text) => text?.Length ?? 0;

    private static int EffectiveFlags(MessageItem m)
    {
        var flags = m.Flags;
        // Every attachment counts, also a picture the body shows: scanpst derives the flag from the
        // attachment table. What keeps such a picture out of the attachment list is its hidden flag.
        if (m.Attachments.Count > 0) flags |= PstMessageFlags.HasAttachments;
        if (m.IsDraft) flags |= PstMessageFlags.Unsent;
        if (m.IsFromMe) flags |= PstMessageFlags.FromMe;
        return (int)flags;
    }

    // Moves the rows held in memory to the temporary file. Where that cannot be done (no room, no directory for
    // temporary files) the rows stay where they are, which costs memory and nothing else: a run of rows leaves the
    // memory only once all of it is in the file.
    private void SpoolRows()
    {
        try
        {
            _rowSpool ??= new RowSpool(SpoolDirectory);
            foreach (var folder in _allFolders)
            {
                if (folder.Rows.Count == 0) continue;
                folder.SpooledRows.Add((_rowSpool.Append(folder.Rows), folder.Rows.Count));
                folder.Rows.Clear();
            }
            _rowsInMemory = 0;
        }
        catch (Exception ex) when (ex is System.IO.IOException or UnauthorizedAccessException)
        {
            _spoolFailed = true;
        }
    }

    // The rows of a folder, in the order the messages were added.
    private IEnumerable<ContentsRow> RowsOf(FolderState folder)
    {
        foreach (var (offset, count) in folder.SpooledRows)
            foreach (var row in _rowSpool!.Read(offset, count))
                yield return row;
        foreach (var row in folder.Rows)
            yield return row;
    }

    /// <summary>Releases the temporary file holding the folder listings, if one was needed.</summary>
    public void Dispose()
    {
        _rowSpool?.Dispose();
        _rowSpool = null;
    }

    /// <summary>Builds the folder objects, store, and named-property map, then finalizes the file.</summary>
    public PstHeader Complete()
    {
        if (IsDamaged) throw new InvalidOperationException("The store is damaged by an earlier failure and cannot be completed.");
        // What completes the store may use the space kept for it past the regions the items may fill.
        _writer?.BeginCompletion();
        if (_copy != null)
        {
            CompleteCopy();
            if (_updater == null) return _writer!.Finalize();
            _updater.DeleteUntouched(_copyNodes);
            return _updater.Commit();
        }
        ResolveDeletedItems();
        foreach (var folder in _allFolders) BuildFolderObject(folder);
        Dispose(); // the folder listings are written; the temporary file is no longer needed
        BuildStorePc();
        BuildStoreSkeleton();
        BuildNameToIdMap();
        return _writer!.Finalize();
    }

    private FolderState NewFolder(string name, Nid nid, Nid parentNid, string? containerClass)
    {
        var fs = new FolderState { Nid = nid, ParentNid = parentNid, Name = name, ContainerClass = containerClass };
        _allFolders.Add(fs);
        _pendingFolderBytes += FolderBytes(name);
        return fs;
    }

    private FolderState NewChild(FolderState parent, string name, string? containerClass)
    {
        var fs = NewFolder(name, new Nid(NidType.NormalFolder, _nextFolderIdx++), parent.Nid, containerClass);
        parent.Children.Add(fs);
        return fs;
    }

    // ----- Folder objects (built at Complete from accumulated state) -----

    private void BuildFolderObject(FolderState f)
    {
        var pc = new PropertyContextBuilder()
            .Add(Property.Unicode(PropertyTags.DisplayName, f.Name))
            .Add(Property.Int32(PropertyTags.ContentCount, f.MessageCount))
            .Add(Property.Int32(PropertyTags.ContentUnreadCount, f.UnreadCount))
            .Add(Property.Bool(PropertyTags.Subfolders, f.Children.Count > 0))
            .Add(Property.Int32(PropertyTags.PstHiddenCount, 0))
            .Add(Property.Int32(PropertyTags.PstHiddenUnread, 0));
        if (!string.IsNullOrEmpty(f.ContainerClass))
            pc.Add(Property.Unicode(PropertyTags.ContainerClass, f.ContainerClass!));
        // Outlook looks up the default folders that are not mail folders on the root folder and on
        // the Inbox (MS-OXOSFLD 2.2.3).
        if (f.Nid.Value == Nid.RootFolder.Value || (_specialFolders.TryGetValue(SpecialFolder.Inbox, out var inbox) && inbox == f))
        {
            AddSpecialFolderId(pc, PropertyTags.IpmAppointmentEntryId, SpecialFolder.Calendar);
            AddSpecialFolderId(pc, PropertyTags.IpmContactEntryId, SpecialFolder.Contacts);
            AddSpecialFolderId(pc, PropertyTags.IpmJournalEntryId, SpecialFolder.Journal);
            AddSpecialFolderId(pc, PropertyTags.IpmNoteEntryId, SpecialFolder.Notes);
            AddSpecialFolderId(pc, PropertyTags.IpmTaskEntryId, SpecialFolder.Tasks);
            AddSpecialFolderId(pc, PropertyTags.IpmDraftsEntryId, SpecialFolder.Drafts);
        }
        var (pcBid, pcSub) = Stage(pc.Build());
        _ndb.AddNode(f.Nid, pcBid, pcSub, f.ParentNid);

        var hier = AddColumns(new TableContextBuilder(), HierarchyColumns);
        foreach (var sub in f.Children)
            hier.AddRow(sub.Nid.Value, HierarchyCells(sub));
        var (hierBid, hierSub) = Stage(hier.Build());
        _ndb.AddNode(new Nid(NidType.HierarchyTable, f.Nid.Index), hierBid, hierSub, NoNid);

        var contents = AddColumns(new TableContextBuilder(), ContentsColumns).Write(new TableBlocks(_ndb));
        foreach (var row in RowsOf(f))
            contents.AddRow(row.RowId, ContentsCells(row));
        var (contBid, contSub) = Stage(contents);
        _ndb.AddNode(new Nid(NidType.ContentsTable, f.Nid.Index), contBid, contSub, NoNid);

        var fai = AddColumns(new TableContextBuilder(), AssocContentsColumns);
        var (faiBid, faiSub) = Stage(fai.Build());
        _ndb.AddNode(new Nid(NidType.AssocContentsTable, f.Nid.Index), faiBid, faiSub, NoNid);
    }

    // The row of a folder in its parent's hierarchy table.
    private static Dictionary<uint, byte[]> HierarchyCells(FolderState sub)
    {
        var row = new Dictionary<uint, byte[]>
        {
            [Col(PropertyTags.DisplayName, PropertyType.String)] = Utf16(sub.Name),
            [Col(PropertyTags.ContentCount, PropertyType.Integer32)] = BitConverter.GetBytes(sub.MessageCount),
            [Col(PropertyTags.ContentUnreadCount, PropertyType.Integer32)] = BitConverter.GetBytes(sub.UnreadCount),
            [Col(PropertyTags.Subfolders, PropertyType.Boolean)] = new[] { (byte)(HasSubfolders(sub) ? 1 : 0) },
            [Col(PropertyTags.PstHiddenCount, PropertyType.Integer32)] = BitConverter.GetBytes(0),
            [Col(PropertyTags.PstHiddenUnread, PropertyType.Integer32)] = BitConverter.GetBytes(0),
        };
        if (!string.IsNullOrEmpty(sub.ContainerClass))
            row[Col(PropertyTags.ContainerClass, PropertyType.String)] = Utf16(sub.ContainerClass!);
        return row;
    }

    // The row of a message in its folder's contents table.
    private static Dictionary<uint, byte[]> ContentsCells(ContentsRow row)
    {
        var cells = new Dictionary<uint, byte[]>
        {
            [Col(PropertyTags.MessageClass, PropertyType.String)] = Utf16(row.MessageClass),
            [Col(PropertyTags.Subject, PropertyType.String)] = Utf16(row.Subject),
            [Col(PropertyTags.SentRepresentingName, PropertyType.String)] = Utf16(row.Sender),
            [Col(PropertyTags.MessageFlags, PropertyType.Integer32)] = BitConverter.GetBytes(row.Flags),
            [Col(PropertyTags.MessageDeliveryTime, PropertyType.Time)] = BitConverter.GetBytes(row.DeliveryFileTime),
            [Col(PropertyTags.MessageSize, PropertyType.Integer32)] = BitConverter.GetBytes(row.Size),
            [Col(PropertyTags.Importance, PropertyType.Integer32)] = BitConverter.GetBytes(row.Importance),
            [Col(PropertyTags.Sensitivity, PropertyType.Integer32)] = BitConverter.GetBytes(row.Sensitivity),
            [Col(PropertyTags.MessageStatus, PropertyType.Integer32)] = BitConverter.GetBytes(0),
            [Col(PropertyTags.ClientSubmitTime, PropertyType.Time)] = BitConverter.GetBytes(row.SubmitFileTime),
            [Col(PropertyTags.LastModificationTime, PropertyType.Time)] = BitConverter.GetBytes(row.LastModFileTime),
            [Col(PropertyTags.ConversationTopic, PropertyType.String)] = Utf16(row.ConversationTopic),
        };
        if (row.ConversationIndex != null && row.ConversationIndex.Length > 0)
            cells[Col(PropertyTags.ConversationIndex, PropertyType.Binary)] = row.ConversationIndex;
        if (!string.IsNullOrEmpty(row.DisplayTo))
            cells[Col(PropertyTags.DisplayTo, PropertyType.String)] = Utf16(row.DisplayTo);
        if (!string.IsNullOrEmpty(row.DisplayCc))
            cells[Col(PropertyTags.DisplayCc, PropertyType.String)] = Utf16(row.DisplayCc);
        return cells;
    }

    // ----- Messages (streamed on arrival) -----

    private void AddSpecialFolderId(PropertyContextBuilder pc, ushort propId, SpecialFolder kind)
    {
        if (_specialFolders.TryGetValue(kind, out var folder))
            pc.Add(Property.Binary(propId, EntryId.ForNode(_storeUid, folder.Nid)));
    }

    // Writes a message's blocks and returns where its property context and its subnodes are, with
    // its size. The caller makes it a node of a folder, or a subnode of an attachment when the
    // message is attached to another one.
    private (Bid pc, Bid sub, int size) StageMessage(MessageItem m, int flags, string topic)
    {
        // PidTagMessageSize (0x0E08) is a computed property: scanpst recomputes it and reports "row
        // doesn't match sub-object" when the stored value differs. What it computes is the number of
        // data bytes the message occupies: the payload of every data block of the message's property
        // context and of all its subnodes (recipient table, attachment table, attachments and spilled
        // values), not counting the blocks that only hold the trees together. Verified against the
        // values scanpst writes when it repairs a file, for messages with and without recipients,
        // attachments and spilled values. So the subnodes are staged first and their bytes counted,
        // and the property context is built last, once the total is known.
        var subEntries = new List<SlEntry>();
        var recipients = BuildRecipientTable(m);
        long dataBytes = DataBytes(recipients);
        var (recipData, recipSub) = Stage(recipients);
        subEntries.Add(new SlEntry(Nid.RecipientTable, recipData, recipSub));
        if (m.Attachments.Count > 0) dataBytes += AddAttachmentSubnodes(m, subEntries);

        var props = new List<Property>
        {
            Property.Unicode(PropertyTags.MessageClass, m.MessageClass),
            Property.Int32(PropertyTags.MessageFlags, flags),
            Property.Int32(PropertyTags.Importance, (int)m.Importance),
            Property.Int32(PropertyTags.Sensitivity, (int)m.Sensitivity),
            Property.Int32(PropertyTags.MessageStatus, 0),
            Property.Unicode(PropertyTags.ConversationTopic, topic),
            Property.Unicode(PropertyTags.Subject, m.Subject),
            Property.Unicode(PropertyTags.Body, m.Body),
            Property.Unicode(PropertyTags.SenderName, m.SenderName),
            Property.Unicode(PropertyTags.SenderEmailAddress, m.SenderEmail),
            Property.Unicode(PropertyTags.SentRepresentingName, m.SenderName),
            Property.Unicode(PropertyTags.SentRepresentingEmailAddress, m.SenderEmail),
            Property.Time(PropertyTags.MessageDeliveryTime, m.DeliveryTimeUtc),
            Property.Time(PropertyTags.ClientSubmitTime, m.SubmitTimeUtc),
            Property.Time(PropertyTags.CreationTime, m.CreationTimeUtc),
            Property.Time(PropertyTags.LastModificationTime, m.LastModificationTimeUtc),
            Property.Binary(PropertyTags.SearchKey, NewGuid().ToByteArray()),
        };
        if (!string.IsNullOrEmpty(m.BodyHtml))
        {
            props.Add(new Property(PropertyTags.Html, PropertyType.Binary, Encoding.UTF8.GetBytes(m.BodyHtml!)));
            props.Add(Property.Int32(PropertyTags.NativeBody, NativeBodyHtml));
            // The HTML is stored as UTF-8 bytes; without the code page a reader has to guess, and
            // non-ASCII text comes out garbled when the HTML itself declares no charset.
            props.Add(Property.Int32(PropertyTags.InternetCodepage, PropertyTags.CodepageUtf8));
        }
        else
        {
            props.Add(Property.Int32(PropertyTags.NativeBody, NativeBodyPlain));
        }
        AddSender(m, props);
        AddReplyTo(m, props);
        // An empty "To" is left out: scanpst removes the property from an item without recipients,
        // which every contact, appointment, task and note is.
        if (!string.IsNullOrEmpty(m.DisplayTo))
            props.Add(Property.Unicode(PropertyTags.DisplayTo, m.DisplayTo));
        if (!string.IsNullOrEmpty(m.DisplayCc))
            props.Add(Property.Unicode(PropertyTags.DisplayCc, m.DisplayCc));
        if (!string.IsNullOrEmpty(m.DisplayBcc))
            props.Add(Property.Unicode(PropertyTags.DisplayBcc, m.DisplayBcc));
        if (!string.IsNullOrEmpty(m.InternetMessageId))
            props.Add(Property.Unicode(PropertyTags.InternetMessageId, m.InternetMessageId!));
        if (m.ConversationIndex != null && m.ConversationIndex.Length > 0)
            props.Add(Property.Binary(PropertyTags.ConversationIndex, m.ConversationIndex));
        if (!string.IsNullOrEmpty(m.InReplyTo))
            props.Add(Property.Unicode(PropertyTags.InReplyToId, m.InReplyTo!));
        if (!string.IsNullOrEmpty(m.References))
            props.Add(Property.Unicode(PropertyTags.InternetReferences, m.References!));
        if (!string.IsNullOrEmpty(m.TransportHeaders))
            props.Add(Property.Unicode(PropertyTags.TransportMessageHeaders, m.TransportHeaders!));
        if (m.Categories.Count > 0)
        {
            var keywords = NamedProperty.MultipleText(PropertySets.PublicStrings, ItemsLids.Keywords, m.Categories);
            props.Add(new Property(_named.Resolve(keywords), keywords.Type, keywords.Data));
        }
        AddFollowUpFlag(m, props);
        foreach (var p in m.Properties) props.Add(p);
        foreach (var np in m.NamedProperties) props.Add(new Property(_named.Resolve(np), np.Type, np.Data));

        // The size is a 32-bit value stored inside its own property record, so its value does not
        // change the layout: the property context is built once to measure it and once to store it.
        int messageSize = checked((int)(dataBytes + DataBytes(BuildMessagePc(props, 0))));
        var (pcBid, subBid) = Stage(BuildMessagePc(props, messageSize), subEntries);
        return (pcBid, subBid, messageSize);
    }

    // What Outlook needs to treat the sender as someone it can reply to: the kind of address, and
    // an entry id and a search key built from it. Items without a sender address get none of it.
    private static void AddSender(MessageItem m, List<Property> props)
    {
        if (string.IsNullOrEmpty(m.SenderEmail)) return;

        const string Smtp = "SMTP";
        byte[] entryId = EntryId.OneOff(string.IsNullOrEmpty(m.SenderName) ? m.SenderEmail : m.SenderName, Smtp, m.SenderEmail);
        byte[] searchKey = EntryId.SearchKey(Smtp, m.SenderEmail);
        props.Add(Property.Unicode(PropertyTags.SenderAddressType, Smtp));
        props.Add(Property.Unicode(PropertyTags.SentRepresentingAddressType, Smtp));
        props.Add(Property.Binary(PropertyTags.SenderEntryId, entryId));
        props.Add(Property.Binary(PropertyTags.SentRepresentingEntryId, entryId));
        props.Add(Property.Binary(PropertyTags.SenderSearchKey, searchKey));
        props.Add(Property.Binary(PropertyTags.SentRepresentingSearchKey, searchKey));
        props.Add(Property.Unicode(PropertyTags.SenderSmtpAddress, m.SenderEmail));
        props.Add(Property.Unicode(PropertyTags.SentRepresentingSmtpAddress, m.SenderEmail));
    }

    private static void AddReplyTo(MessageItem m, List<Property> props)
    {
        if (m.ReplyTo.Count == 0) return;

        var entryIds = new List<byte[]>();
        var names = new List<string>();
        foreach (var r in m.ReplyTo)
        {
            string name = string.IsNullOrEmpty(r.DisplayName) ? r.EmailAddress : r.DisplayName;
            names.Add(name);
            entryIds.Add(EntryId.OneOff(name, r.AddressType, r.EmailAddress));
        }
        props.Add(Property.Unicode(PropertyTags.ReplyRecipientNames, string.Join("; ", names)));
        props.Add(Property.Binary(PropertyTags.ReplyRecipientEntries, EntryId.FlatList(entryIds)));
    }

    private static LtpContent BuildMessagePc(List<Property> props, int messageSize)
    {
        var pc = new PropertyContextBuilder();
        foreach (var p in props) pc.Add(p);
        pc.Add(Property.Int32(PropertyTags.MessageSize, messageSize));
        return pc.Build();
    }

    // The data bytes Stage() stores for a property or table context: its heap blocks, the values
    // spilled to subnodes and a spilled row matrix.
    private static long DataBytes(LtpContent content)
    {
        long bytes = 0;
        foreach (var block in content.MainBlocks) bytes += block.Length;
        foreach (var sn in content.Subnodes) bytes += sn.StreamSource != null ? sn.StreamLength : sn.Data!.Length;
        if (content.RowMatrix is RowMatrixSpill rm) bytes += DataTreeBuilder.RowMatrixDataSize(rm.Rows.Length, rm.RowSize);
        return bytes;
    }

    // The follow-up flag (MS-OXOFLAG). The status drives the flag column of the message list; the
    // request text is what Outlook shows in the info bar of the message.
    private void AddFollowUpFlag(MessageItem m, List<Property> props)
    {
        if (m.FollowUpFlag == FollowUpFlag.None) return;

        var request = NamedProperty.Text(PropertySets.Common, ItemsLids.FlagRequest, ItemsLids.FlagRequestFollowUp);
        props.Add(new Property(_named.Resolve(request), request.Type, request.Data));

        if (m.FollowUpFlag == FollowUpFlag.Flagged)
        {
            props.Add(Property.Int32(PropertyTags.FlagStatus, PropertyTags.FlagStatusFlagged));
            props.Add(Property.Int32(PropertyTags.FollowupIcon, PropertyTags.FollowupIconRed));
            props.Add(Property.Int32(PropertyTags.ToDoItemFlags, PropertyTags.ToDoTimeFlagged));
        }
        else
        {
            props.Add(Property.Int32(PropertyTags.FlagStatus, PropertyTags.FlagStatusComplete));
            if (m.FlagCompleteTimeUtc.HasValue)
                props.Add(Property.Time(PropertyTags.FlagCompleteTime, m.FlagCompleteTimeUtc.Value));
        }
    }

    // Stages the attachment table and the attachments, and returns the data bytes they occupy.
    private long AddAttachmentSubnodes(MessageItem m, List<SlEntry> subEntries)
    {
        long dataBytes = 0;
        var attachTable = new TableContextBuilder()
            .AddColumn(PropertyTags.AttachSize, PropertyType.Integer32)
            .AddColumn(PropertyTags.AttachMethod, PropertyType.Integer32)
            .AddColumn(PropertyTags.RenderingPosition, PropertyType.Integer32)
            .AddColumn(PropertyTags.AttachFilename, PropertyType.String)
            .AddColumn(PropertyTags.AttachLongFilename, PropertyType.String)
            .AddColumn(PropertyTags.DisplayName, PropertyType.String);

        for (int i = 0; i < m.Attachments.Count; i++)
        {
            var att = m.Attachments[i];
            var attachNid = new Nid(NidType.Attachment, (uint)i);

            // A message attached to the message is written first, as a message of its own; the
            // attachment then points at it and carries it as a subnode.
            List<SlEntry>? embeddedEntry = null;
            (Nid nid, int size)? embedded = null;
            if (att.EmbeddedMessage != null)
            {
                var inner = att.EmbeddedMessage;
                var innerNid = new Nid(NidType.NormalMessage, _nextMessageIdx++);
                string topic = inner.ConversationTopic ?? Conversation.StripSubjectPrefixes(inner.Subject);
                var (innerPc, innerSub, innerSize) = StageMessage(inner, EffectiveFlags(inner), topic);
                embedded = (innerNid, innerSize);
                embeddedEntry = new List<SlEntry> { new SlEntry(innerNid, innerPc, innerSub) };
                dataBytes += innerSize;
            }

            // The name comes from a mail or a file someone else wrote: what is kept of it is a name, not a path, and
            // nothing in it is hidden or turns the text around (see AttachmentNames). An attached message's name is
            // its subject, in which a slash is no path.
            string name = embedded.HasValue ? AttachmentNames.StripHidden(att.FileName) : AttachmentNames.Clean(att.FileName);
            var props = BuildAttachmentProps(att, name, i, embedded);
            int attachSize = AttachmentSize(props, embedded?.size ?? 0);
            int method = embedded.HasValue ? PropertyTags.AttachEmbeddedMessage : PropertyTags.AttachByValue;
            // The row repeats what the attachment itself says, and scanpst compares the two: an
            // attached message has a name to show but no file name.
            var row = new Dictionary<uint, byte[]>
            {
                [Col(PropertyTags.AttachSize, PropertyType.Integer32)] = BitConverter.GetBytes(attachSize),
                [Col(PropertyTags.AttachMethod, PropertyType.Integer32)] = BitConverter.GetBytes(method),
                [Col(PropertyTags.RenderingPosition, PropertyType.Integer32)] = BitConverter.GetBytes(PropertyTags.RenderingPositionNone),
                [Col(PropertyTags.DisplayName, PropertyType.String)] = Utf16(name),
            };
            if (!embedded.HasValue)
            {
                row[Col(PropertyTags.AttachFilename, PropertyType.String)] = Utf16(name);
                row[Col(PropertyTags.AttachLongFilename, PropertyType.String)] = Utf16(name);
            }
            attachTable.AddRow(attachNid.Value, row);

            var pc = new PropertyContextBuilder();
            foreach (var p in props) pc.Add(p);
            pc.Add(Property.Int32(PropertyTags.AttachSize, attachSize));
            var attachPc = pc.Build();
            dataBytes += DataBytes(attachPc);
            var (aData, aSub) = Stage(attachPc, embeddedEntry);
            subEntries.Add(new SlEntry(attachNid, aData, aSub));
        }

        var table = attachTable.Build();
        dataBytes += DataBytes(table);
        var (atData, atSub) = Stage(table);
        subEntries.Add(new SlEntry(Nid.AttachmentTable, atData, atSub));
        return dataBytes;
    }

    // The attachment's non-size properties, in one place so the size sum and the PC never drift.
    private static List<Property> BuildAttachmentProps(AttachmentItem att, string name, int number, (Nid nid, int size)? embedded)
    {
        var props = new List<Property>
        {
            Property.Int32(PropertyTags.AttachMethod, embedded.HasValue ? PropertyTags.AttachEmbeddedMessage : PropertyTags.AttachByValue),
            Property.Int32(PropertyTags.AttachNumber, number),
            Property.Int32(PropertyTags.RenderingPosition, PropertyTags.RenderingPositionNone),
            Property.Int32(PropertyTags.ObjectType, PropertyTags.ObjectTypeAttachment),
            Property.Unicode(PropertyTags.DisplayName, name),
        };
        if (embedded.HasValue)
        {
            // An object property holds the id of the subnode the object is in, and its size.
            var reference = new byte[8];
            BitConverter.GetBytes(embedded.Value.nid.Value).CopyTo(reference, 0);
            BitConverter.GetBytes(embedded.Value.size).CopyTo(reference, 4);
            props.Add(new Property(PropertyTags.AttachDataObject, PropertyType.Object, reference));
        }
        else
        {
            props.Add(Property.Unicode(PropertyTags.AttachFilename, name));
            props.Add(Property.Unicode(PropertyTags.AttachLongFilename, name));
            // Byte[] content is stored by value; a stream source is read on demand (never buffered).
            props.Add(att.OpenContent != null
                ? Property.BinaryStream(PropertyTags.AttachDataBinary, att.OpenContent, att.ContentLength)
                : Property.Binary(PropertyTags.AttachDataBinary, att.Content));
        }
        if (!string.IsNullOrEmpty(att.MimeType))
            props.Add(Property.Unicode(PropertyTags.AttachMimeTag, att.MimeType!));
        if (!string.IsNullOrEmpty(att.ContentId))
            props.Add(Property.Unicode(PropertyTags.AttachContentId, att.ContentId!));
        if (att.IsInline)
        {
            props.Add(Property.Int32(PropertyTags.AttachFlags, PropertyTags.AttachFlagMhtmlRef));
            // The body shows it, so the attachment list does not have to.
            props.Add(Property.Bool(PropertyTags.AttachmentHidden, true));
        }
        if (att.IsContactPhoto)
            props.Add(Property.Bool(PropertyTags.AttachmentContactPhoto, true));
        return props;
    }

    // PidTagAttachSize = sum of the attachment's property value byte-lengths (incl. the 4-byte size
    // property itself); overhead 0, confirmed against a real Outlook attachment. An attached message
    // counts with its own size in place of the 8-byte reference to it, which is the value scanpst
    // writes when it repairs such an attachment.
    private static int AttachmentSize(List<Property> props, int embeddedSize)
    {
        long s = 4 + embeddedSize; // PidTagAttachSize (0x0E20) int32 counts toward its own total
        foreach (var p in props)
            if (p.Type != PropertyType.Object) s += p.ValueLength; // ValueLength covers streamed data
        return checked((int)s);
    }

    private LtpContent BuildRecipientTable(MessageItem m)
    {
        var tc = new TableContextBuilder()
            .AddColumn(PropertyTags.RecipientType, PropertyType.Integer32)
            .AddColumn(PropertyTags.ObjectType, PropertyType.Integer32)
            .AddColumn(PropertyTags.RecipientFlags, PropertyType.Integer32)
            .AddColumn(PropertyTags.DisplayName, PropertyType.String)
            .AddColumn(PropertyTags.EmailAddress, PropertyType.String)
            .AddColumn(PropertyTags.AddressType, PropertyType.String)
            .AddColumn(PropertyTags.Responsibility, PropertyType.Boolean)
            .AddColumn(PropertyTags.RecordKey, PropertyType.Binary)
            .AddColumn(PropertyTags.EntryId, PropertyType.Binary)
            .AddColumn(PropertyTags.SearchKey, PropertyType.Binary)
            .AddColumn(PropertyTags.DisplayType, PropertyType.Integer32)
            .AddColumn(PropertyTags.AddressBookDisplayNamePrintable, PropertyType.String)
            .AddColumn(PropertyTags.SendRichInfo, PropertyType.Boolean)
            .AddColumn(PropertyTags.RecipientTrackStatus, PropertyType.Integer32);
        foreach (var r in m.Recipients)
        {
            // The entry id and search key are what lets Outlook address a reply to the recipient.
            byte[] entryId = EntryId.OneOff(r.DisplayName, r.AddressType, r.EmailAddress);
            var cells = new Dictionary<uint, byte[]>
            {
                [Col(PropertyTags.RecordKey, PropertyType.Binary)] = entryId,
                [Col(PropertyTags.EntryId, PropertyType.Binary)] = entryId,
                [Col(PropertyTags.SearchKey, PropertyType.Binary)] = EntryId.SearchKey(r.AddressType, r.EmailAddress),
                [Col(PropertyTags.RecipientType, PropertyType.Integer32)] = BitConverter.GetBytes((int)r.RecipientType),
                [Col(PropertyTags.ObjectType, PropertyType.Integer32)] = BitConverter.GetBytes(PropertyTags.ObjectTypeMailUser),
                [Col(PropertyTags.RecipientFlags, PropertyType.Integer32)] = BitConverter.GetBytes(
                    PropertyTags.RecipFlagSendable | (r.IsOrganizer ? PropertyTags.RecipFlagOrganizer : 0)),
                [Col(PropertyTags.DisplayName, PropertyType.String)] = Utf16(r.DisplayName),
                [Col(PropertyTags.EmailAddress, PropertyType.String)] = Utf16(r.EmailAddress),
                [Col(PropertyTags.AddressType, PropertyType.String)] = Utf16(r.AddressType),
                [Col(PropertyTags.Responsibility, PropertyType.Boolean)] = new byte[] { 0 },
                [Col(PropertyTags.DisplayType, PropertyType.Integer32)] = BitConverter.GetBytes(0),
                [Col(PropertyTags.AddressBookDisplayNamePrintable, PropertyType.String)] = Utf16(r.DisplayName),
                [Col(PropertyTags.SendRichInfo, PropertyType.Boolean)] = new byte[] { 0 },
            };
            if (r.TrackStatus.HasValue)
                cells[Col(PropertyTags.RecipientTrackStatus, PropertyType.Integer32)] = BitConverter.GetBytes((int)r.TrackStatus.Value);
            tc.AddRow(_nextRecipientRowId++, cells);
        }
        return tc.Build();
    }

    private void BuildStorePc()
    {
        int folderMask = PropertyTags.FolderMaskIpmSubtree | PropertyTags.FolderMaskWastebasket | PropertyTags.FolderMaskFinder;
        if (_specialFolders.ContainsKey(SpecialFolder.Inbox)) folderMask |= PropertyTags.FolderMaskInbox;
        if (_specialFolders.ContainsKey(SpecialFolder.Outbox)) folderMask |= PropertyTags.FolderMaskOutbox;
        if (_specialFolders.ContainsKey(SpecialFolder.SentItems)) folderMask |= PropertyTags.FolderMaskSentmail;

        var pc = new PropertyContextBuilder()
            .Add(Property.Binary(PropertyTags.RecordKey, _storeUid))
            .Add(Property.Unicode(PropertyTags.DisplayName, StoreDisplayName))
            .Add(Property.Int32(PropertyTags.PstPassword, 0))
            .Add(Property.Int32(PropertyTags.ValidFolderMask, folderMask))
            .Add(Property.Int32(PropertyTags.ReplFlags, 0))
            .Add(Property.Binary(PropertyTags.ReplVersionHistory, Array.Empty<byte>()))
            .Add(Property.Bool(PropertyTags.PstLrNoRestrictions, true))
            .Add(Property.Int32(PropertyTags.PstIdsToPids, 0))
            .Add(Property.Int32(PropertyTags.PstStoreVersion, 0))
            .Add(Property.Binary(PropertyTags.IpmSubTreeEntryId, EntryId.ForNode(_storeUid, _topState.Nid)))
            .Add(Property.Binary(PropertyTags.IpmWastebasketEntryId, EntryId.ForNode(_storeUid, _deletedState.Nid)))
            .Add(Property.Binary(PropertyTags.FinderEntryId, EntryId.ForNode(_storeUid, _finderState.Nid)));
        AddSpecialFolderId(pc, PropertyTags.IpmOutboxEntryId, SpecialFolder.Outbox);
        AddSpecialFolderId(pc, PropertyTags.IpmSentMailEntryId, SpecialFolder.SentItems);
        var (bid, sub) = Stage(pc.Build());
        _ndb.AddNode(Nid.MessageStore, bid, sub, NoNid);
    }

    // Store-level template/system objects Outlook expects in every store (MS-PST 2.4). Column schemas
    // taken byte-for-byte from a real blank Outlook PST (decoded reference). Missing these yields
    // scanpst "missing template / receive folder table / outgoing queue / search …" and an Outlook
    // "out of memory" mount failure. Templates are empty TCs (schema only).
    private void BuildStoreSkeleton()
    {
        // Hierarchy / contents / FAI / search-contents folder-table templates (NIDs 0x60D-0x610).
        StageStoreNode(new Nid(0x60D), AddColumns(new TableContextBuilder(), HierarchyColumns).Build());
        StageStoreNode(new Nid(0x60E), AddColumns(new TableContextBuilder(), ContentsColumns).Build());
        StageStoreNode(new Nid(0x60F), AddColumns(new TableContextBuilder(), AssocContentsColumns).Build());

        // Search-contents template (NID 0x610).
        StageStoreNode(new Nid(0x610), Tc(
            (0x0017, PropertyType.Integer32), (0x001A, PropertyType.String), (0x0036, PropertyType.Integer32),
            (0x0037, PropertyType.String), (0x0042, PropertyType.String), (0x0057, PropertyType.Boolean),
            (0x0058, PropertyType.Boolean), (0x0E03, PropertyType.String), (0x0E04, PropertyType.String),
            (0x0E05, PropertyType.String), (0x0E06, PropertyType.Time), (0x0E07, PropertyType.Integer32),
            (0x0E08, PropertyType.Integer32), (0x0E17, PropertyType.Integer32), (0x0E2A, PropertyType.Boolean),
            (0x3008, PropertyType.Time), (0x67F1, PropertyType.Integer32)));

        // Receive folder table (NID 0x62B): MessageClass + 0x6605 (delivery folder NID). One default
        // row (empty message class → the IPM subtree) so Outlook has a default receive folder.
        var receive = new TableContextBuilder()
            .AddColumn(0x001A, PropertyType.String)
            .AddColumn(0x6605, PropertyType.Integer32);
        receive.AddRow(_topState.Nid.Value, new Dictionary<uint, byte[]>
        {
            [Col(0x001A, PropertyType.String)] = Utf16(string.Empty),
            [Col(0x6605, PropertyType.Integer32)] = BitConverter.GetBytes((int)_topState.Nid.Value),
        });
        // The Inbox is the folder that receives the "IPM" message classes, which is how Outlook finds it.
        if (_specialFolders.TryGetValue(SpecialFolder.Inbox, out var inbox))
            receive.AddRow(inbox.Nid.Value, new Dictionary<uint, byte[]>
            {
                [Col(0x001A, PropertyType.String)] = Utf16("IPM"),
                [Col(0x6605, PropertyType.Integer32)] = BitConverter.GetBytes((int)inbox.Nid.Value),
            });
        StageStoreNode(Nid.ReceiveFolderTable, receive.Build());

        // Outgoing queue table (NID 0x64C): empty.
        StageStoreNode(new Nid(0x64C), Tc(
            (0x0039, PropertyType.Time), (0x0E10, PropertyType.Integer32), (0x0E14, PropertyType.Integer32)));

        // Attachment-table template (NID 0x671).
        StageStoreNode(Nid.AttachmentTable, Tc(
            (PropertyTags.AttachSize, PropertyType.Integer32), (PropertyTags.AttachFilename, PropertyType.String),
            (PropertyTags.AttachMethod, PropertyType.Integer32), (PropertyTags.RenderingPosition, PropertyType.Integer32)));

        // Recipient-table template (NID 0x692).
        StageStoreNode(Nid.RecipientTable, Tc(
            (PropertyTags.RecipientType, PropertyType.Integer32), (PropertyTags.Responsibility, PropertyType.Boolean),
            (PropertyTags.RecordKey, PropertyType.Binary), (PropertyTags.ObjectType, PropertyType.Integer32),
            (PropertyTags.EntryId, PropertyType.Binary), (PropertyTags.DisplayName, PropertyType.String),
            (PropertyTags.AddressType, PropertyType.String), (PropertyTags.EmailAddress, PropertyType.String),
            (PropertyTags.SearchKey, PropertyType.Binary), (PropertyTags.DisplayType, PropertyType.Integer32),
            (PropertyTags.AddressBookDisplayNamePrintable, PropertyType.String), (PropertyTags.SendRichInfo, PropertyType.Boolean)));

        // Misc templates (NIDs 0x6B6/0x6D7/0x6F8) observed in a real store.
        StageStoreNode(new Nid(0x6B6), Tc(
            (0x0E33, PropertyType.Integer64), (0x0E37, PropertyType.Binary), (0x0E38, PropertyType.Integer32)));
        StageStoreNode(new Nid(0x6D7), Tc(
            (0x001A, PropertyType.String), (0x0E30, PropertyType.Binary), (0x0E31, PropertyType.Binary),
            (0x0E33, PropertyType.Integer64), (0x0E34, PropertyType.Binary), (0x0E38, PropertyType.Integer32),
            (0x0E3E, PropertyType.Binary)));
        StageStoreNode(new Nid(0x6F8), Tc(
            (0x0E33, PropertyType.Integer64), (0x3007, PropertyType.Time)));

        // Search root folder object (NID 0x2223): a search folder. Its PC mirrors a folder PC (so the
        // root hierarchy row Outlook builds for it matches) but it uses a search-contents table, not the
        // normal folder-table triple.
        var searchPc = new PropertyContextBuilder()
            .Add(Property.Unicode(PropertyTags.DisplayName, _searchRoot.Name))
            .Add(Property.Int32(PropertyTags.ContentCount, 0))
            .Add(Property.Int32(PropertyTags.ContentUnreadCount, 0))
            .Add(Property.Bool(PropertyTags.Subfolders, false))
            .Add(Property.Int32(PropertyTags.PstHiddenCount, 0))
            .Add(Property.Int32(PropertyTags.PstHiddenUnread, 0));
        var (srBid, srSub) = Stage(searchPc.Build());
        _ndb.AddNode(_searchRoot.Nid, srBid, srSub, _searchRoot.ParentNid); // parent = root folder

        // Search-contents table (NID 0x2230) — same schema as the search-contents template.
        StageStoreNode(new Nid(0x2230), Tc(
            (0x0017, PropertyType.Integer32), (0x001A, PropertyType.String), (0x0036, PropertyType.Integer32),
            (0x0037, PropertyType.String), (0x0042, PropertyType.String), (0x0057, PropertyType.Boolean),
            (0x0058, PropertyType.Boolean), (0x0E03, PropertyType.String), (0x0E04, PropertyType.String),
            (0x0E05, PropertyType.String), (0x0E06, PropertyType.Time), (0x0E07, PropertyType.Integer32),
            (0x0E08, PropertyType.Integer32), (0x0E17, PropertyType.Integer32), (0x0E2A, PropertyType.Boolean),
            (0x3008, PropertyType.Time), (0x67F1, PropertyType.Integer32)));

        // Search criteria object (NID 0x2227): PC with the single search-state property.
        StageStoreNode(new Nid(0x2227),
            new PropertyContextBuilder().Add(Property.Int32(0x660B, 0)).Build());

        // Search-management skeleton nodes Outlook expects to exist (empty NBT entries).
        foreach (uint nid in new uint[] { 0x1E1, 0x261, 0xE41, 0xEC1, 0xF21, 0x2226 })
            _ndb.AddNode(new Nid(nid), NoBid, NoBid, NoNid);

        // Search activity list (NID 0x201): the NIDs of the store's search folders. scanpst reports
        // "SAL missing entry" for a search folder that is not listed, and lists it when it repairs.
        _ndb.AddNode(Nid.SearchActivityList, DataTreeBuilder.Build(_ndb, BitConverter.GetBytes(_searchRoot.Nid.Value)), NoBid, NoNid);

        // NID 0xC01, which scanpst calls the HMP: a heap (client signature 0x9C) holding a BTH that
        // maps a 16-byte replication id to the NID of the folder or message carrying it. Nothing in
        // this store has such an id, so the map is empty; without the node scanpst reports "HMP not
        // found - creating". These are the bytes of the node in a store Outlook itself created.
        _ndb.AddNode(new Nid(0xC01), DataTreeBuilder.Build(_ndb, EmptyReplicationIdMap), NoBid, NoNid);
    }

    private static readonly byte[] EmptyReplicationIdMap =
    {
        0x18, 0x00, 0xEC, 0x9C,                         // HNHDR: page map at 0x18, heap signature, client signature
        0x20, 0x00, 0x00, 0x00,                         // user root: the first heap item
        0x00, 0x00, 0x00, 0x00,                         // fill levels
        0x40, 0x00, 0x00, 0x00,                         // item 1: the HID of the BTH header (item 2)
        0xB5, 0x10, 0x04, 0x00, 0x00, 0x00, 0x00, 0x00, // item 2: BTH header, 16-byte keys, 4-byte data, no records
        0x02, 0x00, 0x00, 0x00, 0x0C, 0x00, 0x10, 0x00, 0x18, 0x00, // page map: two items
    };

    // Builds an empty Table Context with the given data columns (LtpRowId/LtpRowVer added automatically).
    private static LtpContent Tc(params (ushort id, PropertyType type)[] cols)
    {
        var tc = new TableContextBuilder();
        foreach (var c in cols) tc.AddColumn(c.id, c.type);
        return tc.Build();
    }

    private void StageStoreNode(Nid nid, LtpContent content)
    {
        var (bid, sub) = Stage(content);
        _ndb.AddNode(nid, bid, sub, NoNid);
    }

    private void BuildNameToIdMap()
    {
        var pc = new PropertyContextBuilder()
            .Add(Property.Int32(PropertyTags.NameidBucketCount, NamedPropertyRegistry.BucketCount))
            .Add(Property.Binary(PropertyTags.NameidStreamGuid, _named.GuidStream()))
            .Add(Property.Binary(PropertyTags.NameidStreamEntry, _named.EntryStream()))
            .Add(Property.Binary(PropertyTags.NameidStreamString, _named.StringStream()));
        foreach (var bucket in _named.Buckets())
            pc.Add(Property.Binary((ushort)(PropertyTags.NameidBucketBase + bucket.Key), bucket.Value));
        var (bid, sub) = Stage(pc.Build());
        _ndb.AddNode(Nid.NameToIdMap, bid, sub, NoNid);
    }

    private (Bid data, Bid sub) Stage(LtpContent content, IEnumerable<SlEntry>? extraSubnodes = null)
    {
        Bid dataBid = DataTreeBuilder.BuildFromBlocks(_ndb, content.MainBlocks);

        var entries = new List<SlEntry>();
        foreach (var sn in content.Subnodes)
        {
            // A streamed value (e.g. a large attachment) is read straight to disk block by block;
            // an in-memory value is byte-split as before.
            Bid valueBid = sn.StreamSource != null
                ? DataTreeBuilder.BuildFromStream(_ndb, sn.StreamSource, sn.StreamLength)
                : DataTreeBuilder.Build(_ndb, sn.Data!);
            entries.Add(new SlEntry(sn.Nid, valueBid, NoBid));
        }
        if (content.RowMatrix is RowMatrixSpill rm)
            // A subnode row matrix is row-aligned across data-tree blocks: each non-final block holds
            // floor(8176/rowSize) whole rows padded to 8176, so the reader can index row N by
            // (N / rowsPerBlock, N % rowsPerBlock). Rows must NOT span block boundaries.
            entries.Add(new SlEntry(rm.Nid, DataTreeBuilder.BuildRowMatrix(_ndb, rm.Rows, rm.RowSize), NoBid));
        if (extraSubnodes != null) entries.AddRange(extraSubnodes);

        // One SLBLOCK, or several under a SIBLOCK when a table spills many cells (a folder with
        // thousands of mails) or a message carries very many attachments.
        Bid subBid = entries.Count > 0 ? SubnodeBlockBuilder.Build(_ndb, entries) : NoBid;
        return (dataBid, subBid);
    }

    // Finishes a table that was written row by row (TableContextBuilder.Write with a TableBlocks): its blocks are
    // in the file already, what is left are the lists over them.
    private static (Bid data, Bid sub) Stage(TableContextWriter table)
    {
        Nid? rowMatrix = table.Finish();
        return ((TableBlocks)table.Sink).Complete(rowMatrix);
    }

    // Writes the blocks of a table as they fill, so that the contents table of a folder with very many messages is
    // never held as a whole.
    private sealed class TableBlocks : TableContextWriter.ISink
    {
        private readonly NdbOutput _ndb;
        private readonly SortedList<int, (Bid Bid, int Length)> _heap = new SortedList<int, (Bid, int)>();
        private readonly List<Bid> _rowBids = new List<Bid>();
        private readonly List<int> _rowLengths = new List<int>();
        private readonly List<SlEntry> _subnodes = new List<SlEntry>();

        public TableBlocks(NdbOutput ndb) => _ndb = ndb;

        // The blocks of the heap are written as they come, and listed in their order.
        public void HeapBlock(int index, byte[] block) => _heap.Add(index, (_ndb.AddBlock(block), block.Length));

        // A block of rows holds whole rows only. All but the last are stored as full blocks, as every block of a
        // data tree but the last has to be (see DataTreeBuilder.BuildRowMatrix); what follows the rows is unused.
        public void RowBlock(byte[] rows, bool last)
        {
            if (!last && rows.Length < PstConstants.MaxBlockDataSize) Array.Resize(ref rows, PstConstants.MaxBlockDataSize);
            _rowBids.Add(_ndb.AddBlock(rows));
            _rowLengths.Add(rows.Length);
        }

        public void LargeCell(Nid nid, byte[] data) => _subnodes.Add(new SlEntry(nid, DataTreeBuilder.Build(_ndb, data), NoBid));

        public (Bid data, Bid sub) Complete(Nid? rowMatrix)
        {
            Bid data = DataTreeBuilder.BuildFromWrittenBlocks(_ndb, _heap.Values.Select(b => b.Bid).ToList(), _heap.Values.Select(b => b.Length).ToList());
            if (rowMatrix is Nid nid)
                _subnodes.Add(new SlEntry(nid, DataTreeBuilder.BuildFromWrittenBlocks(_ndb, _rowBids, _rowLengths), NoBid));
            return (data, _subnodes.Count > 0 ? SubnodeBlockBuilder.Build(_ndb, _subnodes) : NoBid);
        }
    }

    // The columns of every folder's hierarchy, contents and FAI table: the ones this writer fills and the "template"
    // columns Outlook requires (MS-PST 2.4.4.x). The columns must exist in the schema even when a row leaves them
    // absent; a missing column makes Outlook misread the row layout. Obscure replication/view tags use literals.
    private static readonly (ushort Id, PropertyType Type)[] HierarchyColumns =
    {
        (PropertyTags.DisplayName, PropertyType.String),
        (PropertyTags.ContentCount, PropertyType.Integer32),
        (PropertyTags.ContentUnreadCount, PropertyType.Integer32),
        (PropertyTags.Subfolders, PropertyType.Boolean),
        (PropertyTags.ContainerClass, PropertyType.String),   // 0x3613
        (0x0E30, PropertyType.Binary),        // PidTagReplItemid
        (0x0E33, PropertyType.Integer64),     // PidTagReplChangenum
        (0x0E34, PropertyType.Binary),        // PidTagReplVersionHistory
        (0x0E38, PropertyType.Integer32),     // PidTagReplFlags
        (PropertyTags.PstHiddenCount, PropertyType.Integer32),  // 0x6635
        (PropertyTags.PstHiddenUnread, PropertyType.Integer32), // 0x6636
    };

    private static readonly (ushort Id, PropertyType Type)[] ContentsColumns =
    {
        (PropertyTags.MessageClass, PropertyType.String),
        (PropertyTags.Subject, PropertyType.String),
        (PropertyTags.SentRepresentingName, PropertyType.String),
        (PropertyTags.MessageFlags, PropertyType.Integer32),
        (PropertyTags.MessageDeliveryTime, PropertyType.Time),
        (PropertyTags.MessageSize, PropertyType.Integer32),
        (PropertyTags.DisplayTo, PropertyType.String),
        (PropertyTags.Importance, PropertyType.Integer32),      // 0x0017
        (PropertyTags.Sensitivity, PropertyType.Integer32),     // 0x0036
        (PropertyTags.ClientSubmitTime, PropertyType.Time),     // 0x0039
        (0x0057, PropertyType.Boolean),       // PidTagMessageToMe
        (0x0058, PropertyType.Boolean),       // PidTagMessageCcMe
        (PropertyTags.ConversationTopic, PropertyType.String),  // 0x0070
        (0x0071, PropertyType.Binary),        // PidTagConversationIndex
        (0x0E03, PropertyType.String),        // PidTagDisplayCc
        (PropertyTags.MessageStatus, PropertyType.Integer32),   // 0x0E17
        (0x1097, PropertyType.Integer32),     // PidTagItemTemporaryFlags
        (PropertyTags.LastModificationTime, PropertyType.Time), // 0x3008
        (0x3013, PropertyType.Binary),        // PidTagConversationId
        (0x65C6, PropertyType.Integer32),     // PidTagSecureSubmitFlags
        (0x0E30, PropertyType.Binary),        // PidTagReplItemid
        (0x0E33, PropertyType.Integer64),     // PidTagReplChangenum
        (0x0E34, PropertyType.Binary),        // PidTagReplVersionHistory
        (0x0E38, PropertyType.Integer32),     // PidTagReplFlags
        (0x0E3C, PropertyType.Binary),        // replication
        (0x0E3D, PropertyType.Binary),        // replication
    };

    // The cells of a row of a contents table: the row ID and its version, each value of a fixed size up to 8 bytes,
    // and a reference of 4 bytes to any other in the heap; and the bits that say which cells exist. Declared after
    // ContentsColumns, which it is computed from.
    private static readonly long ContentsRowBytes = 8
        + ContentsColumns.Sum(c => PropertyTypes.FixedSize(c.Type) is > 0 and <= 8 ? PropertyTypes.FixedSize(c.Type) : 4)
        + (ContentsColumns.Length + 2 + 7) / 8;

    private static readonly (ushort Id, PropertyType Type)[] AssocContentsColumns =
    {
        (PropertyTags.MessageClass, PropertyType.String),
        (PropertyTags.MessageFlags, PropertyType.Integer32),    // 0x0E07
        (PropertyTags.MessageStatus, PropertyType.Integer32),   // 0x0E17
        (PropertyTags.DisplayName, PropertyType.String),        // 0x3001
        (0x7003, PropertyType.Integer32),     // view descriptor flags
        (0x7004, PropertyType.Binary),        // view descriptor link
        (0x7005, PropertyType.Binary),        // view descriptor view folder
        (0x7006, PropertyType.String),        // view descriptor name
        (0x7007, PropertyType.Integer32),     // view descriptor version
        (0x6800, PropertyType.String),        // user-config
        (0x6803, PropertyType.Boolean),       // user-config
        (0x6805, PropertyType.MultipleInteger32),
        (0x682F, PropertyType.String),        // user-config (roaming dictionary)
    };

    // Adds the columns the table does not have yet.
    private static TableContextBuilder AddColumns(TableContextBuilder tc, (ushort Id, PropertyType Type)[] columns)
    {
        foreach (var (id, type) in columns)
            if (!tc.HasColumn(Col(id, type))) tc.AddColumn(id, type);
        return tc;
    }

    private static uint Col(ushort propId, PropertyType type) => TableContextBuilder.Tag(propId, type);
    private static byte[] Utf16(string s) => Encoding.Unicode.GetBytes(s ?? string.Empty);
}

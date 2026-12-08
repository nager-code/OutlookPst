using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using OutlookPst.Foundation;
using OutlookPst.Ltp;
using OutlookPst.Ndb;

namespace OutlookPst.Messaging;

/// <summary>What to change when a file is copied (see <see cref="StoreWriter.BeginCopy"/> and <see cref="PstExportSession.CreateCopy"/>).</summary>
public sealed class PstCopyOptions
{
    /// <summary>
    /// The messages and folders to leave out of the copy, by their node ID (<see cref="PstMessageSummary.Nid"/>,
    /// <see cref="PstFolder.Nid"/>). A folder is left out with everything in it. Messages of a folder's associated
    /// contents (views, rules) cannot be named, nor can the folders Outlook needs: the root, the top of the folders,
    /// the search root and the folders that hold a role, such as the Inbox or Deleted Items, with the folders above
    /// them.
    /// </summary>
    public ICollection<Nid> LeaveOut { get; } = new HashSet<Nid>();

    /// <summary>The display name of the copy; null keeps the name of the file copied.</summary>
    public string? StoreDisplayName { get; set; }

    /// <summary>
    /// Reported now and then while the nodes of the file are copied, which is most of the work and happens before
    /// <see cref="PstExportSession.CreateCopy"/> returns.
    /// </summary>
    public IProgress<PstCopyProgress>? Progress { get; set; }

    /// <summary>
    /// Stops the copy while its nodes are copied, and while the folders are written at the end. The copy then
    /// throws <see cref="OperationCanceledException"/>; <see cref="PstExportSession.CreateCopy"/> removes the file.
    /// </summary>
    public CancellationToken CancellationToken { get; set; }

    /// <summary>
    /// Called for each message whose data or attachments cannot be read; the message is then left out of the copy as
    /// if <see cref="LeaveOut"/> named it, and what was written of it is undone. Without it, such a message stops the
    /// copy with a <see cref="PstFormatException"/>. Only messages are skipped: a damaged folder or store node always
    /// stops the copy.
    /// </summary>
    public Action<Nid, PstFormatException>? DamagedMessage { get; set; }
}

/// <summary>How far a copy is: the nodes of the file copied so far, and in all.</summary>
public readonly record struct PstCopyProgress(int NodesCopied, int NodeCount);

// What the file being copied holds of a folder.
internal sealed class CopiedFolder
{
    public CopiedFolder(bool isSearchFolder) => IsSearchFolder = isSearchFolder;

    public bool IsSearchFolder { get; }

    // The nodes of the folder, by type: its property context, its tables, the queue and criteria of a search folder.
    public readonly Dictionary<NidType, NodeEntry> Nodes = new Dictionary<NidType, NodeEntry>();

    public PropertyContext Properties = null!;

    // What the folder's properties say, which its row in the hierarchy table of its parent repeats.
    public int MessageCount;
    public int UnreadCount;
    public bool HasSubfolders;
    public string? ContainerClass;

    // The folders under it.
    public readonly HashSet<uint> Children = new HashSet<uint>();

    // The rows of its contents table (of a search folder: its search contents table) that are left out.
    public readonly HashSet<uint> RemovedRows = new HashSet<uint>();
}

public sealed partial class StoreWriter
{
    private static readonly Nid ReceiveFolderTableNid = new Nid(0x62B);
    private static readonly Nid SearchActivityListNid = new Nid(0x201);
    private static readonly Nid SearchDomainNid = new Nid(0x261);
    private static readonly Nid SearchRootNid = new Nid(0x2223);
    private const ushort ReceiveFolderColumn = 0x6605;
    private const ushort ReceiveClassColumn = 0x001A;
    private const int ProgressNodes = 256;

    // The roles the root folder and the Inbox name (MS-OXOSFLD 2.2.3), and those the store itself names.
    private static readonly (ushort Id, SpecialFolder Kind)[] IpmEntryIds =
    {
        (PropertyTags.IpmAppointmentEntryId, SpecialFolder.Calendar),
        (PropertyTags.IpmContactEntryId, SpecialFolder.Contacts),
        (PropertyTags.IpmJournalEntryId, SpecialFolder.Journal),
        (PropertyTags.IpmNoteEntryId, SpecialFolder.Notes),
        (PropertyTags.IpmTaskEntryId, SpecialFolder.Tasks),
        (PropertyTags.IpmDraftsEntryId, SpecialFolder.Drafts),
    };

    private static readonly (ushort Id, SpecialFolder Kind, int Mask)[] StoreEntryIds =
    {
        (PropertyTags.IpmWastebasketEntryId, SpecialFolder.DeletedItems, PropertyTags.FolderMaskWastebasket),
        (PropertyTags.IpmOutboxEntryId, SpecialFolder.Outbox, PropertyTags.FolderMaskOutbox),
        (PropertyTags.IpmSentMailEntryId, SpecialFolder.SentItems, PropertyTags.FolderMaskSentmail),
    };

    private PstFile? _copy;
    private NodeCopier _copier = null!;
    private string _copyDisplayName = string.Empty;
    private CancellationToken _copyCancel;
    // The nodes of the store as a whole that are written at the end: copied, or written anew when they change.
    private readonly Dictionary<uint, NodeEntry> _copyStoreNodes = new Dictionary<uint, NodeEntry>();
    // The roles as the copied file gives them.
    private readonly Dictionary<SpecialFolder, FolderState> _copyRoles = new Dictionary<SpecialFolder, FolderState>();
    private readonly HashSet<uint> _leftOutFolders = new HashSet<uint>();

    /// <summary>
    /// Begins a store that is a copy of <paramref name="source"/>: its folders, messages, attachments, views, search
    /// folders and everything else it holds are taken over as they are, block by block, except what
    /// <see cref="PstCopyOptions.LeaveOut"/> names. Messages and folders can then be added as after
    /// <see cref="Begin"/>. Only the properties and tables of the folders that change are written anew: those that
    /// get or lose messages or subfolders, and their parents.
    /// </summary>
    /// <remarks>
    /// <paramref name="source"/> is only read, and must stay open until <see cref="Complete"/> returns: the folders
    /// are copied then, once it is known which of them change. Its folders are found by their names, from the top of
    /// its folders, as <see cref="GetOrCreateFolder"/> is given them, and keep their roles. A source that cannot be
    /// read is refused before anything is written.
    /// </remarks>
    /// <exception cref="NotSupportedException">The source is an OST file, or an ANSI PST of Outlook 97 to 2002.</exception>
    /// <exception cref="ArgumentException">
    /// <see cref="PstCopyOptions.LeaveOut"/> names something the file does not have, or a folder that cannot be left out.
    /// </exception>
    /// <exception cref="PstFormatException">The source is damaged.</exception>
    public void BeginCopy(PstOutputStream output, PstFile source, PstCopyOptions? options = null)
    {
        if (output == null) throw new ArgumentNullException(nameof(output));
        if (source == null) throw new ArgumentNullException(nameof(source));
        if (_begun) throw new InvalidOperationException("This StoreWriter has already begun.");
        if (source.IsOst)
            throw new NotSupportedException("An OST file cannot be copied into a PST: it is the offline copy of a mailbox and holds data of its own.");
        if (source.Format != PstFormat.Unicode)
            throw new NotSupportedException($"Only a Unicode PST (Outlook 2003 and later) can be copied as it is; this file has the {source.Format} format.");
        options ??= new PstCopyOptions();

        // Everything that decides what is copied is read first, so a file that cannot be read fails here, with
        // nothing written.
        var store = source.Store;
        byte[] storeUid = StoreUidOf(store);
        var nodes = new List<NodeEntry>();
        var nodeByNid = new Dictionary<uint, NodeEntry>();
        foreach (var entry in source.Nodes.EnumerateNodes())
            if (nodeByNid.TryAdd(entry.Nid.Value, entry))
                nodes.Add(entry);

        var folders = ReadCopiedFolders(source, nodes);
        if (!folders.TryGetValue(Nid.RootFolder.Value, out var root))
            throw new PstFormatException("The file is damaged: it has no root folder.");
        var top = store.IpmSubtree is { } ipm && folders.TryGetValue(ipm.Nid.Value, out var t)
            ? t
            : throw new PstFormatException("The file is damaged: it does not name the top of its folders.");
        var roles = new Dictionary<SpecialFolder, FolderState>();
        foreach (SpecialFolder kind in Enum.GetValues<SpecialFolder>())
            if (store.GetSpecialFolder(kind) is { } pf && folders.TryGetValue(pf.Nid.Value, out var rf))
                roles[kind] = rf;

        var needed = NeededFolders(source, store, folders, root, top, roles);
        var leftFolders = new HashSet<uint>();
        var dropped = new HashSet<uint>();
        foreach (var nid in options.LeaveOut)
        {
            if (nid.Type is NidType.NormalFolder or NidType.SearchFolder)
            {
                if (!folders.TryGetValue(nid.Value, out var folder))
                    throw new ArgumentException($"The file has no folder {nid}.", nameof(options));
                if (needed.Contains(nid.Value))
                    throw new ArgumentException($"The folder '{folder.Name}' ({nid}) cannot be left out: Outlook needs it, or a folder in it.", nameof(options));
                CollectSubtree(folder, leftFolders);
            }
            else if (nid.Type == NidType.NormalMessage)
            {
                if (!nodeByNid.TryGetValue(nid.Value, out var message))
                    throw new ArgumentException($"The file has no message {nid}.", nameof(options));
                dropped.Add(nid.Value);
                if (folders.TryGetValue(message.ParentNid.Value, out var parent))
                    parent.Source!.RemovedRows.Add(nid.Value);
            }
            else
            {
                throw new ArgumentException($"Only messages and folders can be left out, not {nid}.", nameof(options));
            }
        }
        foreach (var entry in nodes)
            if (entry.Nid.Type is NidType.NormalMessage or NidType.AssocMessage && leftFolders.Contains(entry.ParentNid.Value))
                dropped.Add(entry.Nid.Value);
        foreach (var folder in folders.Values)
            if (!leftFolders.Contains(folder.Nid.Value))
                folder.Children.RemoveAll(c => leftFolders.Contains(c.Nid.Value));
        CountRemainingRows(source, folders, leftFolders, dropped);

        _begun = true;
        _copy = source;
        _ndb = new NdbWriter(output);
        _ndb.ReserveNids(source.Header.Rgnid);
        _copier = new NodeCopier(source.Nodes, _ndb);
        _named = NamedPropertyRegistry.From(source.NamedProperties);
        _storeUid = storeUid;
        _copyDisplayName = store.DisplayName;
        StoreDisplayName = options.StoreDisplayName ?? store.DisplayName;
        _nextRecipientRowId = 1;
        (_nextFolderIdx, _nextMessageIdx) = NextIndexes(nodes, source.Header.Rgnid);

        foreach (var folder in folders.Values.OrderBy(f => f.Nid.Value))
            if (!leftFolders.Contains(folder.Nid.Value))
                _allFolders.Add(folder);
        _leftOutFolders.UnionWith(leftFolders);
        _topState = top;
        foreach (var (kind, folder) in roles)
        {
            _specialFolders[kind] = folder;
            _copyRoles[kind] = folder;
        }
        MapFolderPaths(top);

        // The messages and the nodes of the store are copied now; the folders, the store and its name-to-ID map at
        // Complete, written anew if they change.
        _copyCancel = options.CancellationToken;
        var progress = options.Progress;
        var damaged = new List<NodeEntry>();
        int done = 0;
        foreach (var entry in nodes)
        {
            if (++done % ProgressNodes == 0)
            {
                _copyCancel.ThrowIfCancellationRequested();
                progress?.Report(new PstCopyProgress(done, nodes.Count));
            }
            if (entry.Nid.Type is NidType.NormalFolder or NidType.SearchFolder || OwnerOf(entry.Nid, folders) != null)
                continue;
            if (dropped.Contains(entry.Nid.Value))
                continue;
            if (entry.Nid.Type == NidType.NormalMessage && options.DamagedMessage is { } report)
            {
                var mark = _ndb.CreateMark();
                try
                {
                    _copier.CopyNode(entry);
                }
                catch (PstFormatException ex)
                {
                    _ndb.RollbackTo(mark);
                    damaged.Add(entry);
                    report(entry.Nid, ex);
                }
                continue;
            }
            if (entry.Nid == Nid.MessageStore || entry.Nid == Nid.NameToIdMap
                || entry.Nid == ReceiveFolderTableNid || entry.Nid == SearchActivityListNid || entry.Nid == SearchDomainNid)
            {
                _copyStoreNodes[entry.Nid.Value] = entry;
                continue;
            }
            _copier.CopyNode(entry);
        }
        _copyCancel.ThrowIfCancellationRequested();

        // Messages that could not be read are left out like those named: their folders and the search folders that
        // list them are counted again.
        if (damaged.Count > 0)
        {
            foreach (var entry in damaged)
            {
                dropped.Add(entry.Nid.Value);
                if (folders.TryGetValue(entry.ParentNid.Value, out var parent))
                    parent.Source!.RemovedRows.Add(entry.Nid.Value);
            }
            CountRemainingRows(source, folders, leftFolders, dropped);
        }
        progress?.Report(new PstCopyProgress(nodes.Count, nodes.Count));
    }

    /// <summary>The roles of the copied folders, as paths that <see cref="GetOrCreateFolder"/> takes.</summary>
    internal IEnumerable<(string Path, SpecialFolder Kind)> CopiedRolePaths()
    {
        var byNid = new Dictionary<uint, FolderState>();
        foreach (var folder in _allFolders) byNid.TryAdd(folder.Nid.Value, folder);
        foreach (var (kind, folder) in _copyRoles)
        {
            var names = new List<string>();
            var seen = new HashSet<uint>();
            FolderState? current = folder;
            while (current != null && current != _topState && seen.Add(current.Nid.Value))
            {
                names.Add(current.Name);
                current = byNid.TryGetValue(current.ParentNid.Value, out var parent) ? parent : null;
            }
            if (current != _topState || names.Count == 0) continue;
            names.Reverse();
            yield return (FolderPath.FromNames(names.ToArray()), kind);
        }
    }

    // The 16-byte ID of the store, which the entry IDs of its folders and messages carry.
    private static byte[] StoreUidOf(PstStore store)
    {
        if (store.Properties.TryGetValue(PropertyTags.RecordKey, out var key) && ValueReader.Binary(key) is { Length: 16 } uid)
            return uid;
        if (store.Properties.TryGetValue(PropertyTags.IpmSubTreeEntryId, out var top)
            && ValueReader.Binary(top) is { Length: EntryId.Size } entryId)
            return entryId.AsSpan(4, 16).ToArray();
        return Guid.NewGuid().ToByteArray();
    }

    // The folders of the file, with the nodes that belong to them and what their properties say.
    private static Dictionary<uint, FolderState> ReadCopiedFolders(PstFile source, List<NodeEntry> nodes)
    {
        var folders = new Dictionary<uint, FolderState>();
        foreach (var entry in nodes)
        {
            if (entry.Nid.Type is not (NidType.NormalFolder or NidType.SearchFolder)) continue;
            var copied = new CopiedFolder(entry.Nid.Type == NidType.SearchFolder);
            copied.Nodes[entry.Nid.Type] = entry;
            folders[entry.Nid.Value] = new FolderState { Nid = entry.Nid, ParentNid = entry.ParentNid, Source = copied };
        }
        foreach (var entry in nodes)
            if (OwnerOf(entry.Nid, folders) is { } owner)
                owner.Source!.Nodes.TryAdd(entry.Nid.Type, entry);

        var encoding = source.Nodes.Options.AnsiEncoding;
        foreach (var folder in folders.Values)
        {
            var copied = folder.Source!;
            var pc = PropertyContext.Read(source.Nodes.OpenNode(copied.Nodes[folder.Nid.Type]));
            copied.Properties = pc;
            folder.Name = ValueReader.String(Find(pc, PropertyTags.DisplayName), encoding) ?? string.Empty;
            folder.ContainerClass = copied.ContainerClass = ValueReader.String(Find(pc, PropertyTags.ContainerClass), encoding);
            folder.MessageCount = copied.MessageCount = ValueReader.Int32(Find(pc, PropertyTags.ContentCount)) ?? 0;
            folder.UnreadCount = copied.UnreadCount = ValueReader.Int32(Find(pc, PropertyTags.ContentUnreadCount)) ?? 0;
            copied.HasSubfolders = ValueReader.Boolean(Find(pc, PropertyTags.Subfolders)) ?? false;
        }

        foreach (var folder in folders.Values.OrderBy(f => f.Nid.Value))
        {
            if (folder.Nid == Nid.RootFolder || folder.ParentNid == folder.Nid
                || !folders.TryGetValue(folder.ParentNid.Value, out var parent))
                continue;
            parent.Children.Add(folder);
            parent.Source!.Children.Add(folder.Nid.Value);
        }
        return folders;
    }

    private static PropertyValue? Find(PropertyContext pc, ushort id) => pc.TryGetValue(id, out var value) ? value : null;

    // The folder a node of a folder belongs to: its tables, and the update queue and criteria of a search folder,
    // carry the index of the folder's own ID.
    private static FolderState? OwnerOf(Nid nid, Dictionary<uint, FolderState> folders)
    {
        FolderState? Folder(NidType type) =>
            folders.TryGetValue(new Nid(type, nid.Index).Value, out var folder) ? folder : null;

        switch (nid.Type)
        {
            case NidType.HierarchyTable:
            case NidType.ContentsTable:
            case NidType.AssocContentsTable:
            case NidType.ContentsTableIndex:
                return Folder(NidType.NormalFolder);
            case NidType.SearchContentsTable:
            case NidType.SearchUpdateQueue:
            case NidType.SearchCriteriaObject:
            case NidType.SearchTableIndex:
                return Folder(NidType.SearchFolder) ?? Folder(NidType.NormalFolder);
            default:
                return null;
        }
    }

    // The folders that cannot be left out: those Outlook needs, those with a role, those mail is delivered to, and
    // the folders above all of them.
    private static HashSet<uint> NeededFolders(PstFile source, PstStore store, Dictionary<uint, FolderState> folders,
        FolderState root, FolderState top, Dictionary<SpecialFolder, FolderState> roles)
    {
        var needed = new List<FolderState> { root, top };
        if (folders.TryGetValue(SearchRootNid.Value, out var searchRoot)) needed.Add(searchRoot);
        if (store.Properties.TryGetValue(PropertyTags.FinderEntryId, out var finder)
            && ValueReader.Binary(finder) is { } finderId && store.TryGetNid(finderId, out var finderNid)
            && folders.TryGetValue(finderNid.Value, out var finderFolder))
            needed.Add(finderFolder);
        needed.AddRange(roles.Values);
        if (source.Nodes.TryGetNode(ReceiveFolderTableNid, out var receive))
            foreach (var row in TableContext.Read(receive).Rows)
                if (row.TryGetValue(ReceiveFolderColumn, out var target) && ValueReader.Int32(target) is { } nid
                    && folders.TryGetValue((uint)nid, out var folder))
                    needed.Add(folder);

        var result = new HashSet<uint>();
        foreach (var folder in needed)
        {
            var current = folder;
            while (result.Add(current.Nid.Value) && current.Nid != Nid.RootFolder
                && folders.TryGetValue(current.ParentNid.Value, out var parent))
                current = parent;
        }
        return result;
    }

    private static void CollectSubtree(FolderState folder, HashSet<uint> into)
    {
        var pending = new Stack<FolderState>();
        pending.Push(folder);
        while (pending.Count > 0)
        {
            var current = pending.Pop();
            if (!into.Add(current.Nid.Value)) continue;
            foreach (var child in current.Children) pending.Push(child);
        }
    }

    // A folder that loses rows: how many remain, and how many of them unread, as its table has them. A search
    // folder loses the rows of every message left out.
    private static void CountRemainingRows(PstFile source, Dictionary<uint, FolderState> folders,
        HashSet<uint> leftFolders, HashSet<uint> dropped)
    {
        if (dropped.Count == 0) return;
        foreach (var folder in folders.Values)
        {
            var copied = folder.Source!;
            if (leftFolders.Contains(folder.Nid.Value)) continue;
            var removed = copied.IsSearchFolder ? dropped : new HashSet<uint>(copied.RemovedRows);
            copied.RemovedRows.Clear();
            if (removed.Count == 0) continue;
            var tableType = copied.IsSearchFolder ? NidType.SearchContentsTable : NidType.ContentsTable;
            if (!copied.Nodes.TryGetValue(tableType, out var tableNode)) continue;

            int count = 0, unread = 0;
            foreach (var row in TableContext.Read(source.Nodes.OpenNode(tableNode)).Rows)
            {
                if (removed.Contains(row.RowId))
                {
                    copied.RemovedRows.Add(row.RowId);
                    continue;
                }
                count++;
                if (row.TryGetValue(PropertyTags.MessageFlags, out var flags) && ValueReader.Int32(flags) is { } f
                    && (f & PropertyTags.MsgFlagRead) == 0)
                    unread++;
            }
            if (copied.RemovedRows.Count == 0) continue;
            folder.MessageCount = count;
            folder.UnreadCount = unread;
        }
    }

    // The first free index for new folders and messages: past every one the file has, and past what its header
    // says it handed out.
    private static (uint Folder, uint Message) NextIndexes(List<NodeEntry> nodes, uint[] rgnid)
    {
        uint folder = 0x401, message = 0x10000;
        foreach (var entry in nodes)
        {
            uint next = entry.Nid.Index + 1;
            switch (entry.Nid.Type)
            {
                case NidType.NormalFolder:
                case NidType.HierarchyTable:
                case NidType.ContentsTable:
                case NidType.AssocContentsTable:
                case NidType.ContentsTableIndex:
                    folder = Math.Max(folder, next);
                    break;
                case NidType.NormalMessage:
                    message = Math.Max(message, next);
                    break;
            }
        }
        foreach (var type in new[] { NidType.NormalFolder, NidType.HierarchyTable, NidType.ContentsTable, NidType.AssocContentsTable })
            if (rgnid[(int)type] < Nid.MaxIndex / 2) folder = Math.Max(folder, rgnid[(int)type]);
        if (rgnid[(int)NidType.NormalMessage] < Nid.MaxIndex / 2) message = Math.Max(message, rgnid[(int)NidType.NormalMessage]);
        return (folder, message);
    }

    // Remembers the folders under the top of the folders by their paths. Search folders take no messages.
    private void MapFolderPaths(FolderState top)
    {
        var pending = new Stack<(FolderState Folder, string Key)>();
        var seen = new HashSet<uint> { top.Nid.Value };
        pending.Push((top, string.Empty));
        while (pending.Count > 0)
        {
            var (folder, key) = pending.Pop();
            foreach (var child in folder.Children)
            {
                if (child.Source?.IsSearchFolder == true || !seen.Add(child.Nid.Value)) continue;
                string childKey = FolderPath.Key(key, child.Name);
                _folderByPath.TryAdd(childKey, child);
                pending.Push((child, childKey));
            }
        }
    }

    // ----- Complete -----

    private void CompleteCopy()
    {
        var inbox = RoleOf(_specialFolders, SpecialFolder.Inbox);
        var oldInbox = RoleOf(_copyRoles, SpecialFolder.Inbox);
        bool inboxChanged = inbox != oldInbox;
        bool ipmRolesChanged = inboxChanged || IpmEntryIds.Any(e => RoleChanged(e.Kind));

        foreach (var folder in _allFolders)
        {
            _copyCancel.ThrowIfCancellationRequested();
            if (folder.Source == null)
            {
                BuildFolderObject(folder);
                continue;
            }
            bool namesRoles = ipmRolesChanged && (folder.Nid == Nid.RootFolder || folder == inbox || folder == oldInbox);
            CompleteCopiedFolder(folder, namesRoles);
        }
        Dispose(); // the folder listings are written; the temporary file is no longer needed

        bool storeRolesChanged = inboxChanged || StoreEntryIds.Any(e => RoleChanged(e.Kind));
        if (_copyStoreNodes.TryGetValue(Nid.MessageStore.Value, out var storeNode))
        {
            if (storeRolesChanged || StoreDisplayName != _copyDisplayName) WriteCopiedStorePc(storeNode);
            else _copier.CopyNode(storeNode);
        }

        bool hasReceiveTable = _copyStoreNodes.TryGetValue(ReceiveFolderTableNid.Value, out var receive);
        if (inboxChanged) WriteReceiveFolderTable(hasReceiveTable ? receive : null, oldInbox, inbox);
        else if (hasReceiveTable) _copier.CopyNode(receive);

        // The search activity list names search folders, the search domain the folders searched (by their index).
        var leftOutIndexes = new HashSet<uint>(_leftOutFolders.Select(nid => new Nid(nid).Index));
        if (_copyStoreNodes.TryGetValue(SearchActivityListNid.Value, out var searchList))
        {
            if (_leftOutFolders.Count > 0) WriteFolderList(searchList, nid => _leftOutFolders.Contains(nid));
            else _copier.CopyNode(searchList);
        }
        if (_copyStoreNodes.TryGetValue(SearchDomainNid.Value, out var searchDomain))
        {
            if (_leftOutFolders.Count > 0) WriteFolderList(searchDomain, nid => leftOutIndexes.Contains(new Nid(nid).Index));
            else _copier.CopyNode(searchDomain);
        }

        if (_named.HasNewNames) BuildNameToIdMap();
        else if (_copyStoreNodes.TryGetValue(Nid.NameToIdMap.Value, out var map)) _copier.CopyNode(map);
    }

    private static FolderState? RoleOf(Dictionary<SpecialFolder, FolderState> roles, SpecialFolder kind) =>
        roles.TryGetValue(kind, out var folder) ? folder : null;

    private bool RoleChanged(SpecialFolder kind) => RoleOf(_specialFolders, kind) != RoleOf(_copyRoles, kind);

    // True when folders were added under a copied folder, or left out of it.
    private static bool ChildrenChanged(FolderState folder)
    {
        var copied = folder.Source;
        if (copied == null) return false;
        if (folder.Children.Count != copied.Children.Count) return true;
        foreach (var child in folder.Children)
            if (!copied.Children.Contains(child.Nid.Value)) return true;
        return false;
    }

    // Whether a folder has subfolders; a copied folder whose subfolders stay says what the file says.
    private static bool HasSubfolders(FolderState folder) =>
        folder.Source != null && !ChildrenChanged(folder) ? folder.Source.HasSubfolders : folder.Children.Count > 0;

    // True when what the parent's hierarchy table says of a copied folder changes.
    private static bool RowChanged(FolderState folder)
    {
        var copied = folder.Source;
        return copied == null
            || folder.MessageCount != copied.MessageCount
            || folder.UnreadCount != copied.UnreadCount
            || HasSubfolders(folder) != copied.HasSubfolders
            || !string.Equals(folder.ContainerClass, copied.ContainerClass, StringComparison.Ordinal);
    }

    private void CompleteCopiedFolder(FolderState folder, bool namesRoles)
    {
        var copied = folder.Source!;
        bool contentsChanged = copied.RemovedRows.Count > 0 || folder.Rows.Count > 0 || folder.SpooledRows.Count > 0;
        bool hierarchyChanged = ChildrenChanged(folder) || folder.Children.Exists(RowChanged);
        bool propertiesChanged = namesRoles || RowChanged(folder);

        foreach (var (type, node) in copied.Nodes.OrderBy(n => n.Value.Nid.Value))
        {
            if (type == folder.Nid.Type)
            {
                if (propertiesChanged) WriteCopiedFolderPc(folder, namesRoles);
                else _copier.CopyNode(node);
                continue;
            }
            switch (type)
            {
                case NidType.HierarchyTable when hierarchyChanged:
                    WriteHierarchyTable(folder, node);
                    break;
                case NidType.ContentsTable when contentsChanged && !copied.IsSearchFolder:
                case NidType.SearchContentsTable when copied.RemovedRows.Count > 0 && copied.IsSearchFolder:
                    WriteContentsTable(folder, node);
                    break;
                case NidType.ContentsTableIndex when contentsChanged:
                case NidType.SearchTableIndex when copied.RemovedRows.Count > 0:
                    break; // an index over the rows of the old table would mislead
                default:
                    _copier.CopyNode(node);
                    break;
            }
        }
        if (copied.IsSearchFolder) return;
        if (hierarchyChanged && !copied.Nodes.ContainsKey(NidType.HierarchyTable)) WriteHierarchyTable(folder, null);
        if (contentsChanged && !copied.Nodes.ContainsKey(NidType.ContentsTable)) WriteContentsTable(folder, null);
    }

    // The properties of a copied folder, with what changed: its counts, whether it has subfolders, its container
    // class, and on the root folder and the Inbox the folders that hold a role.
    private void WriteCopiedFolderPc(FolderState folder, bool namesRoles)
    {
        var copied = folder.Source!;
        var props = new Dictionary<ushort, Property>();
        foreach (var value in copied.Properties.Values)
            props[value.Id] = CopyOf(value);
        props[PropertyTags.ContentCount] = Property.Int32(PropertyTags.ContentCount, folder.MessageCount);
        props[PropertyTags.ContentUnreadCount] = Property.Int32(PropertyTags.ContentUnreadCount, folder.UnreadCount);
        props[PropertyTags.Subfolders] = Property.Bool(PropertyTags.Subfolders, HasSubfolders(folder));
        if (!string.IsNullOrEmpty(folder.ContainerClass) && !string.Equals(folder.ContainerClass, copied.ContainerClass, StringComparison.Ordinal))
            props[PropertyTags.ContainerClass] = Property.Unicode(PropertyTags.ContainerClass, folder.ContainerClass!);
        if (namesRoles)
        {
            foreach (var (id, _) in IpmEntryIds) props.Remove(id);
            if (folder.Nid == Nid.RootFolder || folder == RoleOf(_specialFolders, SpecialFolder.Inbox))
                foreach (var (id, kind) in IpmEntryIds)
                    if (_specialFolders.TryGetValue(kind, out var target))
                        props[id] = Property.Binary(id, EntryId.ForNode(_storeUid, target.Nid));
        }

        var pc = new PropertyContextBuilder();
        foreach (var property in props.Values) pc.Add(property);
        var (bid, sub) = Stage(pc.Build());
        _ndb.AddNode(folder.Nid, bid, sub, folder.ParentNid);
    }

    // A property as the copied file has it. An object property refers to a subnode of its node, which a property
    // context written anew does not have.
    private static Property CopyOf(PropertyValue value)
    {
        if (value.Type == PropertyType.Object)
            throw new NotSupportedException($"The property {value.Tag} refers to an object of its own, which cannot be carried over.");
        return new Property(value.Id, value.Type, value.GetRawBytes());
    }

    // The hierarchy table of a copied folder: the rows of its table for the folders that stay, with their counts as
    // they are now, then the rows of the folders new to it.
    private void WriteHierarchyTable(FolderState folder, NodeEntry? node)
    {
        var tc = new TableContextBuilder();
        TableContext? table = node is { } n ? TableContext.Read(_copy!.Nodes.OpenNode(n)) : null;
        if (table != null) AddColumnsOf(tc, table);
        AddColumns(tc, HierarchyColumns);

        var pending = new Dictionary<uint, FolderState>();
        foreach (var child in folder.Children) pending.TryAdd(child.Nid.Value, child);
        if (table != null)
            foreach (var row in table.Rows)
                if (pending.Remove(row.RowId, out var child))
                    tc.AddRow(row.RowId, UpdatedHierarchyCells(CellsOf(row), child));
        foreach (var child in folder.Children)
            if (pending.Remove(child.Nid.Value))
                tc.AddRow(child.Nid.Value, HierarchyCells(child));

        var (bid, sub) = Stage(tc.Build());
        _ndb.AddNode(node?.Nid ?? new Nid(NidType.HierarchyTable, folder.Nid.Index), bid, sub, node?.ParentNid ?? NoNid);
    }

    private static Dictionary<uint, byte[]> UpdatedHierarchyCells(Dictionary<uint, byte[]> cells, FolderState child)
    {
        cells[Col(PropertyTags.ContentCount, PropertyType.Integer32)] = BitConverter.GetBytes(child.MessageCount);
        cells[Col(PropertyTags.ContentUnreadCount, PropertyType.Integer32)] = BitConverter.GetBytes(child.UnreadCount);
        cells[Col(PropertyTags.Subfolders, PropertyType.Boolean)] = new[] { (byte)(HasSubfolders(child) ? 1 : 0) };
        if (!string.IsNullOrEmpty(child.ContainerClass))
            cells[Col(PropertyTags.ContainerClass, PropertyType.String)] = Utf16(child.ContainerClass!);
        return cells;
    }

    // The contents table of a copied folder (the search contents table of a search folder): its rows without
    // those left out, then the rows of the messages added.
    private void WriteContentsTable(FolderState folder, NodeEntry? node)
    {
        var copied = folder.Source!;
        var tc = new TableContextBuilder();
        TableContext? table = node is { } n ? TableContext.Read(_copy!.Nodes.OpenNode(n)) : null;
        if (table != null) AddColumnsOf(tc, table);
        if (!copied.IsSearchFolder) AddColumns(tc, ContentsColumns);

        if (table != null)
            foreach (var row in table.Rows)
                if (!copied.RemovedRows.Contains(row.RowId))
                    tc.AddRow(row.RowId, CellsOf(row));
        foreach (var row in RowsOf(folder))
            tc.AddRow(row.RowId, ContentsCells(row));

        var (bid, sub) = Stage(tc.Build());
        _ndb.AddNode(node?.Nid ?? new Nid(NidType.ContentsTable, folder.Nid.Index), bid, sub, node?.ParentNid ?? NoNid);
    }

    // The columns of a copied table, but the two every table context starts with.
    private static void AddColumnsOf(TableContextBuilder tc, TableContext table)
    {
        foreach (var column in table.Columns)
        {
            uint tag = column.Tag.Value;
            if (tag == TableContextBuilder.TagLtpRowId || tag == TableContextBuilder.TagLtpRowVer || tc.HasColumn(tag)) continue;
            if (column.Tag.Type == PropertyType.Object)
                throw new NotSupportedException($"The column {column.Tag} of table {table.Node.Nid} refers to objects, which cannot be carried over.");
            tc.AddColumn(column.Tag.Id, column.Tag.Type);
        }
    }

    // The cells of a copied row, its row version included.
    private static Dictionary<uint, byte[]> CellsOf(TableRow row)
    {
        var cells = new Dictionary<uint, byte[]>();
        foreach (var value in row.Values)
            if (value.Tag.Value != TableContextBuilder.TagLtpRowId)
                cells[value.Tag.Value] = value.GetRawBytes();
        return cells;
    }

    // The properties of the store, with what changed: its name, and the folders it names for a role.
    private void WriteCopiedStorePc(NodeEntry node)
    {
        var props = new Dictionary<ushort, Property>();
        foreach (var value in PropertyContext.Read(_copy!.Nodes.OpenNode(node)).Values)
            props[value.Id] = CopyOf(value);
        props[PropertyTags.DisplayName] = Property.Unicode(PropertyTags.DisplayName, StoreDisplayName);

        int mask = props.TryGetValue(PropertyTags.ValidFolderMask, out var stored) && stored.Data.Length >= 4
            ? BitConverter.ToInt32(stored.Data, 0)
            : PropertyTags.FolderMaskIpmSubtree | PropertyTags.FolderMaskFinder;
        mask = SetBit(mask, PropertyTags.FolderMaskInbox, _specialFolders.ContainsKey(SpecialFolder.Inbox));
        foreach (var (id, kind, bit) in StoreEntryIds)
        {
            bool has = _specialFolders.TryGetValue(kind, out var target);
            mask = SetBit(mask, bit, has);
            if (has) props[id] = Property.Binary(id, EntryId.ForNode(_storeUid, target!.Nid));
            else props.Remove(id);
        }
        props[PropertyTags.ValidFolderMask] = Property.Int32(PropertyTags.ValidFolderMask, mask);

        var pc = new PropertyContextBuilder();
        foreach (var property in props.Values) pc.Add(property);
        var (bid, sub) = Stage(pc.Build());
        _ndb.AddNode(node.Nid, bid, sub, node.ParentNid);
    }

    private static int SetBit(int mask, int bit, bool on) => on ? mask | bit : mask & ~bit;

    // The receive folder table with another Inbox: the classes delivered to the old one go to the new one. Without
    // an old one, the "IPM" class is delivered to the new one, which is how Outlook finds the Inbox.
    private void WriteReceiveFolderTable(NodeEntry? node, FolderState? oldInbox, FolderState? inbox)
    {
        var tc = new TableContextBuilder();
        TableContext? table = node is { } n ? TableContext.Read(_copy!.Nodes.OpenNode(n)) : null;
        if (table != null) AddColumnsOf(tc, table);
        AddColumns(tc, new[] { (ReceiveClassColumn, PropertyType.String), (ReceiveFolderColumn, PropertyType.Integer32) });

        uint targetTag = Col(ReceiveFolderColumn, PropertyType.Integer32);
        var rowIds = new HashSet<uint>();
        bool deliversIpm = false;
        if (table != null)
        {
            foreach (var row in table.Rows)
            {
                var cells = CellsOf(row);
                string? messageClass = row.TryGetValue(ReceiveClassColumn, out var value) ? ValueReader.String(value, null) : null;
                bool ipm = string.Equals(messageClass, "IPM", StringComparison.OrdinalIgnoreCase);
                bool toOld = cells.TryGetValue(targetTag, out var target) && target.Length >= 4
                    && oldInbox != null && BitConverter.ToUInt32(target, 0) == oldInbox.Nid.Value;
                bool inboxClass = ipm || string.Equals(messageClass, "IPM.Note", StringComparison.OrdinalIgnoreCase);
                if (inbox != null && (toOld || (oldInbox == null && inboxClass)))
                {
                    cells[targetTag] = BitConverter.GetBytes(inbox.Nid.Value);
                    deliversIpm |= ipm;
                }
                tc.AddRow(row.RowId, cells);
                rowIds.Add(row.RowId);
            }
        }
        else
        {
            tc.AddRow(_topState.Nid.Value, new Dictionary<uint, byte[]>
            {
                [Col(ReceiveClassColumn, PropertyType.String)] = Utf16(string.Empty),
                [targetTag] = BitConverter.GetBytes(_topState.Nid.Value),
            });
            rowIds.Add(_topState.Nid.Value);
        }
        if (inbox != null && !deliversIpm)
        {
            uint rowId = inbox.Nid.Value;
            while (!rowIds.Add(rowId)) rowId++;
            tc.AddRow(rowId, new Dictionary<uint, byte[]>
            {
                [Col(ReceiveClassColumn, PropertyType.String)] = Utf16("IPM"),
                [targetTag] = BitConverter.GetBytes(inbox.Nid.Value),
            });
        }

        var (bid, sub) = Stage(tc.Build());
        _ndb.AddNode(ReceiveFolderTableNid, bid, sub, node?.ParentNid ?? NoNid);
    }

    // A node that lists folders by their NIDs, without the folders that were left out.
    private void WriteFolderList(NodeEntry node, Func<uint, bool> leftOut)
    {
        byte[] list = _copy!.Nodes.ReadData(node.DataBid).ToArray();
        var kept = new List<byte>(list.Length);
        for (int i = 0; i + 4 <= list.Length; i += 4)
            if (!leftOut(BitConverter.ToUInt32(list, i)))
                kept.AddRange(list.AsSpan(i, 4).ToArray());
        Bid data = kept.Count > 0 ? DataTreeBuilder.Build(_ndb, kept.ToArray()) : NoBid;
        _ndb.AddNode(node.Nid, data, _copier.CopySubnodes(node.SubnodeBid), node.ParentNid);
    }
}

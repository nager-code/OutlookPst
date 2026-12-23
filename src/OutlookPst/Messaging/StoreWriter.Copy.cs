using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using OutlookPst.Foundation;
using OutlookPst.Ltp;
using OutlookPst.Ndb;

namespace OutlookPst.Messaging;

/// <summary>
/// What to change in a file: when it is copied (<see cref="PstCopyOptions"/>, <see cref="PstExportSession.CreateCopy"/>)
/// or changed in place (<see cref="PstUpdateOptions"/>, <see cref="PstExportSession.Update(string, PstUpdateOptions)"/>). Messages and folders
/// are named by their node IDs (<see cref="PstMessageSummary.Nid"/>, <see cref="PstFolder.Nid"/>), which stay the
/// same from one opening of the file to the next.
/// </summary>
public abstract class PstChangeOptions
{
    private protected PstChangeOptions()
    {
    }

    /// <summary>
    /// The messages and folders the file is to be without: left out of a copy, deleted from a file changed in place.
    /// A folder goes with everything in it. Messages of a folder's associated contents (views, rules) cannot be
    /// named, nor can the folders Outlook needs: the root, the top of the folders, the search root and the folders
    /// that hold a role, such as the Inbox or Deleted Items, with the folders above them.
    /// </summary>
    public ICollection<Nid> LeaveOut { get; } = new HashSet<Nid>();

    /// <summary>The display name of the store; null keeps the name it has.</summary>
    public string? StoreDisplayName { get; set; }

    /// <summary>
    /// Stops the change before anything of it is in the file. The change then throws
    /// <see cref="OperationCanceledException"/>.
    /// </summary>
    public CancellationToken CancellationToken { get; set; }

    /// <summary>
    /// How many items added to the file may wait to be written (see <see cref="PstExportOptions.QueueCapacity"/>).
    /// </summary>
    public int QueueCapacity { get; set => field = PstExportOptions.CheckQueueCapacity(value); } = PstExportOptions.DefaultQueueCapacity;

    /// <summary>
    /// Told about the items added to the file, every <see cref="ItemProgressInterval"/> items and once more when the
    /// file is finished (see <see cref="PstExportOptions.Progress"/>).
    /// </summary>
    public IProgress<ExportProgress>? ItemProgress { get; set; }

    /// <summary>After how many items <see cref="ItemProgress"/> is told; less than 1 counts as 1.</summary>
    public int ItemProgressInterval { get; set; } = PstExportOptions.DefaultProgressInterval;

    internal Dictionary<uint, Nid> Moves { get; } = new Dictionary<uint, Nid>();

    internal Dictionary<uint, MessageChange> MessageChanges { get; } = new Dictionary<uint, MessageChange>();

    internal Dictionary<uint, string> FolderNames { get; } = new Dictionary<uint, string>();

    /// <summary>
    /// Moves a message or a folder into another folder. A folder goes with everything in it; it cannot be moved into
    /// itself or a folder under it, nor next to a folder of the same name, and the folders Outlook needs stay where
    /// they are. Messages and folders keep their IDs.
    /// </summary>
    public void Move(Nid item, Nid folder)
    {
        if (item.Type is not (NidType.NormalMessage or NidType.NormalFolder))
            throw new ArgumentException($"Only messages and folders can be moved, not {item}.", nameof(item));
        if (folder.Type != NidType.NormalFolder)
            throw new ArgumentException($"Messages and folders can only be moved into a folder, not into {folder}.", nameof(folder));
        Moves[item.Value] = folder;
    }

    /// <summary>Marks a message as read or unread; the folder counts its unread messages anew.</summary>
    public void MarkAsRead(Nid message, bool read = true) => ChangeOf(message).Read = read;

    /// <summary>
    /// Gives a message a property, or another value for one it has. The listings that show the property, such as the
    /// contents table of its folder, show the new value. Named properties (IDs from 0x8000 on) are set with
    /// <see cref="SetProperty(Nid, NamedProperty)"/>.
    /// </summary>
    public void SetProperty(Nid message, Property property)
    {
        if (property == null) throw new ArgumentNullException(nameof(property));
        if (property.PropId >= 0x8000)
            throw new ArgumentException($"The property 0x{property.PropId:X4} is a named property; set it by its name.", nameof(property));
        if (property.Type == PropertyType.Object)
            throw new ArgumentException("A property that refers to an object cannot be set.", nameof(property));
        ChangeOf(message).Properties[property.PropId] = property;
    }

    /// <summary>Gives a message a named property, or another value for one it has; a name the file does not know is added.</summary>
    public void SetProperty(Nid message, NamedProperty property)
    {
        if (property == null) throw new ArgumentNullException(nameof(property));
        ChangeOf(message).Named.Add(property);
    }

    /// <summary>Takes a property from a message; nothing happens when it does not have it.</summary>
    public void RemoveProperty(Nid message, ushort propertyId) => ChangeOf(message).Properties[propertyId] = null;

    /// <summary>Gives a folder another name; no other folder in the same folder may have it.</summary>
    public void RenameFolder(Nid folder, string name)
    {
        if (folder.Type != NidType.NormalFolder || folder == Nid.RootFolder)
            throw new ArgumentException($"Only folders can be renamed, not {folder}.", nameof(folder));
        if (string.IsNullOrWhiteSpace(name))
            throw new ArgumentException("A folder needs a name.", nameof(name));
        FolderNames[folder.Value] = name;
    }

    private MessageChange ChangeOf(Nid message)
    {
        if (message.Type != NidType.NormalMessage)
            throw new ArgumentException($"Only the properties of messages can be changed, not those of {message}.", nameof(message));
        if (!MessageChanges.TryGetValue(message.Value, out var change))
            MessageChanges[message.Value] = change = new MessageChange();
        return change;
    }
}

// What is to change in the properties of one message.
internal sealed class MessageChange
{
    public bool? Read;
    // By property ID; null takes the property away.
    public readonly Dictionary<ushort, Property?> Properties = new Dictionary<ushort, Property?>();
    public readonly List<NamedProperty> Named = new List<NamedProperty>();
}

/// <summary>What to change when a file is copied (see <see cref="PstExportSession.CreateCopy"/>).</summary>
public sealed class PstCopyOptions : PstChangeOptions
{
    /// <summary>
    /// Reported now and then while the nodes of the file are copied, which is most of the work and happens before
    /// <see cref="PstExportSession.CreateCopy"/> returns.
    /// </summary>
    public IProgress<PstCopyProgress>? Progress { get; set; }

    /// <summary>
    /// Called for each message whose data or attachments cannot be read; the message is then left out of the copy as
    /// if <see cref="PstChangeOptions.LeaveOut"/> named it, and what was written of it is undone. Without it, such a
    /// message stops the copy with a <see cref="PstFormatException"/>. Only messages are skipped: a damaged folder or
    /// store node always stops the copy.
    /// </summary>
    public Action<Nid, PstFormatException>? DamagedMessage { get; set; }
}

/// <summary>
/// What to change when a file is changed in place (see <see cref="PstExportSession.Update(string, PstUpdateOptions)"/>). Messages and folders
/// that are not named stay where they are, block for block.
/// </summary>
public sealed class PstUpdateOptions : PstChangeOptions
{
    /// <summary>
    /// Whether an item for a folder the file does not have makes that folder, as in a new file (the default). When
    /// false, such an item is not written: it is listed in <see cref="PstExportSession.Failures"/> with an
    /// <see cref="ArgumentException"/> (or stops the session, with <see cref="PstExportSession.StopOnItemError"/>).
    /// So a path with a typo, or "Inbox" in a file whose Inbox is called "Posteingang", adds no folder to the file;
    /// <see cref="FolderPath.FromSpecialFolder"/> finds such a folder by its role. Folders asked for by
    /// <see cref="PstExportSession.EnsureFolder"/> and <see cref="PstExportSession.SetSpecialFolder"/> are made all
    /// the same.
    /// </summary>
    public bool CreateMissingFolders { get; set; } = true;

    /// <summary>
    /// Counts the references to every block of the file before anything is written, and holds the counts the file
    /// keeps against them. Off by default.
    /// </summary>
    /// <remarks>
    /// <para>A change gives up a block whose count of references drops to none. A damaged file, or one written by
    /// another program, can count too few references for a block that two nodes share; when one of them changes, the
    /// block is given up while the other still names it, and what that node holds is lost. With this switch, a block
    /// the file counts too few references for is taken with the count it should have, and the change writes that
    /// count to the file, also for the blocks it does not touch otherwise. A count that is too high is left as it is:
    /// it only keeps a block that nothing uses.</para>
    /// <para>Counting reads every block that lists blocks and keeps a count for every block: for the 357 MB mailbox
    /// of the Enron set, less than a second and about 20 MB. A file Outlook or OutlookPst wrote counts right, and a
    /// change with the switch writes the same to it as one without; the switch is for files of unknown origin, or
    /// ones that <see cref="Inspection.PstReport"/> finds reference counts wrong in.</para>
    /// </remarks>
    public bool VerifyReferenceCounts { get; set; }
}

/// <summary>How far a copy is: the nodes of the file copied so far, and in all.</summary>
public readonly record struct PstCopyProgress(int NodesCopied, int NodeCount);

// A row of a table that goes to the table of another folder, with the columns it has there.
internal sealed class MovedRow
{
    public MovedRow(uint rowId, Dictionary<uint, byte[]> cells, List<PropertyTag> columns)
    {
        RowId = rowId;
        Cells = cells;
        Columns = columns;
    }

    public uint RowId { get; }
    public Dictionary<uint, byte[]> Cells { get; }
    public List<PropertyTag> Columns { get; }
}

// What the file being copied holds of a folder.
internal sealed class CopiedFolder
{
    public CopiedFolder(bool isSearchFolder) => IsSearchFolder = isSearchFolder;

    public bool IsSearchFolder { get; }

    // The nodes of the folder, by type: its property context, its tables, the queue and criteria of a search folder.
    public readonly Dictionary<NidType, NodeEntry> Nodes = new Dictionary<NidType, NodeEntry>();

    public PropertyContext Properties = null!;

    // What the folder's properties say, which its row in the hierarchy table of its parent repeats.
    public string Name = string.Empty;
    public int MessageCount;
    public int UnreadCount;
    public bool HasSubfolders;
    public string? ContainerClass;

    // The folders under it.
    public readonly HashSet<uint> Children = new HashSet<uint>();

    // The messages that leave it: left out, or moved to another folder.
    public readonly HashSet<uint> Leaving = new HashSet<uint>();

    // The rows of its contents table (of a search folder: its search contents table) that are left out.
    public readonly HashSet<uint> RemovedRows = new HashSet<uint>();

    // True when rows of its contents table show properties that change.
    public bool HasChangedRows;

    // The rows of messages moved into it, and of folders moved into it, from the tables of the folders they leave.
    public readonly List<MovedRow> MovedIn = new List<MovedRow>();
    public readonly Dictionary<uint, MovedRow> FoldersMovedIn = new Dictionary<uint, MovedRow>();
}

internal sealed partial class StoreWriter
{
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
    private INodeCarrier _copier = null!;
    private NdbUpdater? _updater;
    private List<NodeEntry> _copyNodes = new List<NodeEntry>();
    private string _copyDisplayName = string.Empty;
    private CancellationToken _copyCancel;
    // The nodes of the store as a whole that are written at the end: copied, or written anew when they change.
    private readonly Dictionary<uint, NodeEntry> _copyStoreNodes = new Dictionary<uint, NodeEntry>();
    // The roles as the copied file gives them.
    private readonly Dictionary<SpecialFolder, FolderState> _copyRoles = new Dictionary<SpecialFolder, FolderState>();

    // The folders of the file copied or changed that items can go to, by their node IDs: the top of the folders and
    // those below it, search folders left out.
    private readonly Dictionary<uint, FolderState> _copiedFolders = new Dictionary<uint, FolderState>();

    /// <summary>
    /// Whether an item for a folder that does not exist makes it; false only for a file changed in place with
    /// <see cref="PstUpdateOptions.CreateMissingFolders"/> off.
    /// </summary>
    internal bool CreatesMissingFolders { get; private set; } = true;

    /// <summary>The paths of the folders of the file copied or changed (see <see cref="PathOf"/>), by node ID.</summary>
    internal Dictionary<uint, string> CopiedFolderPaths()
    {
        var paths = new Dictionary<uint, string>();
        foreach (var (nid, folder) in _copiedFolders)
            if (PathOf(folder) is { } path) paths[nid] = path;
        return paths;
    }
    private readonly HashSet<uint> _leftOutFolders = new HashSet<uint>();
    // The properties that change, by message, and so the cells of the rows that show them; null takes one away.
    private readonly Dictionary<uint, Dictionary<ushort, Property?>> _cellChanges = new Dictionary<uint, Dictionary<ushort, Property?>>();

    /// <summary>
    /// Begins a store that is a copy of <paramref name="source"/>: its folders, messages, attachments, views, search
    /// folders and everything else it holds are taken over as they are, block by block, except what
    /// <paramref name="options"/> changes. Messages and folders can then be added as after <see cref="Begin"/>. Only
    /// the properties and tables of the folders that change are written anew: those that get or lose messages or
    /// subfolders, and their parents.
    /// </summary>
    /// <remarks>
    /// <paramref name="source"/> is only read, and must stay open until <see cref="Complete"/> returns: the folders
    /// are copied then, once it is known which of them change. Its folders are found by their names, from the top of
    /// its folders, as <see cref="GetOrCreateFolder"/> is given them, and keep their roles. A source that cannot be
    /// read is refused before anything is written.
    /// </remarks>
    /// <exception cref="NotSupportedException">The source is an OST file, or an ANSI PST of Outlook 97 to 2002.</exception>
    /// <exception cref="ArgumentException">
    /// <paramref name="options"/> names something the file does not have, or a change the file cannot take, such as
    /// leaving out a folder Outlook needs.
    /// </exception>
    /// <exception cref="PstFormatException">The source is damaged.</exception>
    public void BeginCopy(PstOutputStream output, PstFile source, PstCopyOptions? options = null)
    {
        if (output == null) throw new ArgumentNullException(nameof(output));
        if (source == null) throw new ArgumentNullException(nameof(source));
        BeginFrom(source, options ?? new PstCopyOptions(), () =>
        {
            var writer = new NdbWriter(output, RegionLimit);
            writer.ReserveNids(source.Header.Rgnid);
            _writer = writer;
            return (writer, new NodeCopier(source.Nodes, writer));
        });
    }

    /// <summary>
    /// Begins a change of <paramref name="file"/> in place, through <paramref name="updater"/>: what
    /// <paramref name="options"/> does not change stays as it is; messages and folders can then be added as after
    /// <see cref="Begin"/>. <see cref="Complete"/> commits the change.
    /// </summary>
    internal void BeginUpdate(PstFile file, NdbUpdater updater, PstUpdateOptions? options)
    {
        if (file == null) throw new ArgumentNullException(nameof(file));
        if (updater == null) throw new ArgumentNullException(nameof(updater));
        options ??= new PstUpdateOptions();
        CreatesMissingFolders = options.CreateMissingFolders;
        BeginFrom(file, options, () =>
        {
            _updater = updater;
            return (updater, new NodeKeeper(updater));
        });
    }

    private void BeginFrom(PstFile source, PstChangeOptions options, Func<(NdbOutput Output, INodeCarrier Carrier)> open)
    {
        if (_begun) throw new InvalidOperationException("This StoreWriter has already begun.");
        if (source.IsOst)
            throw new NotSupportedException("An OST file cannot be copied into a PST: it is the offline copy of a mailbox and holds data of its own.");
        if (source.Format != PstFormat.Unicode)
            throw new NotSupportedException($"Only a Unicode PST (Outlook 2003 and later) can be copied or changed; this file has the {source.Format} format.");
        var copyOptions = options as PstCopyOptions;
        options.CancellationToken.ThrowIfCancellationRequested();

        // Everything that decides what is copied or changed is read first, so a file that cannot be read fails here,
        // with nothing written.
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
        // Moves come first, so what moves out of a folder that is left out stays.
        var moved = MoveItems(source, options, folders, nodeByNid, needed);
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
                    parent.Source!.Leaving.Add(nid.Value);
            }
            else
            {
                throw new ArgumentException($"Only messages and folders can be left out, not {nid}.", nameof(options));
            }
        }
        foreach (var (item, target) in options.Moves)
            if (leftFolders.Contains(target.Value))
                throw new ArgumentException($"{new Nid(item)} cannot be moved to the folder {target}: that folder is left out.", nameof(options));
        foreach (var entry in nodes)
            if (entry.Nid.Type is NidType.NormalMessage or NidType.AssocMessage && !moved.ContainsKey(entry.Nid.Value)
                && leftFolders.Contains(entry.ParentNid.Value))
                dropped.Add(entry.Nid.Value);
        foreach (var folder in folders.Values)
            if (!leftFolders.Contains(folder.Nid.Value))
                folder.Children.RemoveAll(c => leftFolders.Contains(c.Nid.Value));

        var named = NamedPropertyRegistry.From(source.NamedProperties);
        RenameFolders(options, folders, leftFolders);
        var changedFolders = CollectCellChanges(source, options, named, nodeByNid, moved, dropped);
        CountRows(source, folders, leftFolders, dropped, changedFolders);

        _begun = true;
        _copy = source;
        _copyNodes = nodes;
        (_ndb, _copier) = open();
        _named = named;
        _storeUid = storeUid;
        _copyDisplayName = store.DisplayName;
        StoreDisplayName = options.StoreDisplayName ?? store.DisplayName;
        _nextRecipientRowId = 1;
        (_nextFolderIdx, _nextMessageIdx) = NextIndexes(nodes, source.Header.Rgnid);

        foreach (var folder in folders.Values.OrderBy(f => f.Nid.Value))
            if (!leftFolders.Contains(folder.Nid.Value))
            {
                _allFolders.Add(folder);
                if (_writer != null) _pendingFolderBytes += CopiedFolderBytes(source.Nodes, folder);
            }
        _leftOutFolders.UnionWith(leftFolders);
        _topState = top;
        foreach (var (kind, folder) in roles)
        {
            _specialFolders[kind] = folder;
            _copyRoles[kind] = folder;
        }
        MapFolderPaths(top);

        // The messages and the nodes of the store are copied now; the folders, the store and its name-to-ID map at
        // Complete, written anew if they change. A file changed in place keeps them where they are.
        _copyCancel = options.CancellationToken;
        var progress = copyOptions?.Progress;
        var damagedReport = copyOptions?.DamagedMessage;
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
            if (entry.Nid == Nid.MessageStore || entry.Nid == Nid.NameToIdMap
                || entry.Nid == Nid.ReceiveFolderTable || entry.Nid == Nid.SearchActivityList || entry.Nid == Nid.SearchDomain)
            {
                _copyStoreNodes[entry.Nid.Value] = entry;
                continue;
            }
            var parent = moved.TryGetValue(entry.Nid.Value, out var target) ? target : entry.ParentNid;
            if (entry.Nid.Type == NidType.NormalMessage && damagedReport != null)
            {
                var mark = _ndb.CreateMark();
                try
                {
                    CarryMessage(entry, parent);
                }
                catch (PstFormatException ex)
                {
                    _ndb.RollbackTo(mark);
                    damaged.Add(entry);
                    damagedReport(entry.Nid, ex);
                }
                continue;
            }
            CarryMessage(entry, parent);
        }
        _copyCancel.ThrowIfCancellationRequested();

        // Messages that could not be read are left out like those named: their folders and the search folders that
        // list them are counted again.
        if (damaged.Count > 0)
        {
            foreach (var entry in damaged)
            {
                dropped.Add(entry.Nid.Value);
                _cellChanges.Remove(entry.Nid.Value);
                if (folders.TryGetValue(entry.ParentNid.Value, out var parent))
                    parent.Source!.Leaving.Add(entry.Nid.Value);
                if (moved.TryGetValue(entry.Nid.Value, out var target) && folders.TryGetValue(target.Value, out var to))
                    to.Source!.MovedIn.RemoveAll(r => r.RowId == entry.Nid.Value);
            }
            CountRows(source, folders, leftFolders, dropped, changedFolders);
        }
        progress?.Report(new PstCopyProgress(nodes.Count, nodes.Count));
    }

    // A message, or any other node that does not belong to a folder: copied or kept as it is, written anew when its
    // properties change.
    private void CarryMessage(NodeEntry entry, Nid parent)
    {
        if (entry.Nid.Type == NidType.NormalMessage && _cellChanges.TryGetValue(entry.Nid.Value, out var changes))
            WriteChangedMessage(entry, parent, changes);
        else
            _copier.CopyNode(entry, parent);
    }

    // The messages and folders that move: a message leaves the table of its folder for that of the folder it goes to,
    // a folder its row in the hierarchy table of its parent. Returns the new parents of the messages that move.
    private static Dictionary<uint, Nid> MoveItems(PstFile source, PstChangeOptions options,
        Dictionary<uint, FolderState> folders, Dictionary<uint, NodeEntry> nodeByNid, HashSet<uint> needed)
    {
        var moved = new Dictionary<uint, Nid>();
        var rowsWanted = new Dictionary<uint, List<(uint RowId, FolderState To)>>();
        var folderRowsWanted = new Dictionary<uint, List<(uint RowId, FolderState To)>>();
        foreach (var (item, target) in options.Moves)
        {
            var nid = new Nid(item);
            if (!folders.TryGetValue(target.Value, out var to) || to.Source!.IsSearchFolder)
                throw new ArgumentException($"The file has no folder {target} to move {nid} to.", nameof(options));
            if (options.LeaveOut.Contains(nid))
                throw new ArgumentException($"{nid} cannot be both moved and left out.", nameof(options));

            if (nid.Type == NidType.NormalFolder)
            {
                if (!folders.TryGetValue(item, out var folder) || folder.Source!.IsSearchFolder)
                    throw new ArgumentException($"The file has no folder {nid}.", nameof(options));
                if (folder.ParentNid == to.Nid) continue;
                if (needed.Contains(item))
                    throw new ArgumentException($"The folder '{folder.Name}' ({nid}) cannot be moved: Outlook needs it where it is.", nameof(options));
                var above = new HashSet<uint>();
                for (var current = to; above.Add(current.Nid.Value);)
                {
                    if (current == folder)
                        throw new ArgumentException($"The folder '{folder.Name}' ({nid}) cannot be moved into itself or a folder in it.", nameof(options));
                    if (current.Nid == Nid.RootFolder || !folders.TryGetValue(current.ParentNid.Value, out var up)) break;
                    current = up;
                }
                if (to.Children.Exists(c => string.Equals(c.Name, folder.Name, StringComparison.OrdinalIgnoreCase)))
                    throw new ArgumentException($"The folder '{folder.Name}' ({nid}) cannot be moved to '{to.Name}': a folder there has that name.", nameof(options));
                if (folders.TryGetValue(folder.ParentNid.Value, out var from))
                {
                    from.Children.Remove(folder);
                    Add(folderRowsWanted, from.Nid.Value, (item, to));
                }
                folder.ParentNid = to.Nid;
                to.Children.Add(folder);
                continue;
            }

            if (!nodeByNid.TryGetValue(item, out var message))
                throw new ArgumentException($"The file has no message {nid}.", nameof(options));
            if (message.ParentNid == to.Nid) continue;
            if (!folders.TryGetValue(message.ParentNid.Value, out var home) || home.Source!.IsSearchFolder)
                throw new PstFormatException($"The file is damaged: the message {nid} is in {message.ParentNid}, which is not a folder.");
            home.Source.Leaving.Add(item);
            Add(rowsWanted, home.Nid.Value, (item, to));
            moved[item] = to.Nid;
        }

        // Each table that rows leave is read once.
        foreach (var (folderNid, wanted) in rowsWanted)
            TakeRows(source, folders[folderNid].Source!, NidType.ContentsTable, wanted, (to, row) => to.Source!.MovedIn.Add(row));
        foreach (var (folderNid, wanted) in folderRowsWanted)
            TakeRows(source, folders[folderNid].Source!, NidType.HierarchyTable, wanted, (to, row) => to.Source!.FoldersMovedIn.TryAdd(row.RowId, row));
        return moved;

        static void Add(Dictionary<uint, List<(uint, FolderState)>> into, uint key, (uint, FolderState) value)
        {
            if (!into.TryGetValue(key, out var list)) into[key] = list = new List<(uint, FolderState)>();
            list.Add(value);
        }
    }

    // Reads the rows that move out of a table; a row the table does not have moves without cells of its own.
    private static void TakeRows(PstFile source, CopiedFolder from, NidType tableType, List<(uint RowId, FolderState To)> wanted,
        Action<FolderState, MovedRow> add)
    {
        var rows = new Dictionary<uint, MovedRow>();
        if (from.Nodes.TryGetValue(tableType, out var tableNode))
        {
            var ids = new HashSet<uint>(wanted.Select(w => w.RowId));
            var table = TableContext.Read(source.Nodes.OpenNode(tableNode));
            var columns = new List<PropertyTag>();
            foreach (var column in table.Columns)
                if (column.Tag.Value != TableContextBuilder.TagLtpRowId && column.Tag.Value != TableContextBuilder.TagLtpRowVer
                    && column.Tag.Type != PropertyType.Object)
                    columns.Add(column.Tag);
            foreach (var row in table.Rows)
                if (ids.Contains(row.RowId))
                    rows[row.RowId] = new MovedRow(row.RowId, CellsOf(row), columns);
        }
        foreach (var (rowId, to) in wanted)
            add(to, rows.TryGetValue(rowId, out var row) ? row : new MovedRow(rowId, new Dictionary<uint, byte[]>(), new List<PropertyTag>()));
    }

    private static void RenameFolders(PstChangeOptions options, Dictionary<uint, FolderState> folders, HashSet<uint> leftFolders)
    {
        foreach (var (nid, name) in options.FolderNames)
        {
            if (!folders.TryGetValue(nid, out var folder) || folder.Source!.IsSearchFolder)
                throw new ArgumentException($"The file has no folder {new Nid(nid)}.", nameof(options));
            if (leftFolders.Contains(nid))
                throw new ArgumentException($"The folder '{folder.Name}' ({new Nid(nid)}) cannot be both renamed and left out.", nameof(options));
            if (folders.TryGetValue(folder.ParentNid.Value, out var parent)
                && parent.Children.Exists(c => c != folder && string.Equals(c.Name, name, StringComparison.OrdinalIgnoreCase)))
                throw new ArgumentException($"The folder '{folder.Name}' cannot be named '{name}': a folder next to it has that name.", nameof(options));
            folder.Name = name;
        }
    }

    // The properties that change, by message: named properties get their IDs, and the read flag becomes the message
    // flags the message has with it set or cleared. Returns the folders the rows of those messages are in.
    private HashSet<uint> CollectCellChanges(PstFile source, PstChangeOptions options, NamedPropertyRegistry named,
        Dictionary<uint, NodeEntry> nodeByNid, Dictionary<uint, Nid> moved, HashSet<uint> dropped)
    {
        var folders = new HashSet<uint>();
        foreach (var (nid, change) in options.MessageChanges)
        {
            if (!nodeByNid.TryGetValue(nid, out var message))
                throw new ArgumentException($"The file has no message {new Nid(nid)}.", nameof(options));
            if (dropped.Contains(nid))
                throw new ArgumentException($"The message {new Nid(nid)} cannot be both changed and left out.", nameof(options));
            var properties = new Dictionary<ushort, Property?>(change.Properties);
            foreach (var property in change.Named)
            {
                ushort id = named.Resolve(property);
                properties[id] = new Property(id, property.Type, property.Data);
            }
            if (change.Read is bool read)
            {
                int flags;
                if (properties.TryGetValue(PropertyTags.MessageFlags, out var set) && set is { Data.Length: >= 4 })
                    flags = BitConverter.ToInt32(set.Data, 0);
                else
                    flags = PropertyContext.Read(source.Nodes.OpenNode(message)).TryGetValue(PropertyTags.MessageFlags, out var value)
                        ? ValueReader.Int32(value) ?? 0
                        : 0;
                flags = read ? flags | (int)PstMessageFlags.Read : flags & ~(int)PstMessageFlags.Read;
                properties[PropertyTags.MessageFlags] = Property.Int32(PropertyTags.MessageFlags, flags);
            }
            if (properties.Count == 0) continue;
            _cellChanges[nid] = properties;
            folders.Add(moved.TryGetValue(nid, out var to) ? to.Value : message.ParentNid.Value);
        }
        return folders;
    }

    /// <summary>The roles of the copied folders, as paths that <see cref="GetOrCreateFolder"/> takes.</summary>
    internal IEnumerable<(string Path, SpecialFolder Kind)> CopiedRolePaths()
    {
        foreach (var (kind, folder) in _copyRoles)
            if (folder != _topState && PathOf(folder) is { } path)
                yield return (path, kind);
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
            folder.Name = copied.Name = ValueReader.String(Find(pc, PropertyTags.DisplayName), encoding) ?? string.Empty;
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
        if (folders.TryGetValue(Nid.SearchRoot.Value, out var searchRoot)) needed.Add(searchRoot);
        if (store.Properties.TryGetValue(PropertyTags.FinderEntryId, out var finder)
            && ValueReader.Binary(finder) is { } finderId && store.TryGetNid(finderId, out var finderNid)
            && folders.TryGetValue(finderNid.Value, out var finderFolder))
            needed.Add(finderFolder);
        needed.AddRange(roles.Values);
        if (source.Nodes.TryGetNode(Nid.ReceiveFolderTable, out var receive))
            foreach (var row in TableContext.Read(receive).Rows)
                if (row.TryGetValue(PropertyTags.ReceiveFolderNid, out var target) && ValueReader.Int32(target) is { } nid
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

    // The folders whose rows change, as messages leave and come in and properties the rows show change: how many
    // rows remain, and how many of them unread. A search folder loses the rows of every message that goes, and
    // shows the changes of every message that changes.
    private void CountRows(PstFile source, Dictionary<uint, FolderState> folders, HashSet<uint> leftFolders,
        HashSet<uint> dropped, HashSet<uint> changedFolders)
    {
        foreach (var folder in folders.Values)
        {
            var copied = folder.Source!;
            copied.RemovedRows.Clear();
            copied.HasChangedRows = false;
            if (leftFolders.Contains(folder.Nid.Value)) continue;
            bool search = copied.IsSearchFolder;
            bool affected = search
                ? dropped.Count > 0 || _cellChanges.Count > 0
                : copied.Leaving.Count > 0 || copied.MovedIn.Count > 0 || changedFolders.Contains(folder.Nid.Value);
            if (!affected) continue;

            int count = 0, unread = 0;
            if (copied.Nodes.TryGetValue(search ? NidType.SearchContentsTable : NidType.ContentsTable, out var tableNode))
            {
                var table = TableContext.Read(source.Nodes.OpenNode(tableNode));
                foreach (var row in table.Rows)
                {
                    if (search ? dropped.Contains(row.RowId) : copied.Leaving.Contains(row.RowId))
                    {
                        copied.RemovedRows.Add(row.RowId);
                        continue;
                    }
                    count++;
                    int? flags = row.TryGetValue(PropertyTags.MessageFlags, out var value) ? ValueReader.Int32(value) : null;
                    if (_cellChanges.TryGetValue(row.RowId, out var changes))
                    {
                        copied.HasChangedRows |= Shows(table, changes);
                        if (changes.TryGetValue(PropertyTags.MessageFlags, out var set)) flags = FlagsOf(set);
                    }
                    if (flags is { } f && (f & (int)PstMessageFlags.Read) == 0) unread++;
                }
            }
            foreach (var row in copied.MovedIn)
            {
                count++;
                int? flags = row.Cells.TryGetValue(Col(PropertyTags.MessageFlags, PropertyType.Integer32), out var cell) && cell.Length >= 4
                    ? BitConverter.ToInt32(cell, 0)
                    : null;
                if (_cellChanges.TryGetValue(row.RowId, out var changes) && changes.TryGetValue(PropertyTags.MessageFlags, out var set))
                    flags = FlagsOf(set);
                if (flags is { } f && (f & (int)PstMessageFlags.Read) == 0) unread++;
            }
            if (copied.RemovedRows.Count == 0 && copied.MovedIn.Count == 0 && !copied.HasChangedRows) continue;
            folder.MessageCount = count;
            folder.UnreadCount = unread;
        }

        static int? FlagsOf(Property? property) =>
            property is { Type: PropertyType.Integer32, Data.Length: >= 4 } ? BitConverter.ToInt32(property.Data, 0) : null;
    }

    // True when a table has a column for a property that changes.
    private static bool Shows(TableContext table, Dictionary<ushort, Property?> changes)
    {
        foreach (var column in table.Columns)
            if (changes.ContainsKey(column.Tag.Id)) return true;
        return false;
    }

    // The cells of a row with the properties that change: a column of the property's type takes its value, any
    // other column of the property loses its cell.
    private static Dictionary<uint, byte[]> ChangedCells(Dictionary<uint, byte[]> cells, IEnumerable<PropertyTag> columns,
        Dictionary<ushort, Property?> changes)
    {
        foreach (var column in columns)
        {
            if (!changes.TryGetValue(column.Id, out var property)) continue;
            if (property != null && property.Type == column.Type && property.StreamSource == null)
                cells[column.Value] = property.Data;
            else
                cells.Remove(column.Value);
        }
        return cells;
    }

    // A message whose properties change: its property context is written anew with the changes; its recipients,
    // attachments and the values that stay in subnodes of their own are taken over as they are.
    private void WriteChangedMessage(NodeEntry entry, Nid parent, Dictionary<ushort, Property?> changes)
    {
        var nodes = _copy!.Nodes;
        var pc = PropertyContext.Read(nodes.OpenNode(entry));
        var builder = new PropertyContextBuilder();
        var replaced = new HashSet<uint>();
        foreach (var value in pc.Values)
        {
            if (changes.ContainsKey(value.Id))
            {
                if (value.IsInSubnode) replaced.Add(value.SubnodeNid.Value);
                continue;
            }
            if (value.IsInSubnode) builder.Add(Property.InSubnode(value.Id, value.Type, value.SubnodeNid));
            // An object refers to a subnode of the message, which stays: its reference is taken over as it is.
            else builder.Add(new Property(value.Id, value.Type, value.GetRawBytes()));
        }
        foreach (var property in changes.Values)
            if (property != null) builder.Add(property);

        var subnodes = nodes.ReadSubnodes(entry.SubnodeBid);
        uint lastLtp = 0;
        foreach (var nid in subnodes.Keys)
            if (nid.Type == NidType.Ltp) lastLtp = Math.Max(lastLtp, nid.Index);
        builder.FirstSubnodeIndex = (int)Math.Min(lastLtp + 1, int.MaxValue);
        var content = builder.Build();

        var kept = new List<SlEntry>();
        foreach (var sub in subnodes.Values)
            if (!replaced.Contains(sub.Nid.Value))
                kept.Add(new SlEntry(sub.Nid, _copier.CopyData(sub.BidData), _copier.CopySubnodes(sub.BidSub)));
        var (bid, subBid) = Stage(content, kept);
        _ndb.AddNode(entry.Nid, bid, subBid, parent);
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
        top.Key = string.Empty;
        _copiedFolders[top.Nid.Value] = top;
        pending.Push((top, string.Empty));
        while (pending.Count > 0)
        {
            var (folder, key) = pending.Pop();
            foreach (var child in folder.Children)
            {
                if (child.Source?.IsSearchFolder == true || !seen.Add(child.Nid.Value)) continue;
                _copiedFolders[child.Nid.Value] = child;
                // The second of two folders of the same name has no path of its own and is found by its node ID; the
                // folders in it are found by the path, where the first has none of their name.
                string childKey = FolderPath.Key(key, child.Name);
                if (_folderByPath.TryAdd(childKey, child)) child.Key = childKey;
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

        bool hasReceiveTable = _copyStoreNodes.TryGetValue(Nid.ReceiveFolderTable.Value, out var receive);
        if (inboxChanged) WriteReceiveFolderTable(hasReceiveTable ? receive : null, oldInbox, inbox);
        else if (hasReceiveTable) _copier.CopyNode(receive);

        // The search activity list names search folders, the search domain the folders searched (by their index).
        var leftOutIndexes = new HashSet<uint>(_leftOutFolders.Select(nid => new Nid(nid).Index));
        if (_copyStoreNodes.TryGetValue(Nid.SearchActivityList.Value, out var searchList))
        {
            if (_leftOutFolders.Count > 0) WriteFolderList(searchList, nid => _leftOutFolders.Contains(nid));
            else _copier.CopyNode(searchList);
        }
        if (_copyStoreNodes.TryGetValue(Nid.SearchDomain.Value, out var searchDomain))
        {
            if (_leftOutFolders.Count > 0) WriteFolderList(searchDomain, nid => leftOutIndexes.Contains(new Nid(nid).Index));
            else _copier.CopyNode(searchDomain);
        }

        if (_named.HasNewNames) BuildNameToIdMap();
        else if (_copyStoreNodes.TryGetValue(Nid.NameToIdMap.Value, out var map)) _copier.CopyNode(map);
    }

    // At most what writing the nodes of a copied folder again takes: what they take in the source, with the blocks
    // their data and subnodes lie in, and a quarter more for a table built anew, which may be less compact. A
    // folder whose nodes cannot be measured counts as many rows of CopiedRowBytes as it has messages.
    private static long CopiedFolderBytes(NdbReader source, FolderState folder)
    {
        var copied = folder.Source!;
        long bytes = 0, blocks = 0;
        try
        {
            foreach (var node in copied.Nodes.Values)
            {
                var data = source.ReadData(node.DataBid);
                bytes += data.Length;
                blocks += data.BlockCount + 1;
                foreach (var subnode in source.ReadSubnodeMap(node.SubnodeBid).Values)
                {
                    var subnodeData = source.ReadData(subnode.BidData);
                    bytes += subnodeData.Length;
                    blocks += subnodeData.BlockCount + 1;
                }
            }
        }
        catch (PstFormatException)
        {
            bytes = (long)copied.MessageCount * CopiedRowBytes;
            blocks = 0;
        }
        return FolderBytes(folder.Name) + bytes + bytes / 4
            + blocks * (PstConstants.BlockTrailerSize + PstConstants.BlockAlignment);
    }

    private static FolderState? RoleOf(Dictionary<SpecialFolder, FolderState> roles, SpecialFolder kind) =>
        roles.TryGetValue(kind, out var folder) ? folder : null;

    private bool RoleChanged(SpecialFolder kind) => RoleOf(_specialFolders, kind) != RoleOf(_copyRoles, kind);

    // True when folders were added under a copied folder, moved into or out of it, or left out of it.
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
            || !string.Equals(folder.Name, copied.Name, StringComparison.Ordinal)
            || folder.MessageCount != copied.MessageCount
            || folder.UnreadCount != copied.UnreadCount
            || HasSubfolders(folder) != copied.HasSubfolders
            || !string.Equals(folder.ContainerClass, copied.ContainerClass, StringComparison.Ordinal);
    }

    private void CompleteCopiedFolder(FolderState folder, bool namesRoles)
    {
        var copied = folder.Source!;
        bool rowsChanged = copied.RemovedRows.Count > 0 || copied.HasChangedRows;
        bool contentsChanged = rowsChanged || copied.MovedIn.Count > 0 || folder.Rows.Count > 0 || folder.SpooledRows.Count > 0;
        bool hierarchyChanged = ChildrenChanged(folder) || folder.Children.Exists(RowChanged);
        bool propertiesChanged = namesRoles || RowChanged(folder);

        foreach (var (type, node) in copied.Nodes.OrderBy(n => n.Value.Nid.Value))
        {
            if (type == folder.Nid.Type)
            {
                if (propertiesChanged) WriteCopiedFolderPc(folder, namesRoles);
                else _copier.CopyNode(node, folder.ParentNid);
                continue;
            }
            switch (type)
            {
                case NidType.HierarchyTable when hierarchyChanged:
                    WriteHierarchyTable(folder, node);
                    break;
                case NidType.ContentsTable when contentsChanged && !copied.IsSearchFolder:
                case NidType.SearchContentsTable when rowsChanged && copied.IsSearchFolder:
                    WriteContentsTable(folder, node);
                    break;
                case NidType.ContentsTableIndex when contentsChanged:
                case NidType.SearchTableIndex when rowsChanged:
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

    // The properties of a copied folder, with what changed: its name, its counts, whether it has subfolders, its
    // container class, and on the root folder and the Inbox the folders that hold a role.
    private void WriteCopiedFolderPc(FolderState folder, bool namesRoles)
    {
        var copied = folder.Source!;
        var props = new Dictionary<ushort, Property>();
        foreach (var value in copied.Properties.Values)
            props[value.Id] = CopyOf(value);
        if (!string.Equals(folder.Name, copied.Name, StringComparison.Ordinal))
            props[PropertyTags.DisplayName] = Property.Unicode(PropertyTags.DisplayName, folder.Name);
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

    // The hierarchy table of a copied folder: the rows of its table for the folders that stay, with their names and
    // counts as they are now, then the rows of the folders moved into it, then those of the folders new to it.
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
        foreach (var moved in folder.Source!.FoldersMovedIn.Values)
        {
            if (!pending.Remove(moved.RowId, out var child)) continue;
            AddColumns(tc, moved.Columns);
            tc.AddRow(moved.RowId, UpdatedHierarchyCells(new Dictionary<uint, byte[]>(moved.Cells), child));
        }
        foreach (var child in folder.Children)
            if (pending.Remove(child.Nid.Value))
                tc.AddRow(child.Nid.Value, HierarchyCells(child));

        var (bid, sub) = Stage(tc.Build());
        _ndb.AddNode(node?.Nid ?? new Nid(NidType.HierarchyTable, folder.Nid.Index), bid, sub, node?.ParentNid ?? NoNid);
    }

    // In a file changed in place, the contents table of a folder (of a search folder: its search contents table)
    // is changed where it is: the rows of the messages that leave are taken out, the cells of the properties that
    // change get their values, and the rows of the messages moved in and added go to its end. Of a folder with
    // very many messages only a few blocks are written. False when the table has to be written as a whole: it
    // lacks a column the rows that come fill, a value lies in a subnode of its own or would need one, no row
    // would be left, very much of it changes, or it is not laid out to be changed (see TableChange).
    private bool TryChangeRows(FolderState folder, NodeEntry node)
    {
        var copied = folder.Source!;
        if (_updater == null) return false;
        var table = TableChange.Open(_copy!.Nodes, node);
        if (table == null) return false;

        foreach (uint rowId in copied.RemovedRows)
            if (!table.Remove(rowId)) return false;

        var columns = new List<PropertyTag>();
        foreach (uint tag in table.Columns) columns.Add(new PropertyTag(tag));
        if (copied.HasChangedRows)
        {
            foreach (var (rowId, changes) in _cellChanges)
            {
                if (!table.HasRow(rowId)) continue;
                var cells = new Dictionary<uint, byte[]?>();
                foreach (var column in columns)
                    if (changes.TryGetValue(column.Id, out var property))
                        cells[column.Value] = property != null && property.Type == column.Type && property.StreamSource == null ? property.Data : null;
                if (!table.Change(rowId, cells)) return false;
            }
        }

        if (!copied.IsSearchFolder)
        {
            foreach (var moved in copied.MovedIn)
                if (!table.Add(moved.RowId, WithChanges(moved.RowId, new Dictionary<uint, byte[]>(moved.Cells), columns))) return false;
            bool first = true;
            foreach (var row in RowsOf(folder))
            {
                if (first)
                {
                    foreach (var (id, type) in ContentsColumns)
                        if (!table.HasColumn(Col(id, type))) return false;
                    first = false;
                }
                if (!table.Add(row.RowId, ContentsCells(row))) return false;
            }
        }
        if (table.Failed) return false;

        if (table.Changed)
        {
            var (bid, sub) = table.Write(_updater);
            _ndb.AddNode(node.Nid, bid, sub, node.ParentNid);
        }
        else
        {
            // Every row has what the changes give it already.
            _copier.CopyNode(node);
        }
        return true;
    }

    private static Dictionary<uint, byte[]> UpdatedHierarchyCells(Dictionary<uint, byte[]> cells, FolderState child)
    {
        cells[Col(PropertyTags.DisplayName, PropertyType.String)] = Utf16(child.Name);
        cells[Col(PropertyTags.ContentCount, PropertyType.Integer32)] = BitConverter.GetBytes(child.MessageCount);
        cells[Col(PropertyTags.ContentUnreadCount, PropertyType.Integer32)] = BitConverter.GetBytes(child.UnreadCount);
        cells[Col(PropertyTags.Subfolders, PropertyType.Boolean)] = new[] { (byte)(HasSubfolders(child) ? 1 : 0) };
        if (!string.IsNullOrEmpty(child.ContainerClass))
            cells[Col(PropertyTags.ContainerClass, PropertyType.String)] = Utf16(child.ContainerClass!);
        return cells;
    }

    // The contents table of a copied folder (the search contents table of a search folder): its rows without
    // those that leave, with the properties that change, then the rows of the messages moved into it, then those
    // of the messages added.
    private void WriteContentsTable(FolderState folder, NodeEntry? node)
    {
        var copied = folder.Source!;
        if (node is { } existing && TryChangeRows(folder, existing)) return;
        var tc = new TableContextBuilder();
        TableContext? table = node is { } n ? TableContext.Read(_copy!.Nodes.OpenNode(n)) : null;
        if (table != null) AddColumnsOf(tc, table);
        if (!copied.IsSearchFolder) AddColumns(tc, ContentsColumns);

        // The columns are all known before the first row, so the rows can be written one at a time: the table of a
        // folder with very many messages is not held as a whole.
        foreach (var moved in copied.MovedIn) AddColumns(tc, moved.Columns);
        var columns = tc.ColumnTags.ToList();
        var rows = tc.Write(new TableBlocks(_ndb));

        if (table != null)
            foreach (var row in table.Rows)
                if (!copied.RemovedRows.Contains(row.RowId))
                    rows.AddRow(row.RowId, WithChanges(row.RowId, CellsOf(row), table.Columns.Select(c => c.Tag)));
        foreach (var moved in copied.MovedIn)
            rows.AddRow(moved.RowId, WithChanges(moved.RowId, new Dictionary<uint, byte[]>(moved.Cells), columns));
        foreach (var row in RowsOf(folder))
            rows.AddRow(row.RowId, ContentsCells(row));

        var (bid, sub) = Stage(rows);
        _ndb.AddNode(node?.Nid ?? new Nid(NidType.ContentsTable, folder.Nid.Index), bid, sub, node?.ParentNid ?? NoNid);
    }

    // The cells of a copied row, with the properties of its message that change.
    private Dictionary<uint, byte[]> WithChanges(uint rowId, Dictionary<uint, byte[]> cells, IEnumerable<PropertyTag> columns) =>
        _cellChanges.TryGetValue(rowId, out var changes) ? ChangedCells(cells, columns, changes) : cells;

    // The columns a moved row brings, which the table it goes to may not have.
    private static void AddColumns(TableContextBuilder tc, List<PropertyTag> columns)
    {
        foreach (var tag in columns)
            if (!tc.HasColumn(tag.Value) && tc.ColumnCount < TableContextBuilder.MaxColumns)
                tc.AddColumn(tag.Id, tag.Type);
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
        AddColumns(tc, new[] { (PropertyTags.MessageClass, PropertyType.String), (PropertyTags.ReceiveFolderNid, PropertyType.Integer32) });

        uint targetTag = Col(PropertyTags.ReceiveFolderNid, PropertyType.Integer32);
        var rowIds = new HashSet<uint>();
        bool deliversIpm = false;
        if (table != null)
        {
            foreach (var row in table.Rows)
            {
                var cells = CellsOf(row);
                string? messageClass = row.TryGetValue(PropertyTags.MessageClass, out var value) ? ValueReader.String(value, null) : null;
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
                [Col(PropertyTags.MessageClass, PropertyType.String)] = Utf16(string.Empty),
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
                [Col(PropertyTags.MessageClass, PropertyType.String)] = Utf16("IPM"),
                [targetTag] = BitConverter.GetBytes(inbox.Nid.Value),
            });
        }

        var (bid, sub) = Stage(tc.Build());
        _ndb.AddNode(Nid.ReceiveFolderTable, bid, sub, node?.ParentNid ?? NoNid);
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

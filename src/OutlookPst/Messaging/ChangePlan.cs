using System;
using System.Collections.Generic;
using System.Linq;
using OutlookPst.Foundation;
using OutlookPst.Ltp;
using OutlookPst.Ndb;
using static OutlookPst.Messaging.FolderTables;

namespace OutlookPst.Messaging;

/// <summary>
/// What a copy or a change of a file does with the messages and folders the file holds: everything
/// <see cref="PstChangeOptions"/> asks for, held against the file. Making the plan reads what decides it and refuses
/// what the file cannot take, so when a store is begun from it, nothing of that can fail any more.
/// </summary>
internal sealed class ChangePlan
{
    private readonly Dictionary<uint, NodeEntry> _nodeByNid = [];
    // The new parents of the messages that move.
    private readonly Dictionary<uint, Nid> _movedMessages = [];
    private readonly HashSet<uint> _leftOutFolders = [];
    private readonly HashSet<uint> _leftOutMessages = [];
    // The folders the rows of messages whose properties change are in.
    private readonly HashSet<uint> _changedFolders = [];

    // Reads what the file holds; what changes of it is for Make.
    private ChangePlan(PstFile source)
    {
        Source = source;
        var store = source.Store;
        StoreUid = StoreUidOf(store);
        foreach (var entry in source.Nodes.EnumerateNodes())
            if (_nodeByNid.TryAdd(entry.Nid.Value, entry))
                Nodes.Add(entry);

        Folders = ReadFolders(source, Nodes);
        Root = Folders.TryGetValue(Nid.RootFolder.Value, out var root)
            ? root
            : throw new PstFormatException("The file is damaged: it has no root folder.");
        Top = store.IpmSubtree is { } ipm && Folders.TryGetValue(ipm.Nid.Value, out var top)
            ? top
            : throw new PstFormatException("The file is damaged: it does not name the top of its folders.");
        foreach (SpecialFolder kind in Enum.GetValues<SpecialFolder>())
            if (store.GetSpecialFolder(kind) is { } folder && Folders.TryGetValue(folder.Nid.Value, out var state))
                Roles[kind] = state;

        Named = NamedPropertyRegistry.From(source.NamedProperties);
        StoreName = store.DisplayName;
        (NextFolderIndex, NextMessageIndex) = NextIndexes(Nodes, source.Header.Rgnid);
    }

    /// <summary>Reads <paramref name="source"/> and holds what <paramref name="options"/> asks for against it.</summary>
    /// <exception cref="NotSupportedException">The source is an OST file, or an ANSI PST of Outlook 97 to 2002.</exception>
    /// <exception cref="ArgumentException">
    /// <paramref name="options"/> names something the file does not have, or a change the file cannot take, such as
    /// leaving out a folder Outlook needs.
    /// </exception>
    /// <exception cref="PstFormatException">The source is damaged.</exception>
    public static ChangePlan Make(PstFile source, PstChangeOptions options)
    {
        if (source.IsOst)
            throw new NotSupportedException("An OST file cannot be copied into a PST: it is the offline copy of a mailbox and holds data of its own.");
        if (source.Format != PstFormat.Unicode)
            throw new NotSupportedException($"Only a Unicode PST (Outlook 2003 and later) can be copied or changed; this file has the {source.Format} format.");
        options.CancellationToken.ThrowIfCancellationRequested();

        var plan = new ChangePlan(source);
        var needed = plan.NeededFolders();
        // Moves come first, so what moves out of a folder that is left out stays.
        plan.MoveItems(options, needed);
        plan.LeaveOut(options, needed);
        plan.RenameFolders(options);
        plan.ChangeMessages(options);
        plan.CountRows();
        return plan;
    }

    public PstFile Source { get; }

    /// <summary>The nodes of the file, each ID once.</summary>
    public List<NodeEntry> Nodes { get; } = [];

    /// <summary>The 16-byte ID of the store, which the entry IDs of its folders and messages carry.</summary>
    public byte[] StoreUid { get; }

    /// <summary>The name the file gives its store.</summary>
    public string StoreName { get; }

    /// <summary>The folders of the file, those that are left out included.</summary>
    public Dictionary<uint, FolderState> Folders { get; }

    public FolderState Root { get; }

    /// <summary>The top of the folders Outlook shows.</summary>
    public FolderState Top { get; }

    /// <summary>The roles as the file gives them.</summary>
    public Dictionary<SpecialFolder, FolderState> Roles { get; } = [];

    /// <summary>The named properties of the file, and those the changes add.</summary>
    public NamedPropertyRegistry Named { get; }

    /// <summary>The first free index for new folders.</summary>
    public uint NextFolderIndex { get; }

    /// <summary>The first free index for new messages.</summary>
    public uint NextMessageIndex { get; }

    /// <summary>
    /// The properties that change, by message, and so the cells of the rows that show them; null takes one away.
    /// </summary>
    public Dictionary<uint, Dictionary<ushort, Property?>> CellChanges { get; } = [];

    /// <summary>The folders that are left out, with those below them.</summary>
    public IReadOnlySet<uint> LeftOutFolders => _leftOutFolders;

    /// <summary>The folders that stay, by their node IDs.</summary>
    public IEnumerable<FolderState> RemainingFolders =>
        Folders.Values.Where(f => !_leftOutFolders.Contains(f.Nid.Value)).OrderBy(f => f.Nid.Value);

    /// <summary>Whether a message is left out, by itself or with its folder.</summary>
    public bool IsLeftOut(NodeEntry message) => _leftOutMessages.Contains(message.Nid.Value);

    /// <summary>Whether a node is a folder or belongs to one, such as its tables.</summary>
    public bool IsOfFolder(NodeEntry node) =>
        node.Nid.Type is NidType.NormalFolder or NidType.SearchFolder || OwnerOf(node.Nid, Folders) != null;

    /// <summary>The parent a node has once the change is made.</summary>
    public Nid ParentOf(NodeEntry node) => _movedMessages.TryGetValue(node.Nid.Value, out var target) ? target : node.ParentNid;

    /// <summary>
    /// Leaves out messages that turned out not to be readable, like those the options name: their folders and the search
    /// folders that list them are counted again.
    /// </summary>
    public void LeaveOutDamaged(IReadOnlyCollection<NodeEntry> messages)
    {
        if (messages.Count == 0) return;
        foreach (var entry in messages)
        {
            _leftOutMessages.Add(entry.Nid.Value);
            CellChanges.Remove(entry.Nid.Value);
            if (Folders.TryGetValue(entry.ParentNid.Value, out var parent))
                parent.Source!.Leaving.Add(entry.Nid.Value);
            if (_movedMessages.TryGetValue(entry.Nid.Value, out var target) && Folders.TryGetValue(target.Value, out var to))
                to.Source!.MovedIn.RemoveAll(r => r.RowId == entry.Nid.Value);
        }
        CountRows();
    }

    // ----- What moves -----

    // A message leaves the table of its folder for that of the folder it goes to, a folder its row in the hierarchy
    // table of its parent.
    private void MoveItems(PstChangeOptions options, HashSet<uint> needed)
    {
        var messageRows = new Dictionary<uint, List<(uint RowId, FolderState To)>>();
        var folderRows = new Dictionary<uint, List<(uint RowId, FolderState To)>>();
        foreach (var (item, target) in options.Moves)
        {
            var nid = new Nid(item);
            if (!Folders.TryGetValue(target.Value, out var to) || to.Source!.IsSearchFolder)
                throw new ArgumentException($"The file has no folder {target} to move {nid} to.", nameof(options));
            if (options.LeaveOut.Contains(nid))
                throw new ArgumentException($"{nid} cannot be both moved and left out.", nameof(options));

            if (nid.Type == NidType.NormalFolder) MoveFolder(options, nid, to, needed, folderRows);
            else MoveMessage(options, nid, to, messageRows);
        }

        // Each table that rows leave is read once.
        foreach (var (folderNid, wanted) in messageRows)
            TakeRows(Source, Folders[folderNid].Source!, NidType.ContentsTable, wanted, (to, row) => to.Source!.MovedIn.Add(row));
        foreach (var (folderNid, wanted) in folderRows)
            TakeRows(Source, Folders[folderNid].Source!, NidType.HierarchyTable, wanted, (to, row) => to.Source!.FoldersMovedIn.TryAdd(row.RowId, row));
    }

    private void MoveFolder(PstChangeOptions options, Nid nid, FolderState to, HashSet<uint> needed,
        Dictionary<uint, List<(uint RowId, FolderState To)>> rowsWanted)
    {
        if (!Folders.TryGetValue(nid.Value, out var folder) || folder.Source!.IsSearchFolder)
            throw new ArgumentException($"The file has no folder {nid}.", nameof(options));
        if (folder.ParentNid == to.Nid) return;
        if (needed.Contains(nid.Value))
            throw new ArgumentException($"The folder '{folder.Name}' ({nid}) cannot be moved: Outlook needs it where it is.", nameof(options));
        if (IsBelow(to, folder))
            throw new ArgumentException($"The folder '{folder.Name}' ({nid}) cannot be moved into itself or a folder in it.", nameof(options));
        if (to.Children.Exists(c => string.Equals(c.Name, folder.Name, StringComparison.OrdinalIgnoreCase)))
            throw new ArgumentException($"The folder '{folder.Name}' ({nid}) cannot be moved to '{to.Name}': a folder there has that name.", nameof(options));

        if (Folders.TryGetValue(folder.ParentNid.Value, out var from))
        {
            from.Children.Remove(folder);
            Want(rowsWanted, from, nid, to);
        }
        folder.ParentNid = to.Nid;
        to.Children.Add(folder);
    }

    private void MoveMessage(PstChangeOptions options, Nid nid, FolderState to, Dictionary<uint, List<(uint RowId, FolderState To)>> rowsWanted)
    {
        if (!_nodeByNid.TryGetValue(nid.Value, out var message))
            throw new ArgumentException($"The file has no message {nid}.", nameof(options));
        if (message.ParentNid == to.Nid) return;
        if (!Folders.TryGetValue(message.ParentNid.Value, out var home) || home.Source!.IsSearchFolder)
            throw new PstFormatException($"The file is damaged: the message {nid} is in {message.ParentNid}, which is not a folder.");
        home.Source.Leaving.Add(nid.Value);
        Want(rowsWanted, home, nid, to);
        _movedMessages[nid.Value] = to.Nid;
    }

    // Whether a folder is another or lies below it.
    private bool IsBelow(FolderState folder, FolderState other)
    {
        var seen = new HashSet<uint>();
        for (var current = folder; seen.Add(current.Nid.Value); )
        {
            if (current == other) return true;
            if (current.Nid == Nid.RootFolder || !Folders.TryGetValue(current.ParentNid.Value, out var up)) break;
            current = up;
        }
        return false;
    }

    private static void Want(Dictionary<uint, List<(uint RowId, FolderState To)>> rows, FolderState from, Nid row, FolderState to)
    {
        if (!rows.TryGetValue(from.Nid.Value, out var list)) rows[from.Nid.Value] = list = [];
        list.Add((row.Value, to));
    }

    // Reads the rows that move out of a table; a row the table does not have moves without cells of its own.
    private static void TakeRows(PstFile source, SourceFolder from, NidType tableType, List<(uint RowId, FolderState To)> wanted,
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
            add(to, rows.TryGetValue(rowId, out var row) ? row : new MovedRow(rowId, [], []));
    }

    // ----- What is left out -----

    private void LeaveOut(PstChangeOptions options, HashSet<uint> needed)
    {
        foreach (var nid in options.LeaveOut)
        {
            if (nid.Type is NidType.NormalFolder or NidType.SearchFolder)
            {
                if (!Folders.TryGetValue(nid.Value, out var folder))
                    throw new ArgumentException($"The file has no folder {nid}.", nameof(options));
                if (needed.Contains(nid.Value))
                    throw new ArgumentException($"The folder '{folder.Name}' ({nid}) cannot be left out: Outlook needs it, or a folder in it.", nameof(options));
                CollectSubtree(folder, _leftOutFolders);
            }
            else if (nid.Type == NidType.NormalMessage)
            {
                if (!_nodeByNid.TryGetValue(nid.Value, out var message))
                    throw new ArgumentException($"The file has no message {nid}.", nameof(options));
                _leftOutMessages.Add(nid.Value);
                if (Folders.TryGetValue(message.ParentNid.Value, out var parent))
                    parent.Source!.Leaving.Add(nid.Value);
            }
            else
            {
                throw new ArgumentException($"Only messages and folders can be left out, not {nid}.", nameof(options));
            }
        }
        foreach (var (item, target) in options.Moves)
            if (_leftOutFolders.Contains(target.Value))
                throw new ArgumentException($"{new Nid(item)} cannot be moved to the folder {target}: that folder is left out.", nameof(options));

        // The messages of a folder go with it, but for those that move elsewhere.
        foreach (var entry in Nodes)
            if (entry.Nid.Type is NidType.NormalMessage or NidType.AssocMessage && !_movedMessages.ContainsKey(entry.Nid.Value)
                && _leftOutFolders.Contains(entry.ParentNid.Value))
                _leftOutMessages.Add(entry.Nid.Value);
        foreach (var folder in RemainingFolders)
            folder.Children.RemoveAll(c => _leftOutFolders.Contains(c.Nid.Value));
    }

    // The folders that cannot be left out: those Outlook needs, those with a role, those mail is delivered to, and
    // the folders above all of them.
    private HashSet<uint> NeededFolders()
    {
        var store = Source.Store;
        var needed = new List<FolderState> { Root, Top };
        if (Folders.TryGetValue(Nid.SearchRoot.Value, out var searchRoot)) needed.Add(searchRoot);
        if (store.Properties.TryGetValue(PropertyTags.FinderEntryId, out var finder)
            && ValueReader.Binary(finder) is { } finderId && store.TryGetNid(finderId, out var finderNid)
            && Folders.TryGetValue(finderNid.Value, out var finderFolder))
            needed.Add(finderFolder);
        needed.AddRange(Roles.Values);
        if (Source.Nodes.TryGetNode(Nid.ReceiveFolderTable, out var receive))
            foreach (var row in TableContext.Read(receive).Rows)
                if (row.TryGetValue(PropertyTags.ReceiveFolderNid, out var target) && ValueReader.Int32(target) is { } nid
                    && Folders.TryGetValue((uint)nid, out var folder))
                    needed.Add(folder);

        var result = new HashSet<uint>();
        foreach (var folder in needed)
        {
            var current = folder;
            while (result.Add(current.Nid.Value) && current.Nid != Nid.RootFolder
                && Folders.TryGetValue(current.ParentNid.Value, out var parent))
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

    // ----- What changes -----

    private void RenameFolders(PstChangeOptions options)
    {
        foreach (var (nid, name) in options.FolderNames)
        {
            if (!Folders.TryGetValue(nid, out var folder) || folder.Source!.IsSearchFolder)
                throw new ArgumentException($"The file has no folder {new Nid(nid)}.", nameof(options));
            if (_leftOutFolders.Contains(nid))
                throw new ArgumentException($"The folder '{folder.Name}' ({new Nid(nid)}) cannot be both renamed and left out.", nameof(options));
            if (Folders.TryGetValue(folder.ParentNid.Value, out var parent)
                && parent.Children.Exists(c => c != folder && string.Equals(c.Name, name, StringComparison.OrdinalIgnoreCase)))
                throw new ArgumentException($"The folder '{folder.Name}' cannot be named '{name}': a folder next to it has that name.", nameof(options));
            folder.Name = name;
        }
    }

    // The properties that change, by message.
    private void ChangeMessages(PstChangeOptions options)
    {
        foreach (var (nid, change) in options.MessageChanges)
        {
            if (!_nodeByNid.TryGetValue(nid, out var message))
                throw new ArgumentException($"The file has no message {new Nid(nid)}.", nameof(options));
            if (IsLeftOut(message))
                throw new ArgumentException($"The message {new Nid(nid)} cannot be both changed and left out.", nameof(options));
            var properties = PropertiesOf(change, message);
            if (properties.Count == 0) continue;
            CellChanges[nid] = properties;
            _changedFolders.Add(ParentOf(message).Value);
        }
    }

    // The properties a change sets: named properties get their IDs, and the read flag becomes the message flags the
    // message has with it set or cleared.
    private Dictionary<ushort, Property?> PropertiesOf(MessageChange change, NodeEntry message)
    {
        var properties = new Dictionary<ushort, Property?>(change.Properties);
        foreach (var property in change.Named)
        {
            ushort id = Named.Resolve(property);
            properties[id] = new Property(id, property.Type, property.Data);
        }
        if (change.Read is bool read)
        {
            int flags;
            if (properties.TryGetValue(PropertyTags.MessageFlags, out var set) && set is { Data.Length: >= 4 })
                flags = BitConverter.ToInt32(set.Data, 0);
            else
                flags = PropertyContext.Read(Source.Nodes.OpenNode(message)).TryGetValue(PropertyTags.MessageFlags, out var value)
                    ? ValueReader.Int32(value) ?? 0
                    : 0;
            flags = read ? flags | (int)PstMessageFlags.Read : flags & ~(int)PstMessageFlags.Read;
            properties[PropertyTags.MessageFlags] = Property.Int32(PropertyTags.MessageFlags, flags);
        }
        return properties;
    }

    // The folders whose rows change, as messages leave and come in and properties the rows show change: how many
    // rows remain, and how many of them unread. A search folder loses the rows of every message that goes, and
    // shows the changes of every message that changes.
    private void CountRows()
    {
        foreach (var folder in Folders.Values)
        {
            var source = folder.Source!;
            source.RemovedRows.Clear();
            source.HasChangedRows = false;
            if (_leftOutFolders.Contains(folder.Nid.Value)) continue;
            bool search = source.IsSearchFolder;
            bool affected = search
                ? _leftOutMessages.Count > 0 || CellChanges.Count > 0
                : source.Leaving.Count > 0 || source.MovedIn.Count > 0 || _changedFolders.Contains(folder.Nid.Value);
            if (!affected) continue;

            int count = 0, unread = 0;
            if (source.Nodes.TryGetValue(search ? NidType.SearchContentsTable : NidType.ContentsTable, out var tableNode))
            {
                var table = TableContext.Read(Source.Nodes.OpenNode(tableNode));
                foreach (var row in table.Rows)
                {
                    if (search ? _leftOutMessages.Contains(row.RowId) : source.Leaving.Contains(row.RowId))
                    {
                        source.RemovedRows.Add(row.RowId);
                        continue;
                    }
                    count++;
                    int? flags = row.TryGetValue(PropertyTags.MessageFlags, out var value) ? ValueReader.Int32(value) : null;
                    if (CellChanges.TryGetValue(row.RowId, out var changes))
                    {
                        source.HasChangedRows |= Shows(table, changes);
                        if (changes.TryGetValue(PropertyTags.MessageFlags, out var set)) flags = FlagsOf(set);
                    }
                    if (flags is { } f && (f & (int)PstMessageFlags.Read) == 0) unread++;
                }
            }
            foreach (var row in source.MovedIn)
            {
                count++;
                int? flags = row.Cells.TryGetValue(Col(PropertyTags.MessageFlags, PropertyType.Integer32), out var cell) && cell.Length >= 4
                    ? BitConverter.ToInt32(cell, 0)
                    : null;
                if (CellChanges.TryGetValue(row.RowId, out var changes) && changes.TryGetValue(PropertyTags.MessageFlags, out var set))
                    flags = FlagsOf(set);
                if (flags is { } f && (f & (int)PstMessageFlags.Read) == 0) unread++;
            }
            if (source.RemovedRows.Count == 0 && source.MovedIn.Count == 0 && !source.HasChangedRows) continue;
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

    // ----- What the file holds -----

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
    private static Dictionary<uint, FolderState> ReadFolders(PstFile source, List<NodeEntry> nodes)
    {
        var encoding = source.Nodes.Options.AnsiEncoding;
        var folders = new Dictionary<uint, FolderState>();
        foreach (var entry in nodes)
        {
            if (entry.Nid.Type is not (NidType.NormalFolder or NidType.SearchFolder)) continue;
            var held = new SourceFolder(entry, PropertyContext.Read(source.Nodes.OpenNode(entry)), encoding);
            folders[entry.Nid.Value] = new FolderState
            {
                Nid = entry.Nid,
                ParentNid = entry.ParentNid,
                Name = held.Name,
                ContainerClass = held.ContainerClass,
                MessageCount = held.MessageCount,
                UnreadCount = held.UnreadCount,
                Source = held,
            };
        }
        foreach (var entry in nodes)
            if (OwnerOf(entry.Nid, folders) is { } owner)
                owner.Source!.Nodes.TryAdd(entry.Nid.Type, entry);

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
}

using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using OutlookPst.Foundation;
using OutlookPst.Ltp;
using OutlookPst.Ndb;
using static OutlookPst.Messaging.FolderTables;

namespace OutlookPst.Messaging;

/// <summary>
/// Writes a store from a file there is, with the changes of a <see cref="ChangePlan"/>: as a copy
/// (<see cref="StoreCopier"/>), or in the file itself (<see cref="StoreUpdater"/>). What does not change is taken over as
/// it is; the folders that change get their properties and tables written anew.
/// </summary>
internal abstract class ChangedStoreWriter : StoreWriter
{
    private const int ProgressNodes = 256;

    private static readonly Bid NoBid = new(0);
    private static readonly Nid NoNid = new(0);

    private readonly INodeCarrier _carrier;
    private readonly CancellationToken _cancel;
    // The nodes of the store as a whole that are written at the end: taken over, or written anew when they change.
    private readonly Dictionary<uint, NodeEntry> _storeNodes = [];

    private protected ChangedStoreWriter(ChangePlan plan, NdbOutput output, INodeCarrier carrier, PstChangeOptions options, StoreSettings settings)
        : base(output, new FolderTree(plan), plan.Named, plan.StoreUid, plan.NextMessageIndex, options.StoreDisplayName ?? plan.StoreName, settings)
    {
        Plan = plan;
        _carrier = carrier;
        _cancel = options.CancellationToken;
    }

    private protected ChangePlan Plan { get; }

    private protected PstFile Source => Plan.Source;

    /// <summary>The roles of the folders of the source, as paths that <see cref="FolderTree.GetOrCreate"/> takes.</summary>
    public IEnumerable<(string Path, SpecialFolder Kind)> RolePathsOfSource()
    {
        foreach (var (kind, folder) in Plan.Roles)
            if (folder != Folders.Top && Folders.PathOf(folder) is { } path)
                yield return (path, kind);
    }

    // ----- What is taken over at once -----

    // The messages and the nodes of the store are taken over now; the folders, the store and its name-to-ID map at
    // Complete, written anew if they change. A file changed in place keeps them where they are.
    internal void CarryNodes(IProgress<PstCopyProgress>? progress, Action<Nid, PstFormatException>? damagedMessage)
    {
        var damaged = new List<NodeEntry>();
        int done = 0;
        foreach (var node in Plan.Nodes)
        {
            if (++done % ProgressNodes == 0)
            {
                _cancel.ThrowIfCancellationRequested();
                progress?.Report(new PstCopyProgress(done, Plan.Nodes.Count));
            }
            if (Plan.IsOfFolder(node) || Plan.IsLeftOut(node)) continue;
            if (node.Nid == Nid.MessageStore || node.Nid == Nid.NameToIdMap
                || node.Nid == Nid.ReceiveFolderTable || node.Nid == Nid.SearchActivityList || node.Nid == Nid.SearchDomain)
                _storeNodes[node.Nid.Value] = node;
            else if (node.Nid.Type != NidType.NormalMessage || damagedMessage == null)
                CarryNode(node);
            else if (!TryCarryMessage(node, damagedMessage))
                damaged.Add(node);
        }
        _cancel.ThrowIfCancellationRequested();
        Plan.LeaveOutDamaged(damaged);
        progress?.Report(new PstCopyProgress(Plan.Nodes.Count, Plan.Nodes.Count));
    }

    // A message that cannot be read is told of, and nothing of it stays.
    private bool TryCarryMessage(NodeEntry message, Action<Nid, PstFormatException> damagedMessage)
    {
        var mark = Ndb.CreateMark();
        try
        {
            CarryNode(message);
            return true;
        }
        catch (PstFormatException ex)
        {
            Ndb.RollbackTo(mark);
            damagedMessage(message.Nid, ex);
            return false;
        }
    }

    // A message, or any other node that does not belong to a folder: taken over as it is, written anew when its
    // properties change.
    private void CarryNode(NodeEntry node)
    {
        if (node.Nid.Type == NidType.NormalMessage && Plan.CellChanges.TryGetValue(node.Nid.Value, out var changes))
            WriteChangedMessage(node, Plan.ParentOf(node), changes);
        else
            _carrier.CopyNode(node, Plan.ParentOf(node));
    }

    // A message whose properties change: its property context is written anew with the changes; its recipients,
    // attachments and the values that stay in subnodes of their own are taken over as they are.
    private void WriteChangedMessage(NodeEntry entry, Nid parent, Dictionary<ushort, Property?> changes)
    {
        var nodes = Source.Nodes;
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
                kept.Add(new SlEntry(sub.Nid, _carrier.CopyData(sub.BidData), _carrier.CopySubnodes(sub.BidSub)));
        var (bid, subBid) = Ltp.Write(content, kept);
        Ndb.AddNode(entry.Nid, bid, subBid, parent);
    }

    // ----- What is written at the end -----

    /// <summary>Writes the folders and the store, or takes over what of them does not change.</summary>
    private protected void WriteFoldersAndStore()
    {
        var inbox = Folders.WithRole(SpecialFolder.Inbox);
        var oldInbox = RoleInSource(SpecialFolder.Inbox);
        bool inboxChanged = inbox != oldInbox;
        bool folderRolesChanged = inboxChanged || Array.Exists(FolderRoles.NamedByFolders, r => RoleChanged(r.Kind));
        foreach (var folder in Folders.All)
        {
            _cancel.ThrowIfCancellationRequested();
            if (folder.Source == null) WriteFolder(folder);
            else WriteChangedFolder(folder, namesRoles: folderRolesChanged && (folder == Folders.Root || folder == inbox || folder == oldInbox));
        }
        Dispose(); // the folder listings are written; the temporary file is no longer needed

        bool storeChanged = DisplayName != Plan.StoreName || inboxChanged || Array.Exists(FolderRoles.NamedByStore, r => RoleChanged(r.Kind));
        if (storeChanged && StoreNode(Nid.MessageStore) is { } storeNode) WriteStoreProperties(storeNode);
        else Carry(Nid.MessageStore);

        if (inboxChanged) WriteReceiveFolderTable(StoreNode(Nid.ReceiveFolderTable), oldInbox, inbox);
        else Carry(Nid.ReceiveFolderTable);

        // The search activity list names search folders, the search domain the folders searched (by their index).
        var leftOutIndexes = new HashSet<uint>(Plan.LeftOutFolders.Select(nid => new Nid(nid).Index));
        WriteFolderList(Nid.SearchActivityList, Plan.LeftOutFolders.Contains);
        WriteFolderList(Nid.SearchDomain, nid => leftOutIndexes.Contains(new Nid(nid).Index));

        if (Named.HasNewNames) WriteNameToIdMap();
        else Carry(Nid.NameToIdMap);
    }

    // A node of the store as a whole, which a file may lack.
    private NodeEntry? StoreNode(Nid nid) => _storeNodes.TryGetValue(nid.Value, out var node) ? node : null;

    private void Carry(Nid storeNode)
    {
        if (StoreNode(storeNode) is { } node) _carrier.CopyNode(node);
    }

    private FolderState? RoleInSource(SpecialFolder kind) => Plan.Roles.TryGetValue(kind, out var folder) ? folder : null;

    private bool RoleChanged(SpecialFolder kind) => Folders.WithRole(kind) != RoleInSource(kind);

    private void WriteChangedFolder(FolderState folder, bool namesRoles)
    {
        var copied = folder.Source!;
        bool rowsChanged = copied.RemovedRows.Count > 0 || copied.HasChangedRows;
        bool contentsChanged = rowsChanged || copied.MovedIn.Count > 0 || folder.Rows.Count > 0 || folder.SpooledRows.Count > 0;
        bool hierarchyChanged = folder.ChildrenChanged || folder.Children.Exists(c => c.RowChanged);
        bool propertiesChanged = namesRoles || folder.RowChanged;

        foreach (var (type, node) in copied.Nodes.OrderBy(n => n.Value.Nid.Value))
        {
            if (type == folder.Nid.Type)
            {
                if (propertiesChanged) WriteFolderProperties(folder, namesRoles);
                else _carrier.CopyNode(node, folder.ParentNid);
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
                    _carrier.CopyNode(node);
                    break;
            }
        }
        if (copied.IsSearchFolder) return;
        if (hierarchyChanged && !copied.Nodes.ContainsKey(NidType.HierarchyTable)) WriteHierarchyTable(folder, null);
        if (contentsChanged && !copied.Nodes.ContainsKey(NidType.ContentsTable)) WriteContentsTable(folder, null);
    }

    // The properties of a copied folder, with what changed: its name, its counts, whether it has subfolders, its
    // container class, and on the root folder and the Inbox the folders that hold a role.
    private void WriteFolderProperties(FolderState folder, bool namesRoles)
    {
        var copied = folder.Source!;
        var props = new Dictionary<ushort, Property>();
        foreach (var value in copied.Properties.Values)
            props[value.Id] = CopyOf(value);
        if (!string.Equals(folder.Name, copied.Name, StringComparison.Ordinal))
            props[PropertyTags.DisplayName] = Property.Unicode(PropertyTags.DisplayName, folder.Name);
        props[PropertyTags.ContentCount] = Property.Int32(PropertyTags.ContentCount, folder.MessageCount);
        props[PropertyTags.ContentUnreadCount] = Property.Int32(PropertyTags.ContentUnreadCount, folder.UnreadCount);
        props[PropertyTags.Subfolders] = Property.Bool(PropertyTags.Subfolders, folder.HasSubfolders);
        if (!string.IsNullOrEmpty(folder.ContainerClass) && !string.Equals(folder.ContainerClass, copied.ContainerClass, StringComparison.Ordinal))
            props[PropertyTags.ContainerClass] = Property.Unicode(PropertyTags.ContainerClass, folder.ContainerClass!);
        if (namesRoles)
        {
            foreach (var (id, _) in FolderRoles.NamedByFolders) props.Remove(id);
            if (folder == Folders.Root || folder == Folders.WithRole(SpecialFolder.Inbox))
                foreach (var (id, kind) in FolderRoles.NamedByFolders)
                    if (Folders.WithRole(kind) is { } target)
                        props[id] = Property.Binary(id, EntryId.ForNode(StoreUid, target.Nid));
        }

        var pc = new PropertyContextBuilder();
        foreach (var property in props.Values) pc.Add(property);
        Ltp.WriteNode(folder.Nid, pc.Build(), folder.ParentNid);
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
        TableContext? table = node is { } n ? TableContext.Read(Source.Nodes.OpenNode(n)) : null;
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

        Ltp.WriteNode(node?.Nid ?? new Nid(NidType.HierarchyTable, folder.Nid.Index), tc.Build(), node?.ParentNid ?? NoNid);
    }

    // The contents table of a copied folder (the search contents table of a search folder): its rows without
    // those that leave, with the properties that change, then the rows of the messages moved into it, then those
    // of the messages added.
    private void WriteContentsTable(FolderState folder, NodeEntry? node)
    {
        var copied = folder.Source!;
        if (node is { } existing && TryChangeRows(folder, existing)) return;
        var tc = new TableContextBuilder();
        TableContext? table = node is { } n ? TableContext.Read(Source.Nodes.OpenNode(n)) : null;
        if (table != null) AddColumnsOf(tc, table);
        if (!copied.IsSearchFolder) AddColumns(tc, ContentsColumns);

        // The columns are all known before the first row, so the rows can be written one at a time: the table of a
        // folder with very many messages is not held as a whole.
        foreach (var moved in copied.MovedIn) AddColumns(tc, moved.Columns);
        var columns = tc.ColumnTags.ToList();
        var rows = Ltp.BeginTable(tc);

        if (table != null)
            foreach (var row in table.Rows)
                if (!copied.RemovedRows.Contains(row.RowId))
                    rows.AddRow(row.RowId, WithChanges(row.RowId, CellsOf(row), table.Columns.Select(c => c.Tag)));
        foreach (var moved in copied.MovedIn)
            rows.AddRow(moved.RowId, WithChanges(moved.RowId, new Dictionary<uint, byte[]>(moved.Cells), columns));
        foreach (var row in Listings.RowsOf(folder))
            rows.AddRow(row.RowId, ContentsCells(row));

        Ltp.WriteNode(node?.Nid ?? new Nid(NidType.ContentsTable, folder.Nid.Index), rows, node?.ParentNid ?? NoNid);
    }

    // The cells of a copied row, with the properties of its message that change.
    private protected Dictionary<uint, byte[]> WithChanges(uint rowId, Dictionary<uint, byte[]> cells, IEnumerable<PropertyTag> columns) =>
        Plan.CellChanges.TryGetValue(rowId, out var changes) ? ChangedCells(cells, columns, changes) : cells;

    /// <summary>
    /// Changes the contents table of a folder where it lies, without writing all of it. False when it has to be written
    /// as a whole, as in a copy.
    /// </summary>
    private protected virtual bool TryChangeRows(FolderState folder, NodeEntry node) => false;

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

    // The properties of the store, with what changed: its name, and the folders it names for a role.
    private void WriteStoreProperties(NodeEntry node)
    {
        var props = new Dictionary<ushort, Property>();
        foreach (var value in PropertyContext.Read(Source.Nodes.OpenNode(node)).Values)
            props[value.Id] = CopyOf(value);
        props[PropertyTags.DisplayName] = Property.Unicode(PropertyTags.DisplayName, DisplayName);

        int mask = props.TryGetValue(PropertyTags.ValidFolderMask, out var stored) && stored.Data.Length >= 4
            ? BitConverter.ToInt32(stored.Data, 0)
            : PropertyTags.FolderMaskIpmSubtree | PropertyTags.FolderMaskFinder;
        mask = SetBit(mask, PropertyTags.FolderMaskInbox, Folders.WithRole(SpecialFolder.Inbox) != null);
        foreach (var (id, kind, bit) in FolderRoles.NamedByStore)
        {
            var target = Folders.WithRole(kind);
            mask = SetBit(mask, bit, target != null);
            if (target != null) props[id] = Property.Binary(id, EntryId.ForNode(StoreUid, target.Nid));
            else props.Remove(id);
        }
        props[PropertyTags.ValidFolderMask] = Property.Int32(PropertyTags.ValidFolderMask, mask);

        var pc = new PropertyContextBuilder();
        foreach (var property in props.Values) pc.Add(property);
        Ltp.WriteNode(node.Nid, pc.Build(), node.ParentNid);
    }

    private static int SetBit(int mask, int bit, bool on) => on ? mask | bit : mask & ~bit;

    // The receive folder table with another Inbox: the classes delivered to the old one go to the new one. Without
    // an old one, the "IPM" class is delivered to the new one, which is how Outlook finds the Inbox.
    private void WriteReceiveFolderTable(NodeEntry? node, FolderState? oldInbox, FolderState? inbox)
    {
        var tc = new TableContextBuilder();
        TableContext? table = node is { } n ? TableContext.Read(Source.Nodes.OpenNode(n)) : null;
        if (table != null) AddColumnsOf(tc, table);
        AddColumns(tc, [(PropertyTags.MessageClass, PropertyType.String), (PropertyTags.ReceiveFolderNid, PropertyType.Integer32)]);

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
            tc.AddRow(Folders.Top.Nid.Value, new Dictionary<uint, byte[]>
            {
                [Col(PropertyTags.MessageClass, PropertyType.String)] = Utf16(string.Empty),
                [targetTag] = BitConverter.GetBytes(Folders.Top.Nid.Value),
            });
            rowIds.Add(Folders.Top.Nid.Value);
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

        Ltp.WriteNode(Nid.ReceiveFolderTable, tc.Build(), node?.ParentNid ?? NoNid);
    }

    // A node that lists folders by their NIDs, without the folders that were left out.
    private void WriteFolderList(Nid nid, Func<uint, bool> leftOut)
    {
        if (Plan.LeftOutFolders.Count == 0 || StoreNode(nid) is not { } node)
        {
            Carry(nid);
            return;
        }
        byte[] list = Source.Nodes.ReadData(node.DataBid).ToArray();
        var kept = new List<byte>(list.Length);
        for (int i = 0; i + 4 <= list.Length; i += 4)
            if (!leftOut(BitConverter.ToUInt32(list, i)))
                kept.AddRange(list.AsSpan(i, 4).ToArray());
        Bid data = kept.Count > 0 ? DataTreeBuilder.Build(Ndb, [.. kept]) : NoBid;
        Ndb.AddNode(node.Nid, data, _carrier.CopySubnodes(node.SubnodeBid), node.ParentNid);
    }
}

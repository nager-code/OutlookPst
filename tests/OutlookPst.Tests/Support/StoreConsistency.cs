using OutlookPst.Foundation;
using OutlookPst.Ltp;
using OutlookPst.Messaging;
using OutlookPst.Ndb;

namespace OutlookPst.Tests.Support;

/// <summary>
/// Checks that what a store says of itself in several places agrees, as scanpst checks it: the counts of a folder and
/// the rows of its contents table, the rows of a hierarchy table and the folders under it, the messages of a folder
/// and the rows that list them, the rows of a search folder and the messages they name, the folders the store names
/// for a role, the search folders of the search activity list, and the names of the named properties used.
/// </summary>
internal static class StoreConsistency
{
    private const ushort ReceiveFolderColumn = 0x6605;

    public static List<string> Problems(PstFile pst)
    {
        var problems = new List<string>();
        var nodes = pst.Nodes.EnumerateNodes().ToDictionary(n => n.Nid.Value);
        var childrenOf = nodes.Values
            .Where(n => n.Nid.Type is NidType.NormalFolder or NidType.SearchFolder && n.Nid != Nid.RootFolder)
            .ToLookup(n => n.ParentNid.Value);
        var messagesOf = nodes.Values.Where(n => n.Nid.Type == NidType.NormalMessage).ToLookup(n => n.ParentNid.Value);

        foreach (var folder in nodes.Values.Where(n => n.Nid.Type is NidType.NormalFolder or NidType.SearchFolder))
        {
            var pc = pst.ReadPropertyContext(folder.Nid);
            int count = Int(pc, PropertyTags.ContentCount);
            int unread = Int(pc, PropertyTags.ContentUnreadCount);
            bool search = folder.Nid.Type == NidType.SearchFolder;
            var tableNid = new Nid(search ? NidType.SearchContentsTable : NidType.ContentsTable, folder.Nid.Index);
            if (nodes.ContainsKey(tableNid.Value))
            {
                var rows = pst.ReadTableContext(tableNid).Rows.ToList();
                if (rows.Count != count) problems.Add($"{folder.Nid} counts {count} messages, its table lists {rows.Count}");
                int unreadRows = rows.Count(r => r.TryGetValue(PropertyTags.MessageFlags, out var f) && (f.GetInt32() & (int)PstMessageFlags.Read) == 0);
                if (unreadRows != unread) problems.Add($"{folder.Nid} counts {unread} unread, its table {unreadRows}");
                foreach (var row in rows)
                    if (!nodes.ContainsKey(row.RowId)) problems.Add($"{folder.Nid} lists {row.RowId:X}, which the file does not have");
                if (!search)
                {
                    var listed = rows.Select(r => r.RowId).ToHashSet();
                    foreach (var message in messagesOf[folder.Nid.Value])
                        if (!listed.Contains(message.Nid.Value)) problems.Add($"{folder.Nid} does not list its message {message.Nid}");
                    foreach (var row in rows)
                        if (nodes.TryGetValue(row.RowId, out var message) && message.ParentNid != folder.Nid)
                            problems.Add($"{folder.Nid} lists {message.Nid}, which is in {message.ParentNid}");
                }
            }
            else if (count != 0)
            {
                problems.Add($"{folder.Nid} counts {count} messages and has no table");
            }

            var children = childrenOf[folder.Nid.Value].ToList();
            bool hasSubfolders = pc.TryGetValue(PropertyTags.Subfolders, out var sub) && sub.GetBoolean();
            if (hasSubfolders != children.Count > 0)
                problems.Add($"{folder.Nid} says it has {(hasSubfolders ? "" : "no ")}subfolders, it has {children.Count}");
            var hierarchyNid = new Nid(NidType.HierarchyTable, folder.Nid.Index);
            if (search || !nodes.ContainsKey(hierarchyNid.Value)) continue;
            var hierarchy = pst.ReadTableContext(hierarchyNid).Rows.ToDictionary(r => r.RowId);
            foreach (var child in children)
            {
                if (!hierarchy.TryGetValue(child.Nid.Value, out var row))
                {
                    problems.Add($"{folder.Nid} does not list its folder {child.Nid}");
                    continue;
                }
                var childPc = pst.ReadPropertyContext(child.Nid);
                foreach (var id in new[] { PropertyTags.ContentCount, PropertyTags.ContentUnreadCount })
                    if (row.TryGetValue(id, out var cell) && cell.GetInt32() != Int(childPc, id))
                        problems.Add($"{folder.Nid} gives {child.Nid} 0x{id:X4} = {cell.GetInt32()}, the folder says {Int(childPc, id)}");
                if (row.TryGetValue(PropertyTags.Subfolders, out var flag) && childPc.TryGetValue(PropertyTags.Subfolders, out var own)
                    && flag.GetBoolean() != own.GetBoolean())
                    problems.Add($"{folder.Nid} gives {child.Nid} other subfolders than the folder");
            }
            foreach (var rowId in hierarchy.Keys)
                if (!children.Any(c => c.Nid.Value == rowId))
                    problems.Add($"{folder.Nid} lists the folder {rowId:X}, which is not under it");
        }

        var store = pst.Store;
        foreach (SpecialFolder kind in Enum.GetValues<SpecialFolder>())
            _ = store.GetSpecialFolder(kind);
        foreach (var id in new[] { PropertyTags.IpmSubTreeEntryId, PropertyTags.IpmWastebasketEntryId, PropertyTags.FinderEntryId,
                     PropertyTags.IpmOutboxEntryId, PropertyTags.IpmSentMailEntryId })
            if (store.Properties.TryGetValue(id, out var entryId)
                && (!store.TryGetNid(entryId.GetBinary(), out var nid) || !nodes.ContainsKey(nid.Value)))
                problems.Add($"The store names a folder in 0x{id:X4} that the file does not have");
        if (nodes.ContainsKey(0x62B))
            foreach (var row in pst.ReadTableContext(new Nid(0x62B)).Rows)
                if (row.TryGetValue(ReceiveFolderColumn, out var target) && !nodes.ContainsKey((uint)target.GetInt32()))
                    problems.Add($"The receive folder table delivers to {target.GetInt32():X}, which the file does not have");
        if (nodes.TryGetValue(0x201, out var sal) && sal.DataBid.Value != 0)
        {
            var list = pst.Nodes.ReadData(sal.DataBid).ToArray();
            for (int i = 0; i + 4 <= list.Length; i += 4)
                if (!nodes.ContainsKey(BitConverter.ToUInt32(list, i)))
                    problems.Add($"The search activity list names {BitConverter.ToUInt32(list, i):X}, which the file does not have");
        }

        var names = pst.NamedProperties;
        foreach (var message in nodes.Values.Where(n => n.Nid.Type == NidType.NormalMessage))
            foreach (var value in PropertyContext.Read(pst.Nodes.OpenNode(message)).Values)
                if (value.Id >= 0x8000 && !names.TryGetName(value.Id, out _))
                    problems.Add($"{message.Nid} has the property 0x{value.Id:X4}, which the name-to-ID map does not name");
        return problems;
    }

    private static int Int(PropertyContext pc, ushort id) => pc.TryGetValue(id, out var value) ? value.GetInt32() : 0;
}

using System;
using System.Collections.Generic;
using OutlookPst.Foundation;
using OutlookPst.Ltp;
using OutlookPst.Ndb;
using static OutlookPst.Messaging.FolderTables;

namespace OutlookPst.Messaging;

/// <summary>Changes a file where it lies: what the plan does not touch stays, block for block.</summary>
internal sealed class StoreUpdater(ChangePlan plan, NdbUpdater updater, PstUpdateOptions options, StoreSettings settings)
    : ChangedStoreWriter(plan, updater, new NodeKeeper(updater), options, settings)
{
    private readonly NdbUpdater _updater = updater;

    public override bool CreatesMissingFolders { get; } = options.CreateMissingFolders;

    // The file grows as it needs to; there are no further parts to roll into.
    public override long BytesToComplete() => 0;

    private protected override PstHeader CompleteStore()
    {
        WriteFoldersAndStore();
        _updater.DeleteUntouched(Plan.Nodes);
        return _updater.Commit();
    }

    // The contents table of a folder (of a search folder: its search contents table)
    // is changed where it is: the rows of the messages that leave are taken out, the cells of the properties that
    // change get their values, and the rows of the messages moved in and added go to its end. Of a folder with
    // very many messages only a few blocks are written. False when the table has to be written as a whole: it
    // lacks a column the rows that come fill, a value lies in a subnode of its own or would need one, no row
    // would be left, very much of it changes, or it is not laid out to be changed (see TableChange).
    private protected override bool TryChangeRows(FolderState folder, NodeEntry node)
    {
        var copied = folder.Source!;
        var table = TableChange.Open(Source.Nodes, node);
        if (table == null) return false;

        foreach (uint rowId in copied.RemovedRows)
            if (!table.Remove(rowId)) return false;

        var columns = new List<PropertyTag>();
        foreach (uint tag in table.Columns) columns.Add(new PropertyTag(tag));
        if (copied.HasChangedRows)
        {
            foreach (var (rowId, changes) in Plan.CellChanges)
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
            foreach (var row in Listings.RowsOf(folder))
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
            Ndb.AddNode(node.Nid, bid, sub, node.ParentNid);
        }
        else
        {
            // Every row has what the changes give it already.
            _updater.KeepNode(node, node.ParentNid);
        }
        return true;
    }
}

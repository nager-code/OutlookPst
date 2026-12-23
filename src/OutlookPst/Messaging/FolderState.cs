using System;
using System.Collections.Generic;
using OutlookPst.Foundation;
using OutlookPst.Ltp;
using OutlookPst.Ndb;

namespace OutlookPst.Messaging;

/// <summary>
/// A folder of the store being written: what is known of it until the store is completed, when its properties and
/// tables are written.
/// </summary>
internal sealed class FolderState
{
    public required Nid Nid { get; init; }
    public required Nid ParentNid { get; set; }
    public required string Name { get; set; }
    public string? ContainerClass { get; set; }
    public int MessageCount { get; set; }
    public int UnreadCount { get; set; }
    public List<FolderState> Children { get; } = [];
    public List<ContentsRow> Rows { get; } = [];

    /// <summary>The runs of rows that were moved to the row spool, oldest first; they come before <see cref="Rows"/>.</summary>
    public List<(long Offset, int Count)> SpooledRows { get; } = [];

    /// <summary>For a folder of the file copied or changed, what that file holds of it; null for a new folder.</summary>
    public SourceFolder? Source { get; init; }

    /// <summary>
    /// What the folder is remembered under by its path (see <see cref="FolderPath.Key"/>): "" for the top of the
    /// folders, null for a folder no path leads to, such as the second of two folders of the same name.
    /// </summary>
    public string? Key { get; set; }

    /// <summary>True when folders were added under a folder of the source, moved into or out of it, or left out of it.</summary>
    public bool ChildrenChanged
    {
        get
        {
            if (Source == null) return false;
            if (Children.Count != Source.Children.Count) return true;
            foreach (var child in Children)
                if (!Source.Children.Contains(child.Nid.Value)) return true;
            return false;
        }
    }

    /// <summary>Whether it has subfolders; a folder of the source whose subfolders stay says what the file says.</summary>
    public bool HasSubfolders => Source != null && !ChildrenChanged ? Source.HasSubfolders : Children.Count > 0;

    /// <summary>True when what the hierarchy table of the parent says of the folder changes.</summary>
    public bool RowChanged =>
        Source == null
        || !string.Equals(Name, Source.Name, StringComparison.Ordinal)
        || MessageCount != Source.MessageCount
        || UnreadCount != Source.UnreadCount
        || HasSubfolders != Source.HasSubfolders
        || !string.Equals(ContainerClass, Source.ContainerClass, StringComparison.Ordinal);
}

/// <summary>What the file being copied or changed holds of a folder, and what of that goes and comes.</summary>
internal sealed class SourceFolder
{
    public SourceFolder(NodeEntry node, PropertyContext properties, System.Text.Encoding? ansiEncoding)
    {
        IsSearchFolder = node.Nid.Type == NidType.SearchFolder;
        Nodes[node.Nid.Type] = node;
        Properties = properties;
        Name = ValueReader.String(Find(PropertyTags.DisplayName), ansiEncoding) ?? string.Empty;
        ContainerClass = ValueReader.String(Find(PropertyTags.ContainerClass), ansiEncoding);
        MessageCount = ValueReader.Int32(Find(PropertyTags.ContentCount)) ?? 0;
        UnreadCount = ValueReader.Int32(Find(PropertyTags.ContentUnreadCount)) ?? 0;
        HasSubfolders = ValueReader.Boolean(Find(PropertyTags.Subfolders)) ?? false;
    }

    public bool IsSearchFolder { get; }

    /// <summary>
    /// The nodes of the folder, by type: its property context, its tables, the queue and criteria of a search folder.
    /// </summary>
    public Dictionary<NidType, NodeEntry> Nodes { get; } = [];

    public PropertyContext Properties { get; }

    // What the folder's properties say, which its row in the hierarchy table of its parent repeats.
    public string Name { get; }
    public int MessageCount { get; }
    public int UnreadCount { get; }
    public bool HasSubfolders { get; }
    public string? ContainerClass { get; }

    /// <summary>The folders under it.</summary>
    public HashSet<uint> Children { get; } = [];

    /// <summary>The messages that leave it: left out, or moved to another folder.</summary>
    public HashSet<uint> Leaving { get; } = [];

    /// <summary>The rows of its contents table (of a search folder: its search contents table) that are left out.</summary>
    public HashSet<uint> RemovedRows { get; } = [];

    /// <summary>True when rows of its contents table show properties that change.</summary>
    public bool HasChangedRows { get; set; }

    /// <summary>The rows of messages moved into it, from the tables of the folders they leave.</summary>
    public List<MovedRow> MovedIn { get; } = [];

    /// <summary>The rows of folders moved into it, from the tables of the folders they leave.</summary>
    public Dictionary<uint, MovedRow> FoldersMovedIn { get; } = [];

    private PropertyValue? Find(ushort id) => Properties.TryGetValue(id, out var value) ? value : null;
}

/// <summary>A row of a table that goes to the table of another folder, with the columns it has there.</summary>
internal sealed record MovedRow(uint RowId, Dictionary<uint, byte[]> Cells, List<PropertyTag> Columns);

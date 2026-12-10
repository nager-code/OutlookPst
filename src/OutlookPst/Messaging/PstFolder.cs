using System.Collections.Generic;
using OutlookPst.Foundation;
using OutlookPst.Ltp;
using OutlookPst.Ndb;

namespace OutlookPst.Messaging;

/// <summary>
/// A folder of a store (MS-PST 2.4.4): its properties, its subfolders and the messages in it.
/// </summary>
/// <remarks>
/// The properties of the folder are read when first asked for, its subfolders and messages each time they are asked
/// for. A folder that a table lists but whose data is damaged or missing raises a <see cref="PstFormatException"/>
/// when it is read; its siblings can still be read.
/// </remarks>
public sealed class PstFolder
{
    /// <summary>PidTagAttributeHidden: the folder is not shown to the user.</summary>
    private const ushort AttributeHidden = 0x10F4;

    private PropertyContext? _properties;
    private PstFolder? _parent;
    private bool _endsAbove; // the folders above this one, as the file gives them, lead to an end
    private IReadOnlyList<PstFolder>? _folders;

    internal PstFolder(PstStore store, Nid nid, PstFolder? parent)
    {
        Store = store;
        Nid = nid;
        _parent = parent;
    }

    /// <summary>The store the folder is in.</summary>
    public PstStore Store { get; }

    /// <summary>The ID of the folder's node.</summary>
    public Nid Nid { get; }

    /// <summary>True for a search folder, whose messages are those of other folders that match a search.</summary>
    public bool IsSearchFolder => Nid.Type == NidType.SearchFolder;

    /// <summary>The properties of the folder, for those the members of this class do not give.</summary>
    /// <exception cref="PstFormatException">The folder is damaged or missing.</exception>
    public PropertyContext Properties => ValueReader.Once(ref _properties, this, static folder => folder.ReadProperties());

    /// <summary>The name of the folder (PidTagDisplayName), or an empty string.</summary>
    public string Name => ValueReader.String(Find(PropertyTags.DisplayName), Store.AnsiEncoding) ?? string.Empty;

    /// <summary>What the folder holds (PidTagContainerClass), such as IPF.Note or IPF.Contact; null when not given.</summary>
    public string? ContainerClass => ValueReader.String(Find(PropertyTags.ContainerClass), Store.AnsiEncoding);

    /// <summary>The number of messages in the folder, as the folder gives it (PidTagContentCount).</summary>
    public int ContentCount => ValueReader.Int32(Find(PropertyTags.ContentCount)) ?? 0;

    /// <summary>The number of unread messages, as the folder gives it (PidTagContentUnreadCount).</summary>
    public int UnreadCount => ValueReader.Int32(Find(PropertyTags.ContentUnreadCount)) ?? 0;

    /// <summary>Whether the folder has subfolders, as the folder gives it (PidTagSubfolders).</summary>
    public bool HasSubfolders => ValueReader.Boolean(Find(PropertyTags.Subfolders)) ?? false;

    /// <summary>
    /// Whether the folder is hidden from the user (PidTagAttributeHidden): settings, caches and data of other
    /// services, such as Quick Steps, the recipient cache or Teams chats.
    /// </summary>
    public bool IsHidden => ValueReader.Boolean(Find(AttributeHidden)) ?? false;

    /// <summary>The role the store gives the folder, such as Inbox or Calendar; null for none.</summary>
    /// <exception cref="PstFormatException">The store, its root folder or its Inbox is damaged.</exception>
    public SpecialFolder? SpecialFolder => Store.SpecialFolderOf(Nid);

    /// <summary>The folder this folder is in; null for the root folder.</summary>
    /// <exception cref="PstFormatException">
    /// The folder is damaged or missing, or the folders above it are above one another in a ring, which a walk up the
    /// tree would follow without end.
    /// </exception>
    public PstFolder? Parent
    {
        get
        {
            if (_parent != null || Nid == Nid.RootFolder) return _parent;
            var parentNid = Node.ParentNid;
            if (parentNid == Nid || !Store.TryGetFolder(parentNid, out var parent)) return null;
            if (!_endsAbove) CheckFoldersAbove();
            parent._endsAbove = true;
            return _parent = parent;
        }
    }

    /// <summary>
    /// The subfolders of the folder, from its hierarchy table, in the order of the table. Read once, when first asked
    /// for. A folder the table lists twice is given once; one that is this folder, or a folder it was reached through,
    /// is left out, as a damaged table can list it.
    /// </summary>
    /// <exception cref="PstFormatException">The hierarchy table is damaged.</exception>
    /// <exception cref="PstValueTooLargeException">The table is larger than <see cref="PstReadOptions.MaxValueLength"/>.</exception>
    public IReadOnlyList<PstFolder> GetFolders() => ValueReader.Once(ref _folders, this, static folder => folder.ReadFolders());

    /// <summary>
    /// The messages in the folder, from its contents table, in the order of the table: what the table gives of each
    /// message, without reading the message. The table is read when the enumeration starts.
    /// </summary>
    /// <exception cref="PstFormatException">The contents table is damaged.</exception>
    /// <exception cref="PstValueTooLargeException">The table is larger than <see cref="PstReadOptions.MaxValueLength"/>.</exception>
    public IEnumerable<PstMessageSummary> EnumerateMessages() => EnumerateTable(NidType.ContentsTable);

    /// <summary>
    /// The folder associated information: messages that hold settings of the folder, such as views and rules,
    /// rather than items.
    /// </summary>
    /// <exception cref="PstFormatException">The table is damaged.</exception>
    /// <exception cref="PstValueTooLargeException">The table is larger than <see cref="PstReadOptions.MaxValueLength"/>.</exception>
    public IEnumerable<PstMessageSummary> EnumerateAssociatedMessages() => EnumerateTable(NidType.AssocContentsTable);

    /// <inheritdoc/>
    public override string ToString() => $"Folder {Nid}";

    private Node Node => Store.File.Nodes.TryGetNode(Nid, out var node)
        ? node
        : throw new PstFormatException($"The file is damaged: folder {Nid} is listed, but the file does not have it.");

    private PropertyContext ReadProperties() => PropertyContext.Read(Node);

    // Walks up the folders as the file gives their parents, as Parent does, to where they end.
    private void CheckFoldersAbove()
    {
        var seen = new HashSet<uint> { Nid.Value };
        var nid = Nid;
        while (nid != Nid.RootFolder && nid.Type is NidType.NormalFolder or NidType.SearchFolder
            && Store.File.Nodes.TryFindNode(nid, out var entry) && entry.ParentNid != nid)
        {
            nid = entry.ParentNid;
            if (!seen.Add(nid.Value))
                throw new PstFormatException($"The file is damaged: the folders above folder {Nid} are above one another in a ring.");
        }
    }

    private IReadOnlyList<PstFolder> ReadFolders()
    {
        // A folder without a hierarchy table has no subfolders: some writers leave the table out then.
        var tableNid = new Nid(NidType.HierarchyTable, Nid.Index);
        if (!Store.File.Nodes.TryGetNode(tableNid, out var node)) return new List<PstFolder>().AsReadOnly();
        var table = TableContext.Read(node);
        // Not sized from the number of rows, which a damaged table can claim. A folder the table lists twice is one
        // folder; and the folder itself, or a folder it is in, is none of its subfolders: a walk down the tree would
        // go round without end. A tree that is only deep is read to its bottom.
        var folders = new List<PstFolder>();
        var listed = new HashSet<uint>();
        for (var above = this; above != null; above = above._parent) listed.Add(above.Nid.Value);
        foreach (var row in table.Rows)
        {
            if (listed.Add(row.RowId))
                folders.Add(new PstFolder(Store, new Nid(row.RowId), this));
        }
        // Read-only, so a caller that casts the result back to List cannot change the cached subfolders.
        return folders.AsReadOnly();
    }

    private IEnumerable<PstMessageSummary> EnumerateTable(NidType type)
    {
        var tableNid = new Nid(type, Nid.Index);
        if (!Store.File.Nodes.TryGetNode(tableNid, out var node)) yield break;
        var table = TableContext.Read(node);
        foreach (var row in table.Rows)
            yield return new PstMessageSummary(this, row);
    }

    private PropertyValue? Find(ushort id) => Properties.TryGetValue(id, out var value) ? value : null;
}

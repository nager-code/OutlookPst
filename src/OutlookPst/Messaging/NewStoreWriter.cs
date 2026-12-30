using System;
using System.Collections.Generic;
using OutlookPst.Foundation;
using OutlookPst.Ltp;
using OutlookPst.Ndb;
using static OutlookPst.Messaging.FolderTables;

namespace OutlookPst.Messaging;

/// <summary>Writes a new store, with the folders, templates and system objects Outlook expects in every one.</summary>
internal sealed class NewStoreWriter : StoreWriter
{
    private const uint FirstMessageIndex = 0x10000;

    private static readonly Bid NoBid = new(0);
    private static readonly Nid NoNid = new(0);

    private readonly NdbWriter _writer;
    private readonly FolderState _finder;
    private readonly FolderState _searchRoot;

    public NewStoreWriter(PstOutputStream output, StoreSettings settings)
        : this(new NdbWriter(output, settings.RegionLimit), settings)
    {
    }

    private NewStoreWriter(NdbWriter writer, StoreSettings settings)
        : base(writer, new FolderTree(), new NamedPropertyRegistry(), settings.NewGuid().ToByteArray(), FirstMessageIndex, settings.DisplayName, settings)
    {
        _writer = writer;
        Folders.AddDeletedItems();
        _finder = Folders.Add(Folders.Root, "Finder");

        // Search root (NID_SEARCH_FOLDER 0x2223): a search folder that is a child of the root folder, so it appears in
        // the root hierarchy, but it is not one of Folders.All: search folders use a search-contents table (0x2230),
        // not the normal folder-table triple. Written in WriteStoreObjects.
        _searchRoot = new FolderState { Nid = Nid.SearchRoot, ParentNid = Folders.Root.Nid, Name = "Search Root" };
        Folders.Root.Children.Add(_searchRoot);
    }

    public override long BytesToComplete() => BytesToComplete(_writer);

    private protected override PstHeader CompleteStore()
    {
        // What completes the store may use the space kept for it past the regions the items may fill.
        _writer.BeginCompletion();
        var deletedItems = Folders.ResolveDeletedItems();
        foreach (var folder in Folders.All) WriteFolder(folder);
        Dispose(); // the folder listings are written; the temporary file is no longer needed
        WriteStoreProperties(deletedItems);
        WriteStoreObjects();
        WriteNameToIdMap();
        return _writer.Finalize();
    }

    private void WriteStoreProperties(FolderState deletedItems)
    {
        int folderMask = PropertyTags.FolderMaskIpmSubtree | PropertyTags.FolderMaskWastebasket | PropertyTags.FolderMaskFinder;
        if (Folders.WithRole(SpecialFolder.Inbox) != null) folderMask |= PropertyTags.FolderMaskInbox;
        if (Folders.WithRole(SpecialFolder.Outbox) != null) folderMask |= PropertyTags.FolderMaskOutbox;
        if (Folders.WithRole(SpecialFolder.SentItems) != null) folderMask |= PropertyTags.FolderMaskSentmail;

        var pc = new PropertyContextBuilder()
            .Add(Property.Binary(PropertyTags.RecordKey, StoreUid))
            .Add(Property.Unicode(PropertyTags.DisplayName, DisplayName))
            .Add(Property.Int32(PropertyTags.PstPassword, 0))
            .Add(Property.Int32(PropertyTags.ValidFolderMask, folderMask))
            .Add(Property.Int32(PropertyTags.ReplFlags, 0))
            .Add(Property.Binary(PropertyTags.ReplVersionHistory, []))
            .Add(Property.Bool(PropertyTags.PstLrNoRestrictions, true))
            .Add(Property.Int32(PropertyTags.PstIdsToPids, 0))
            .Add(Property.Int32(PropertyTags.PstStoreVersion, 0))
            .Add(Property.Binary(PropertyTags.IpmSubTreeEntryId, EntryId.ForNode(StoreUid, Folders.Top.Nid)))
            .Add(Property.Binary(PropertyTags.IpmWastebasketEntryId, EntryId.ForNode(StoreUid, deletedItems.Nid)))
            .Add(Property.Binary(PropertyTags.FinderEntryId, EntryId.ForNode(StoreUid, _finder.Nid)));
        AddFolderId(pc, PropertyTags.IpmOutboxEntryId, Folders.WithRole(SpecialFolder.Outbox));
        AddFolderId(pc, PropertyTags.IpmSentMailEntryId, Folders.WithRole(SpecialFolder.SentItems));
        Ltp.WriteNode(Nid.MessageStore, pc.Build());
    }

    // Store-level template/system objects Outlook expects in every store (MS-PST 2.4). Column schemas
    // taken byte-for-byte from a real blank Outlook PST (decoded reference). Missing these yields
    // scanpst "missing template / receive folder table / outgoing queue / search …" and an Outlook
    // "out of memory" mount failure. Templates are empty TCs (schema only).
    private void WriteStoreObjects()
    {
        // Hierarchy / contents / FAI / search-contents folder-table templates (NIDs 0x60D-0x610).
        Ltp.WriteNode(new Nid(0x60D), AddColumns(new TableContextBuilder(), HierarchyColumns).Build());
        Ltp.WriteNode(new Nid(0x60E), AddColumns(new TableContextBuilder(), ContentsColumns).Build());
        Ltp.WriteNode(new Nid(0x60F), AddColumns(new TableContextBuilder(), AssocContentsColumns).Build());

        // Search-contents template (NID 0x610).
        Ltp.WriteNode(new Nid(0x610), Tc(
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
        receive.AddRow(Folders.Top.Nid.Value, new Dictionary<uint, byte[]>
        {
            [Col(0x001A, PropertyType.String)] = Utf16(string.Empty),
            [Col(0x6605, PropertyType.Integer32)] = BitConverter.GetBytes((int)Folders.Top.Nid.Value),
        });
        // The Inbox is the folder that receives the "IPM" message classes, which is how Outlook finds it.
        if (Folders.WithRole(SpecialFolder.Inbox) is { } inbox)
            receive.AddRow(inbox.Nid.Value, new Dictionary<uint, byte[]>
            {
                [Col(0x001A, PropertyType.String)] = Utf16("IPM"),
                [Col(0x6605, PropertyType.Integer32)] = BitConverter.GetBytes((int)inbox.Nid.Value),
            });
        Ltp.WriteNode(Nid.ReceiveFolderTable, receive.Build());

        // Outgoing queue table (NID 0x64C): empty.
        Ltp.WriteNode(new Nid(0x64C), Tc(
            (0x0039, PropertyType.Time), (0x0E10, PropertyType.Integer32), (0x0E14, PropertyType.Integer32)));

        // Attachment-table template (NID 0x671).
        Ltp.WriteNode(Nid.AttachmentTable, Tc(
            (PropertyTags.AttachSize, PropertyType.Integer32), (PropertyTags.AttachFilename, PropertyType.String),
            (PropertyTags.AttachMethod, PropertyType.Integer32), (PropertyTags.RenderingPosition, PropertyType.Integer32)));

        // Recipient-table template (NID 0x692).
        Ltp.WriteNode(Nid.RecipientTable, Tc(
            (PropertyTags.RecipientType, PropertyType.Integer32), (PropertyTags.Responsibility, PropertyType.Boolean),
            (PropertyTags.RecordKey, PropertyType.Binary), (PropertyTags.ObjectType, PropertyType.Integer32),
            (PropertyTags.EntryId, PropertyType.Binary), (PropertyTags.DisplayName, PropertyType.String),
            (PropertyTags.AddressType, PropertyType.String), (PropertyTags.EmailAddress, PropertyType.String),
            (PropertyTags.SearchKey, PropertyType.Binary), (PropertyTags.DisplayType, PropertyType.Integer32),
            (PropertyTags.AddressBookDisplayNamePrintable, PropertyType.String), (PropertyTags.SendRichInfo, PropertyType.Boolean)));

        // Misc templates (NIDs 0x6B6/0x6D7/0x6F8) observed in a real store.
        Ltp.WriteNode(new Nid(0x6B6), Tc(
            (0x0E33, PropertyType.Integer64), (0x0E37, PropertyType.Binary), (0x0E38, PropertyType.Integer32)));
        Ltp.WriteNode(new Nid(0x6D7), Tc(
            (0x001A, PropertyType.String), (0x0E30, PropertyType.Binary), (0x0E31, PropertyType.Binary),
            (0x0E33, PropertyType.Integer64), (0x0E34, PropertyType.Binary), (0x0E38, PropertyType.Integer32),
            (0x0E3E, PropertyType.Binary)));
        Ltp.WriteNode(new Nid(0x6F8), Tc(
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
        Ltp.WriteNode(_searchRoot.Nid, searchPc.Build(), _searchRoot.ParentNid); // parent = root folder

        // Search-contents table (NID 0x2230) — same schema as the search-contents template.
        Ltp.WriteNode(new Nid(0x2230), Tc(
            (0x0017, PropertyType.Integer32), (0x001A, PropertyType.String), (0x0036, PropertyType.Integer32),
            (0x0037, PropertyType.String), (0x0042, PropertyType.String), (0x0057, PropertyType.Boolean),
            (0x0058, PropertyType.Boolean), (0x0E03, PropertyType.String), (0x0E04, PropertyType.String),
            (0x0E05, PropertyType.String), (0x0E06, PropertyType.Time), (0x0E07, PropertyType.Integer32),
            (0x0E08, PropertyType.Integer32), (0x0E17, PropertyType.Integer32), (0x0E2A, PropertyType.Boolean),
            (0x3008, PropertyType.Time), (0x67F1, PropertyType.Integer32)));

        // Search criteria object (NID 0x2227): PC with the single search-state property.
        Ltp.WriteNode(new Nid(0x2227),
            new PropertyContextBuilder().Add(Property.Int32(0x660B, 0)).Build());

        // Search-management skeleton nodes Outlook expects to exist (empty NBT entries).
        foreach (uint nid in new uint[] { 0x1E1, 0x261, 0xE41, 0xEC1, 0xF21, 0x2226 })
            Ndb.AddNode(new Nid(nid), NoBid, NoBid, NoNid);

        // Search activity list (NID 0x201): the NIDs of the store's search folders. scanpst reports
        // "SAL missing entry" for a search folder that is not listed, and lists it when it repairs.
        Ndb.AddNode(Nid.SearchActivityList, DataTreeBuilder.Build(Ndb, BitConverter.GetBytes(_searchRoot.Nid.Value)), NoBid, NoNid);

        // NID 0xC01, which scanpst calls the HMP: a heap (client signature 0x9C) holding a BTH that
        // maps a 16-byte replication id to the NID of the folder or message carrying it. Nothing in
        // this store has such an id, so the map is empty; without the node scanpst reports "HMP not
        // found - creating". These are the bytes of the node in a store Outlook itself created.
        Ndb.AddNode(new Nid(0xC01), DataTreeBuilder.Build(Ndb, EmptyReplicationIdMap), NoBid, NoNid);
    }

    private static readonly byte[] EmptyReplicationIdMap =
    [
        0x18, 0x00, 0xEC, 0x9C,                         // HNHDR: page map at 0x18, heap signature, client signature
        0x20, 0x00, 0x00, 0x00,                         // user root: the first heap item
        0x00, 0x00, 0x00, 0x00,                         // fill levels
        0x40, 0x00, 0x00, 0x00,                         // item 1: the HID of the BTH header (item 2)
        0xB5, 0x10, 0x04, 0x00, 0x00, 0x00, 0x00, 0x00, // item 2: BTH header, 16-byte keys, 4-byte data, no records
        0x02, 0x00, 0x00, 0x00, 0x0C, 0x00, 0x10, 0x00, 0x18, 0x00, // page map: two items
    ];

    // Builds an empty Table Context with the given data columns (LtpRowId/LtpRowVer added automatically).
    private static LtpContent Tc(params (ushort id, PropertyType type)[] cols)
    {
        var tc = new TableContextBuilder();
        foreach (var c in cols) tc.AddColumn(c.id, c.type);
        return tc.Build();
    }
}

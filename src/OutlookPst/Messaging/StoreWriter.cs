using System;
using System.Collections.Generic;
using OutlookPst.Foundation;
using OutlookPst.Ltp;
using OutlookPst.Ndb;
using static OutlookPst.Messaging.FolderTables;

namespace OutlookPst.Messaging;

/// <summary>
/// Writes a message store (MS-PST 2.4) through the NDB layer: a new one (<see cref="Create"/>), a copy of a file with
/// changes (<see cref="Copy"/>), or changes to a file where it lies (<see cref="Update"/>). Messages are written as they
/// arrive (<see cref="AddMessage"/>); of each, only the row that lists it and its node are remembered. The folders, with
/// their tables, and the store itself follow at <see cref="Complete"/>.
/// </summary>
/// <remarks>
/// A writer is ready for messages from the moment there is one: what a store begins with is written, and what a source
/// cannot take is refused, by the methods that make it.
/// </remarks>
internal abstract class StoreWriter : IDisposable
{
    public const string TopName = "Top of Personal Folders";

    private readonly MessageWriter _messages;

    private protected StoreWriter(NdbOutput ndb, FolderTree folders, NamedPropertyRegistry named, byte[] storeUid,
        uint firstMessageIndex, string displayName, StoreSettings settings)
    {
        Ndb = ndb;
        Ltp = new LtpWriter(ndb);
        Folders = folders;
        Named = named;
        StoreUid = storeUid;
        DisplayName = displayName;
        Listings = new FolderListings { MaxRowsInMemory = settings.MaxRowsInMemory, SpoolDirectory = settings.SpoolDirectory };
        _messages = new MessageWriter(ndb, named, settings.NewGuid, firstMessageIndex);
    }

    /// <summary>Begins a new store, with the folders every store has.</summary>
    public static StoreWriter Create(PstOutputStream output, StoreSettings? settings = null) =>
        new NewStoreWriter(output, settings ?? StoreSettings.Default);

    /// <summary>
    /// Begins a store that is a copy of <paramref name="source"/>: its folders, messages, attachments, views, search
    /// folders and everything else it holds are taken over as they are, block by block, except what
    /// <paramref name="options"/> changes. Messages and folders can then be added as to a new store. Only the
    /// properties and tables of the folders that change are written anew: those that get or lose messages or
    /// subfolders, and their parents.
    /// </summary>
    /// <remarks>
    /// <paramref name="source"/> is only read, and must stay open until <see cref="Complete"/> returns: the folders
    /// are copied then, once it is known which of them change. Its folders are found by their names, from the top of
    /// its folders, as <see cref="FolderTree.GetOrCreate"/> is given them, and keep their roles. A source that cannot
    /// be read is refused before anything is written (see <see cref="ChangePlan.Make"/>).
    /// </remarks>
    public static ChangedStoreWriter Copy(PstOutputStream output, PstFile source, PstCopyOptions? options = null, StoreSettings? settings = null)
    {
        ArgumentNullException.ThrowIfNull(output);
        ArgumentNullException.ThrowIfNull(source);
        options ??= new PstCopyOptions();
        var store = new StoreCopier(ChangePlan.Make(source, options), output, options, settings ?? StoreSettings.Default);
        store.CarryNodes(options.Progress, options.DamagedMessage);
        return store;
    }

    /// <summary>
    /// Begins a change of <paramref name="file"/> in place, through <paramref name="updater"/>: what
    /// <paramref name="options"/> does not change stays as it is; messages and folders can then be added as to a new
    /// store. <see cref="Complete"/> commits the change.
    /// </summary>
    public static ChangedStoreWriter Update(PstFile file, NdbUpdater updater, PstUpdateOptions? options = null, StoreSettings? settings = null)
    {
        ArgumentNullException.ThrowIfNull(file);
        ArgumentNullException.ThrowIfNull(updater);
        options ??= new PstUpdateOptions();
        var store = new StoreUpdater(ChangePlan.Make(file, options), updater, options, settings ?? StoreSettings.Default);
        store.CarryNodes(progress: null, damagedMessage: null);
        return store;
    }

    private protected NdbOutput Ndb { get; }

    private protected LtpWriter Ltp { get; }

    private protected NamedPropertyRegistry Named { get; }

    /// <summary>The 16-byte ID of the store, which the entry IDs of its folders and messages carry.</summary>
    private protected byte[] StoreUid { get; }

    /// <summary>The name of the store, which Outlook shows at the root of its folders.</summary>
    public string DisplayName { get; }

    /// <summary>The folders, by path and role.</summary>
    public FolderTree Folders { get; }

    /// <summary>The rows of the messages added, until the contents tables are written.</summary>
    public FolderListings Listings { get; }

    /// <summary>
    /// Whether an item for a folder that does not exist makes it; false only for a file changed in place with
    /// <see cref="PstUpdateOptions.CreateMissingFolders"/> off.
    /// </summary>
    public virtual bool CreatesMissingFolders => true;

    /// <summary>
    /// True when undoing a failed item itself failed, so the output may hold part of that item. The
    /// file can then not be completed into a valid store.
    /// </summary>
    public bool IsDamaged { get; private set; }

    /// <summary>
    /// Adds what a folder put together in memory holds: its messages and, with theirs, the folders in it. They go where
    /// their paths lead, so a "Deleted Items" at the top is the store's own.
    /// </summary>
    public void AddContents(FolderState folder, FolderItem contents)
    {
        foreach (var message in contents.Messages) AddMessage(folder, message);
        foreach (var item in contents.Subfolders)
        {
            var child = Folders.GetOrCreateChild(folder, item.Name, item.ContainerClass);
            if (item.SpecialFolder is { } kind) Folders.SetRole(child, kind);
            AddContents(child, item);
        }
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
        ArgumentNullException.ThrowIfNull(folder);
        ArgumentNullException.ThrowIfNull(m);
        if (IsDamaged) throw new InvalidOperationException("The store is damaged by an earlier failure and cannot take more items.");
        MessageWriter.Validate(m);

        var mark = Ndb.CreateMark();
        ContentsRow row;
        try
        {
            row = _messages.Write(m, folder.Nid);
        }
        catch
        {
            try
            {
                Ndb.RollbackTo(mark);
            }
            catch
            {
                IsDamaged = true;
            }
            throw;
        }

        // Only now, when the message is in the file for good: listing it is no part of adding it that could fail.
        Listings.Add(folder, row);
        Listings.SpoolIfMany(Folders.All);
    }

    /// <summary>
    /// At most how many bytes completing the store adds to a new file: the folders, their tables with the rows of
    /// every message added, the store's own nodes, the names of the named properties and the two B-trees. An export
    /// rolls into a new part before this would no longer fit. 0 for a file changed in place, which does not roll.
    /// </summary>
    public abstract long BytesToComplete();

    private protected long BytesToComplete(NdbWriter writer, long copiedFolderBytes = 0)
    {
        long data = copiedFolderBytes + Folders.BytesToWrite + Listings.BytesToWrite + StoreSize.OfStore + Named.EncodedBytes;
        long folders = Folders.All.Count;
        // Tables and property contexts take many blocks that are not full: one for every 2 KB is more than they take.
        return writer.BytesToFinish(data, blocks: data / 2048 + 4 * folders + 64, nodes: 4 * folders + 32);
    }

    /// <summary>Writes the folders with their tables and the store itself, and finishes the file.</summary>
    public PstHeader Complete()
    {
        if (IsDamaged) throw new InvalidOperationException("The store is damaged by an earlier failure and cannot be completed.");
        return CompleteStore();
    }

    private protected abstract PstHeader CompleteStore();

    /// <summary>Releases the temporary file holding the folder listings, if one was needed.</summary>
    public void Dispose() => Listings.Dispose();

    // ----- What a new store and a changed one write alike -----

    // The property context and the tables of a folder made in this store.
    private protected void WriteFolder(FolderState f)
    {
        var pc = new PropertyContextBuilder()
            .Add(Property.Unicode(PropertyTags.DisplayName, f.Name))
            .Add(Property.Int32(PropertyTags.ContentCount, f.MessageCount))
            .Add(Property.Int32(PropertyTags.ContentUnreadCount, f.UnreadCount))
            .Add(Property.Bool(PropertyTags.Subfolders, f.HasSubfolders))
            .Add(Property.Int32(PropertyTags.PstHiddenCount, 0))
            .Add(Property.Int32(PropertyTags.PstHiddenUnread, 0));
        if (!string.IsNullOrEmpty(f.ContainerClass))
            pc.Add(Property.Unicode(PropertyTags.ContainerClass, f.ContainerClass));
        // Outlook looks up the default folders that are not mail folders on the root folder and on the Inbox.
        if (f == Folders.Root || f == Folders.WithRole(SpecialFolder.Inbox))
            foreach (var (id, kind) in FolderRoles.NamedByFolders)
                AddFolderId(pc, id, Folders.WithRole(kind));
        Ltp.WriteNode(f.Nid, pc.Build(), f.ParentNid);

        var hier = AddColumns(new TableContextBuilder(), HierarchyColumns);
        foreach (var sub in f.Children)
            hier.AddRow(sub.Nid.Value, HierarchyCells(sub));
        Ltp.WriteNode(new Nid(NidType.HierarchyTable, f.Nid.Index), hier.Build());

        var contents = Ltp.BeginTable(AddColumns(new TableContextBuilder(), ContentsColumns));
        foreach (var row in Listings.RowsOf(f))
            contents.AddRow(row.RowId, ContentsCells(row));
        Ltp.WriteNode(new Nid(NidType.ContentsTable, f.Nid.Index), contents);

        var fai = AddColumns(new TableContextBuilder(), AssocContentsColumns);
        Ltp.WriteNode(new Nid(NidType.AssocContentsTable, f.Nid.Index), fai.Build());
    }

    private protected void AddFolderId(PropertyContextBuilder pc, ushort propertyId, FolderState? folder)
    {
        if (folder != null) pc.Add(Property.Binary(propertyId, EntryId.ForNode(StoreUid, folder.Nid)));
    }

    private protected void WriteNameToIdMap()
    {
        var pc = new PropertyContextBuilder()
            .Add(Property.Int32(PropertyTags.NameidBucketCount, NamedPropertyRegistry.BucketCount))
            .Add(Property.Binary(PropertyTags.NameidStreamGuid, Named.GuidStream()))
            .Add(Property.Binary(PropertyTags.NameidStreamEntry, Named.EntryStream()))
            .Add(Property.Binary(PropertyTags.NameidStreamString, Named.StringStream()));
        foreach (var bucket in Named.Buckets())
            pc.Add(Property.Binary((ushort)(PropertyTags.NameidBucketBase + bucket.Key), bucket.Value));
        Ltp.WriteNode(Nid.NameToIdMap, pc.Build());
    }
}

/// <summary>How a store is written, apart from what goes into it.</summary>
internal sealed record StoreSettings
{
    public static StoreSettings Default { get; } = new();

    /// <summary>The name of a new store, which Outlook shows at the root of its folders.</summary>
    public string DisplayName { get; init; } = "Personal Folders";

    /// <summary>The allocation map regions the items of a new file may fill; fewer in the tests.</summary>
    public int RegionLimit { get; init; } = PstConstants.MaxAMapRegions;

    /// <summary>
    /// Where the IDs of the store and the search keys of messages come from. A generator of test files that must be
    /// the same on every run gives IDs of its own.
    /// </summary>
    public Func<Guid> NewGuid { get; init; } = Guid.NewGuid;

    /// <summary>See <see cref="FolderListings.MaxRowsInMemory"/>.</summary>
    public int MaxRowsInMemory { get; init; } = FolderListings.DefaultMaxRowsInMemory;

    /// <summary>See <see cref="FolderListings.SpoolDirectory"/>.</summary>
    public string? SpoolDirectory { get; init; }
}

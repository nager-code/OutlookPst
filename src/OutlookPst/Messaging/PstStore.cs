using System;
using System.Buffers.Binary;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.Text;
using OutlookPst.Foundation;
using OutlookPst.Ltp;
using OutlookPst.Ndb;

namespace OutlookPst.Messaging;

/// <summary>
/// The message store of a file (MS-PST 2.4.3): its name, its folders and the folders it names for a role, such as
/// the top of the folders a user sees or Sent Items. Read with <see cref="PstFile.Store"/>.
/// </summary>
/// <remarks>
/// Folders and messages are read when asked for. A folder or message whose data is damaged raises a
/// <see cref="PstFormatException"/> when it is read, without keeping the others from being read.
/// </remarks>
public sealed class PstStore
{
    /// <summary>The receive folder table (MS-PST 2.4.3.3): which folder messages of a class are delivered to.</summary>
    private static readonly Nid ReceiveFolderTable = new Nid(0x62B);

    private const ushort ReceiveFolderNid = 0x6605;

    private PstFolder? _root;
    private Dictionary<uint, SpecialFolder>? _specialFolders;

    internal PstStore(PstFile file, PropertyContext properties)
    {
        File = file;
        Properties = properties;
        AnsiEncoding = file.Nodes.Options.AnsiEncoding;
    }

    /// <summary>The file the store is in.</summary>
    public PstFile File { get; }

    /// <summary>The properties of the store, for those the members of this class do not give.</summary>
    public PropertyContext Properties { get; }

    /// <summary>The name of the store (PidTagDisplayName), or an empty string.</summary>
    public string DisplayName => ValueReader.String(Find(PropertyTags.DisplayName), AnsiEncoding) ?? string.Empty;

    /// <summary>
    /// The root folder of the file. Outlook shows the folder under it that <see cref="IpmSubtree"/> gives; the root
    /// itself holds that folder next to internal ones, such as search folders and views.
    /// </summary>
    public PstFolder RootFolder => ValueReader.Once(ref _root, this, static store => new PstFolder(store, Nid.RootFolder, parent: null));

    /// <summary>
    /// The folder at the top of the folders a user sees ("Top of Personal Folders", "IPM_SUBTREE"), as the store
    /// names it (PidTagIpmSubTreeEntryId); null when it names none, or none the file has.
    /// </summary>
    public PstFolder? IpmSubtree => FolderOfEntryId(Find(PropertyTags.IpmSubTreeEntryId));

    /// <summary>The encoding of 8-bit strings that do not name their own.</summary>
    internal Encoding AnsiEncoding { get; }

    /// <summary>
    /// The folder the store names for a role; null when it names none, or none the file has. The store names Sent
    /// Items, Deleted Items and the Outbox itself, the Inbox in its receive folder table, and the other folders on the
    /// root folder or the Inbox (MS-OXOSFLD 2.2.3).
    /// </summary>
    /// <exception cref="PstFormatException">The store, its root folder or its Inbox is damaged.</exception>
    public PstFolder? GetSpecialFolder(SpecialFolder kind)
    {
        foreach (var pair in SpecialFolders)
            if (pair.Value == kind)
                return GetFolder(new Nid(pair.Key));
        return null;
    }

    /// <summary>Gets a folder by its ID, as an entry ID or a table gives it.</summary>
    /// <exception cref="KeyNotFoundException">The file has no folder with this ID.</exception>
    public PstFolder GetFolder(Nid nid) =>
        TryGetFolder(nid, out var folder) ? folder : throw new KeyNotFoundException($"The file has no folder {nid}.");

    /// <summary>Gets a folder by its ID, if the file has a folder with this ID.</summary>
    public bool TryGetFolder(Nid nid, [NotNullWhen(true)] out PstFolder? folder)
    {
        folder = null;
        if (nid == Nid.RootFolder) folder = RootFolder;
        else if (nid.Type is NidType.NormalFolder or NidType.SearchFolder && File.Nodes.TryGetNode(nid, out _))
            folder = new PstFolder(this, nid, parent: null);
        return folder != null;
    }

    /// <summary>Opens a message by its ID, as an entry ID or a contents table gives it.</summary>
    /// <exception cref="KeyNotFoundException">The file has no message with this ID.</exception>
    /// <exception cref="PstFormatException">The message is damaged.</exception>
    public PstMessage GetMessage(Nid nid)
    {
        if (nid.Type is not (NidType.NormalMessage or NidType.AssocMessage) || !File.Nodes.TryGetNode(nid, out var node))
            throw new KeyNotFoundException($"The file has no message {nid}.");
        return new PstMessage(this, node);
    }

    /// <summary>
    /// The ID of the object an entry ID of this file refers to (MS-PST 2.4.3.2): 4 bytes of flags, the 16-byte ID of
    /// the store and the 4-byte ID of the object.
    /// </summary>
    /// <returns>False when the entry ID does not have this form or is of another store.</returns>
    public bool TryGetNid(ReadOnlySpan<byte> entryId, out Nid nid)
    {
        nid = default;
        if (entryId.Length != EntryId.Size) return false;
        var recordKey = ValueReader.Binary(Find(PropertyTags.RecordKey));
        // A store without a record key cannot tell its entry IDs from those of others: take them all.
        if (recordKey is { Length: 16 } && !entryId.Slice(4, 16).SequenceEqual(recordKey)) return false;
        nid = new Nid(BinaryPrimitives.ReadUInt32LittleEndian(entryId.Slice(20)));
        return true;
    }

    /// <summary>The role the store gives a folder, if any.</summary>
    internal SpecialFolder? SpecialFolderOf(Nid nid) =>
        SpecialFolders.TryGetValue(nid.Value, out var kind) ? kind : null;

    private Dictionary<uint, SpecialFolder> SpecialFolders =>
        ValueReader.Once(ref _specialFolders, this, static store => store.ReadSpecialFolders());

    private Dictionary<uint, SpecialFolder> ReadSpecialFolders()
    {
        var folders = new Dictionary<uint, SpecialFolder>();
        void Add(PropertyContext? properties, ushort id, SpecialFolder kind)
        {
            if (properties != null && properties.TryGetValue(id, out var value)
                && ValueReader.Binary(value) is { } entryId && TryGetNid(entryId, out var nid)
                && nid.Type == NidType.NormalFolder && File.Nodes.TryGetNode(nid, out _))
                folders.TryAdd(nid.Value, kind);
        }

        Add(Properties, PropertyTags.IpmSentMailEntryId, SpecialFolder.SentItems);
        Add(Properties, PropertyTags.IpmWastebasketEntryId, SpecialFolder.DeletedItems);
        Add(Properties, PropertyTags.IpmOutboxEntryId, SpecialFolder.Outbox);

        PstFolder? inbox = FindInbox();
        if (inbox != null) folders.TryAdd(inbox.Nid.Value, SpecialFolder.Inbox);
        foreach (var holder in new[] { RootFolder, inbox })
        {
            if (holder == null) continue;
            Add(holder.Properties, PropertyTags.IpmAppointmentEntryId, SpecialFolder.Calendar);
            Add(holder.Properties, PropertyTags.IpmContactEntryId, SpecialFolder.Contacts);
            Add(holder.Properties, PropertyTags.IpmJournalEntryId, SpecialFolder.Journal);
            Add(holder.Properties, PropertyTags.IpmNoteEntryId, SpecialFolder.Notes);
            Add(holder.Properties, PropertyTags.IpmTaskEntryId, SpecialFolder.Tasks);
            Add(holder.Properties, PropertyTags.IpmDraftsEntryId, SpecialFolder.Drafts);
        }
        return folders;
    }

    /// <summary>
    /// The Inbox: the folder the receive folder table delivers the "IPM" class to, or "IPM.Note". The table also
    /// gives a folder for all other classes, often the top of the folders, which is no Inbox.
    /// </summary>
    private PstFolder? FindInbox()
    {
        if (!File.Nodes.TryGetNode(ReceiveFolderTable, out var node)) return null;
        var table = TableContext.Read(node);
        PstFolder? best = null;
        foreach (var row in table.Rows)
        {
            if (!row.TryGetValue(PropertyTags.MessageClass, out var classValue)
                || !row.TryGetValue(ReceiveFolderNid, out var folderValue)
                || ValueReader.Int32(folderValue) is not { } folderNid)
                continue;
            var messageClass = ValueReader.String(classValue, AnsiEncoding);
            bool ipm = string.Equals(messageClass, "IPM", StringComparison.OrdinalIgnoreCase);
            if ((ipm || string.Equals(messageClass, "IPM.Note", StringComparison.OrdinalIgnoreCase))
                && TryGetFolder(new Nid((uint)folderNid), out var folder))
            {
                best = folder;
                if (ipm) break;
            }
        }
        return best;
    }

    private PstFolder? FolderOfEntryId(PropertyValue? value) =>
        ValueReader.Binary(value) is { } entryId && TryGetNid(entryId, out var nid) && TryGetFolder(nid, out var folder) ? folder : null;

    private PropertyValue? Find(ushort id) => Properties.TryGetValue(id, out var value) ? value : null;
}

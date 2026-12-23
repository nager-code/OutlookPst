using System;
using System.Collections.Generic;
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
    public string? StoreDisplayName { get; init; }

    /// <summary>
    /// Stops the change before anything of it is in the file. The change then throws
    /// <see cref="OperationCanceledException"/>.
    /// </summary>
    public CancellationToken CancellationToken { get; init; }

    /// <summary>
    /// How many items added to the file may wait to be written (see <see cref="PstExportOptions.QueueCapacity"/>).
    /// </summary>
    public int QueueCapacity { get; init => field = PstExportOptions.CheckQueueCapacity(value); } = PstExportOptions.DefaultQueueCapacity;

    /// <summary>
    /// Told about the items added to the file, every <see cref="ItemProgressInterval"/> items and once more when the
    /// file is finished (see <see cref="PstExportOptions.Progress"/>).
    /// </summary>
    public IProgress<ExportProgress>? ItemProgress { get; init; }

    /// <summary>After how many items <see cref="ItemProgress"/> is told; less than 1 counts as 1.</summary>
    public int ItemProgressInterval { get; init; } = PstExportOptions.DefaultProgressInterval;

    internal Dictionary<uint, Nid> Moves { get; } = [];

    internal Dictionary<uint, MessageChange> MessageChanges { get; } = [];

    internal Dictionary<uint, string> FolderNames { get; } = [];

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
        ArgumentNullException.ThrowIfNull(property);
        if (property.PropId >= 0x8000)
            throw new ArgumentException($"The property 0x{property.PropId:X4} is a named property; set it by its name.", nameof(property));
        if (property.Type == PropertyType.Object)
            throw new ArgumentException("A property that refers to an object cannot be set.", nameof(property));
        ChangeOf(message).Properties[property.PropId] = property;
    }

    /// <summary>Gives a message a named property, or another value for one it has; a name the file does not know is added.</summary>
    public void SetProperty(Nid message, NamedProperty property)
    {
        ArgumentNullException.ThrowIfNull(property);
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
    public readonly Dictionary<ushort, Property?> Properties = [];
    public readonly List<NamedProperty> Named = [];
}

/// <summary>What to change when a file is copied (see <see cref="PstExportSession.CreateCopy"/>).</summary>
public sealed class PstCopyOptions : PstChangeOptions
{
    /// <summary>
    /// Reported now and then while the nodes of the file are copied, which is most of the work and happens before
    /// <see cref="PstExportSession.CreateCopy"/> returns.
    /// </summary>
    public IProgress<PstCopyProgress>? Progress { get; init; }

    /// <summary>
    /// Called for each message whose data or attachments cannot be read; the message is then left out of the copy as
    /// if <see cref="PstChangeOptions.LeaveOut"/> named it, and what was written of it is undone. Without it, such a
    /// message stops the copy with a <see cref="PstFormatException"/>. Only messages are skipped: a damaged folder or
    /// store node always stops the copy.
    /// </summary>
    public Action<Nid, PstFormatException>? DamagedMessage { get; init; }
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
    public bool CreateMissingFolders { get; init; } = true;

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
    public bool VerifyReferenceCounts { get; init; }
}

/// <summary>How far a copy is: the nodes of the file copied so far, and in all.</summary>
public readonly record struct PstCopyProgress(int NodesCopied, int NodeCount);


using System;

namespace OutlookPst.Messaging;

/// <summary>
/// What the items of this library that are not mails have in common: a contact, an appointment, a task, a note and a
/// distribution list. A type of the caller's own implements <see cref="IPstItem"/> instead and sets the same on the
/// message it maps to.
/// </summary>
public abstract class PstItem : IPstItem
{
    private protected PstItem()
    {
    }

    /// <summary>
    /// A mark of the caller's own, such as the ID of the item in the store it comes from. It is not written to the
    /// file: an export hands it back in <see cref="ExportItemError.Tag"/> when the item cannot be written, so that the
    /// caller knows which of its items are not in the PST.
    /// </summary>
    public object? Tag { get; set; }

    /// <summary>
    /// When the item was made (UTC), which Outlook shows as "Created". Null, as by default, takes the time at which the
    /// item is added.
    /// </summary>
    public DateTime? CreationTimeUtc { get; set; }

    /// <summary>
    /// When the item was last changed (UTC), which Outlook shows as "Modified". Null, as by default, takes the time at
    /// which the item is added.
    /// </summary>
    public DateTime? LastModificationTimeUtc { get; set; }

    /// <inheritdoc/>
    public abstract string? ContainerClass { get; }

    /// <summary>
    /// Maps the item to the message it is stored as, with its <see cref="Tag"/> and the dates it names.
    /// </summary>
    public MessageItem ToMessageItem()
    {
        var message = CreateMessage();
        message.Tag = Tag;
        if (CreationTimeUtc is { } created) message.CreationTimeUtc = created;
        if (LastModificationTimeUtc is { } changed) message.LastModificationTimeUtc = changed;
        return message;
    }

    // The message of the item's type, without what all items have in common.
    private protected abstract MessageItem CreateMessage();
}

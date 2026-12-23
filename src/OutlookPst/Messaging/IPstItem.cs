namespace OutlookPst.Messaging;

/// <summary>
/// Something a folder of a PST can hold: a contact, an appointment, a task, a note, a distribution list, or a type of
/// the caller's own. An item says how it is stored, so an export (<see cref="PstExportSession.Add"/>) and a folder
/// (<see cref="FolderItem.Add"/>) take every type alike.
/// </summary>
public interface IPstItem
{
    /// <summary>
    /// What a folder made for such items holds (PidTagContainerClass), such as IPF.Contact; null when the item asks
    /// for none. A folder that exists already keeps the class it has.
    /// </summary>
    string? ContainerClass { get; }

    /// <summary>Maps the item to the message it is stored as.</summary>
    MessageItem ToMessageItem();
}

/// <summary>What the folders of Outlook hold (PidTagContainerClass, MS-OXOSFLD 2.2.1).</summary>
internal static class ContainerClasses
{
    public const string Mail = "IPF.Note";
    public const string Appointments = "IPF.Appointment";
    public const string Contacts = "IPF.Contact";
    public const string Tasks = "IPF.Task";
    public const string Notes = "IPF.StickyNote";
    public const string Journal = "IPF.Journal";
}

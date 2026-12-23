using System;

namespace OutlookPst.Messaging;

/// <summary>
/// The roles of the standard folders: which property names the folder that has one, what such a folder is called when it
/// is made for the role, and what it holds.
/// </summary>
internal static class FolderRoles
{
    public const string DeletedItemsName = "Deleted Items";

    /// <summary>
    /// The roles the root folder and the Inbox name: Outlook looks up the default folders that are not mail folders
    /// there (MS-OXOSFLD 2.2.3).
    /// </summary>
    public static readonly (ushort Id, SpecialFolder Kind)[] NamedByFolders =
    [
        (PropertyTags.IpmAppointmentEntryId, SpecialFolder.Calendar),
        (PropertyTags.IpmContactEntryId, SpecialFolder.Contacts),
        (PropertyTags.IpmJournalEntryId, SpecialFolder.Journal),
        (PropertyTags.IpmNoteEntryId, SpecialFolder.Notes),
        (PropertyTags.IpmTaskEntryId, SpecialFolder.Tasks),
        (PropertyTags.IpmDraftsEntryId, SpecialFolder.Drafts),
    ];

    /// <summary>The roles the store itself names, each with its bit in the mask of the folders that are there.</summary>
    public static readonly (ushort Id, SpecialFolder Kind, int Mask)[] NamedByStore =
    [
        (PropertyTags.IpmWastebasketEntryId, SpecialFolder.DeletedItems, PropertyTags.FolderMaskWastebasket),
        (PropertyTags.IpmOutboxEntryId, SpecialFolder.Outbox, PropertyTags.FolderMaskOutbox),
        (PropertyTags.IpmSentMailEntryId, SpecialFolder.SentItems, PropertyTags.FolderMaskSentmail),
    ];

    /// <summary>The name of the folder made for a role.</summary>
    public static string EnglishName(SpecialFolder kind) => kind switch
    {
        SpecialFolder.Inbox => "Inbox",
        SpecialFolder.Outbox => "Outbox",
        SpecialFolder.SentItems => "Sent Items",
        SpecialFolder.DeletedItems => DeletedItemsName,
        SpecialFolder.Drafts => "Drafts",
        SpecialFolder.Calendar => "Calendar",
        SpecialFolder.Contacts => "Contacts",
        SpecialFolder.Tasks => "Tasks",
        SpecialFolder.Notes => "Notes",
        SpecialFolder.Journal => "Journal",
        _ => throw new ArgumentOutOfRangeException(nameof(kind), kind, "There is no such folder role."),
    };

    /// <summary>The container class of a folder with a role that has none of its own.</summary>
    public static string ContainerClassOf(SpecialFolder kind) => kind switch
    {
        SpecialFolder.Calendar => ContainerClasses.Appointments,
        SpecialFolder.Contacts => ContainerClasses.Contacts,
        SpecialFolder.Tasks => ContainerClasses.Tasks,
        SpecialFolder.Notes => ContainerClasses.Notes,
        SpecialFolder.Journal => ContainerClasses.Journal,
        _ => ContainerClasses.Mail,
    };
}

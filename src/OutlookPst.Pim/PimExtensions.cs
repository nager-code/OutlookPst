using System;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using OutlookPst.Messaging;

namespace OutlookPst.Pim;

/// <summary>
/// Convenience methods for adding vCard/iCalendar items to folders and export sessions.
/// </summary>
public static class PimExtensions
{
    /// <summary>Parses a vCard and adds the contact to this folder.</summary>
    public static MessageItem AddVcard(this FolderItem folder, byte[] vcard) =>
        folder.AddContact(VcardMapper.ToContactItem(vcard));

    /// <summary>Parses an iCalendar VEVENT/VTODO and adds the appointment or task to this folder.</summary>
    /// <exception cref="FormatException">The data holds no task and no event with a start that can be read.</exception>
    public static MessageItem AddIcal(this FolderItem folder, byte[] ics)
    {
        var content = IcalMapper.Parse(ics);
        return content.Task != null ? folder.AddTask(content.Task) : folder.AddAppointment(Appointment(content));
    }

    // An event without a start cannot be stored as an appointment, and making up a start would put it
    // on a day it was never on; so the caller is told, as for a mail that cannot be read.
    private static AppointmentItem Appointment(IcalContent content) =>
        content.Appointment ?? throw new FormatException("The iCalendar data holds no task and no event with a start that can be read.");

    /// <summary>Parses a vCard and queues the contact into the export session. Thread-safe.</summary>
    public static void AddVcard(this PstExportSession session, string folderPath, byte[] vcard)
    {
        if (session == null) throw new ArgumentNullException(nameof(session));
        session.AddContact(folderPath, VcardMapper.ToContactItem(vcard));
    }

    /// <summary>Parses an iCalendar item and queues it into the export session. Thread-safe.</summary>
    /// <exception cref="FormatException">The data holds no task and no event with a start that can be read.</exception>
    public static void AddIcal(this PstExportSession session, string folderPath, byte[] ics)
    {
        if (session == null) throw new ArgumentNullException(nameof(session));
        var content = IcalMapper.Parse(ics);
        if (content.Task != null) session.AddTask(folderPath, content.Task);
        else session.AddAppointment(folderPath, Appointment(content));
    }

    /// <summary>Awaitable counterpart to <see cref="AddVcard(PstExportSession,string,byte[])"/>.</summary>
    public static Task AddVcardAsync(this PstExportSession session, string folderPath, byte[] vcard,
        CancellationToken cancellationToken = default)
    {
        if (session == null) throw new ArgumentNullException(nameof(session));
        return session.AddContactAsync(folderPath, VcardMapper.ToContactItem(vcard), cancellationToken);
    }

    /// <summary>Awaitable counterpart to <see cref="AddIcal(PstExportSession,string,byte[])"/>.</summary>
    /// <exception cref="FormatException">The data holds no task and no event with a start that can be read.</exception>
    public static Task AddIcalAsync(this PstExportSession session, string folderPath, byte[] ics,
        CancellationToken cancellationToken = default)
    {
        if (session == null) throw new ArgumentNullException(nameof(session));
        var content = IcalMapper.Parse(ics);
        return content.Task != null
            ? session.AddTaskAsync(folderPath, content.Task, cancellationToken)
            : session.AddAppointmentAsync(folderPath, Appointment(content), cancellationToken);
    }

    /// <summary>Reads a .vcf file and adds the contact to this folder.</summary>
    public static MessageItem AddVcardFile(this FolderItem folder, string path) =>
        folder.AddVcard(File.ReadAllBytes(path));

    /// <summary>Reads an .ics file and adds the item to this folder.</summary>
    /// <exception cref="FormatException">The file holds no task and no event with a start that can be read.</exception>
    public static MessageItem AddIcalFile(this FolderItem folder, string path) =>
        folder.AddIcal(File.ReadAllBytes(path));
}

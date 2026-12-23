using System;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using OutlookPst.Messaging;

namespace OutlookPst.Eml;

/// <summary>
/// Convenience methods for adding RFC822/MIME messages straight into the store graph.
/// </summary>
public static class EmlExtensions
{
    /// <summary>Parses <paramref name="eml"/> and adds it to this folder. Returns the created message.</summary>
    /// <exception cref="FormatException">The bytes are no message MimeKit can read, as when they hold no headers.</exception>
    public static MessageItem AddEml(this FolderItem folder, byte[] eml,
        DateTime? receivedUtc = null, DateTime? sentUtc = null, PstMessageFlags? flags = null)
    {
        if (folder == null) throw new ArgumentNullException(nameof(folder));
        var message = EmlMapper.ToMessageItem(eml, receivedUtc, sentUtc, flags);
        folder.AddMessage(message);
        return message;
    }

    /// <summary>
    /// Reads an .eml file from disk and adds it to this folder. A message without a Date header and without
    /// Received headers gets the time the file was last written.
    /// </summary>
    /// <exception cref="FormatException">The file is no message MimeKit can read, as when it holds no headers.</exception>
    public static MessageItem AddEmlFile(this FolderItem folder, string path,
        DateTime? receivedUtc = null, DateTime? sentUtc = null, PstMessageFlags? flags = null)
    {
        if (folder == null) throw new ArgumentNullException(nameof(folder));
        if (path == null) throw new ArgumentNullException(nameof(path));
        var message = EmlMapper.ToMessageItem(File.ReadAllBytes(path), receivedUtc, sentUtc, flags, File.GetLastWriteTimeUtc(path));
        folder.AddMessage(message);
        return message;
    }

    /// <summary>
    /// Parses an .eml and queues it into the export session at <paramref name="folderPath"/>.
    /// Thread-safe: parsing happens on the calling thread, the write is serialized by the session.
    /// </summary>
    /// <exception cref="FormatException">The bytes are no message MimeKit can read, as when they hold no headers.</exception>
    public static void AddEml(this PstExportSession session, string folderPath, byte[] eml,
        DateTime? receivedUtc = null, DateTime? sentUtc = null, PstMessageFlags? flags = null)
    {
        if (session == null) throw new ArgumentNullException(nameof(session));
        session.AddMessage(folderPath, EmlMapper.ToMessageItem(eml, receivedUtc, sentUtc, flags));
    }

    /// <summary>
    /// Queues an .eml file into the export session at <paramref name="folderPath"/> without loading
    /// its attachments: the large ones are read from the file when the message is written (see
    /// <see cref="EmlMapper.ToMessageItemFromFile"/>). The file must stay in place, unchanged, until
    /// the session has completed or sealed the part holding the message.
    /// </summary>
    /// <exception cref="FormatException">The file is no message MimeKit can read, as when it holds no headers.</exception>
    public static void AddEmlFile(this PstExportSession session, string folderPath, string path,
        DateTime? receivedUtc = null, DateTime? sentUtc = null, PstMessageFlags? flags = null)
    {
        if (session == null) throw new ArgumentNullException(nameof(session));
        session.AddMessage(folderPath, EmlMapper.ToMessageItemFromFile(path, receivedUtc, sentUtc, flags, EmlMapper.DefaultStreamThreshold));
    }

    /// <summary>
    /// Awaitable counterpart to <see cref="AddEmlFile(PstExportSession,string,string,DateTime?,DateTime?,PstMessageFlags?)"/>:
    /// reads the file on the calling thread, then awaits queue space (backpressure) instead of blocking.
    /// </summary>
    /// <exception cref="FormatException">The file is no message MimeKit can read, as when it holds no headers.</exception>
    public static Task AddEmlFileAsync(this PstExportSession session, string folderPath, string path,
        DateTime? receivedUtc = null, DateTime? sentUtc = null, PstMessageFlags? flags = null,
        CancellationToken cancellationToken = default)
    {
        if (session == null) throw new ArgumentNullException(nameof(session));
        return session.AddMessageAsync(folderPath, EmlMapper.ToMessageItemFromFile(path, receivedUtc, sentUtc, flags, EmlMapper.DefaultStreamThreshold),
            cancellationToken: cancellationToken);
    }

    /// <summary>
    /// Awaitable counterpart to <see cref="AddEml(PstExportSession,string,byte[],DateTime?,DateTime?,PstMessageFlags?)"/>:
    /// parses on the calling thread, then awaits queue space (backpressure) instead of blocking.
    /// </summary>
    /// <exception cref="FormatException">The bytes are no message MimeKit can read, as when they hold no headers.</exception>
    public static Task AddEmlAsync(this PstExportSession session, string folderPath, byte[] eml,
        DateTime? receivedUtc = null, DateTime? sentUtc = null, PstMessageFlags? flags = null,
        CancellationToken cancellationToken = default)
    {
        if (session == null) throw new ArgumentNullException(nameof(session));
        return session.AddMessageAsync(folderPath, EmlMapper.ToMessageItem(eml, receivedUtc, sentUtc, flags),
            cancellationToken: cancellationToken);
    }
}

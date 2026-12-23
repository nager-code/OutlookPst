using System;
using System.IO;
using OutlookPst.Foundation;
using OutlookPst.Messaging;
using OutlookPst.Ndb;

namespace OutlookPst;

/// <summary>
/// Entry points for writing a PST: compose a folder tree in memory and write it in one call
/// (<see cref="Write"/>), or open a streaming session and add items as they arrive
/// (<see cref="Create"/> / <see cref="CreateSplit"/>).
///
/// <para>These are thin, discoverable shortcuts over <see cref="PstExportSession"/>; reach for it directly when you
/// need the full set of knobs.</para>
/// </summary>
public static class Pst
{
    /// <summary>
    /// Builds a complete PST from an in-memory folder tree in one call. Compose the store inside
    /// <paramref name="compose"/> — add subfolders and messages under the supplied "Top of Personal
    /// Folders" node — then this writes the file at <paramref name="path"/>.
    /// Best for small/medium exports where holding the tree in memory is fine; for large or streamed
    /// exports use <see cref="Create"/>.
    /// </summary>
    /// <remarks>
    /// The file is written beside <paramref name="path"/> and takes its place only once it is whole: when writing
    /// fails, no half-written file is left, and a file that was at the path before stays as it was. A folder of the
    /// tree goes where a folder path to it would lead, so a "Deleted Items" at the top is the store's own.
    /// </remarks>
    /// <example>
    /// <code>
    /// Pst.Write("out.pst", top =>
    /// {
    ///     var inbox = top.AddFolder("Inbox");
    ///     inbox.AddMessage(new MessageItem { Subject = "Hello", Body = "Hi there" });
    /// });
    /// </code>
    /// </example>
    /// <exception cref="ArgumentNullException"><paramref name="path"/> or <paramref name="compose"/> is null.</exception>
    /// <exception cref="NotSupportedException">
    /// An item needs more than one node of the format can address: more than 173,400 subnodes (its attachments,
    /// recipients and large values together), or values whose heap needs more than 65,536 pages. Nothing is written
    /// to <paramref name="path"/>. <see cref="Create"/> lists such an item among the failures and goes on.
    /// </exception>
    /// <exception cref="IOException">The file cannot be written.</exception>
    public static void Write(string path, Action<FolderItem> compose, string storeDisplayName = "Personal Folders")
    {
        ArgumentNullException.ThrowIfNull(path);
        ArgumentNullException.ThrowIfNull(compose);

        var top = new FolderItem { Name = StoreWriter.TopName };
        compose(top);

        string target = Path.GetFullPath(path);
        string temporary = target + "." + Guid.NewGuid().ToString("N") + ".tmp";
        try
        {
            using (var file = new FileStream(temporary, FileMode.CreateNew, FileAccess.ReadWrite))
            using (var output = new PstOutputStream(file))
            {
                using var store = StoreWriter.Create(output, new StoreSettings { DisplayName = storeDisplayName });
                store.AddContents(store.Folders.Top, top);
                store.Complete();
                output.FlushToDisk(); // on the disk before it takes the place of the file there
            }
            File.Move(temporary, target, overwrite: true);
        }
        catch
        {
            try
            {
                File.Delete(temporary);
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                // What stopped the write is what the caller has to hear about.
            }
            throw;
        }
    }

    /// <summary>Opens a streaming export writing a single PST at <paramref name="path"/> (shortcut for
    /// <see cref="PstExportSession.Create(string, PstExportOptions)"/>).</summary>
    public static PstExportSession Create(string path, PstExportOptions? options = null) => PstExportSession.Create(path, options);

    /// <summary>Opens a streaming export that rolls over to a new PST file once the current one reaches
    /// <paramref name="maxBytesPerFile"/> (shortcut for <see cref="PstExportSession.CreateSplit"/>).</summary>
    public static PstExportSession CreateSplit(string path, long maxBytesPerFile, PstExportOptions? options = null) =>
        PstExportSession.CreateSplit(path, maxBytesPerFile, options);
}

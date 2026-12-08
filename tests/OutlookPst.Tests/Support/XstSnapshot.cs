using System.Reflection;
using XstReader;

namespace OutlookPst.Tests.Support;

/// <summary>An attachment as an independent reader (XstReader) sees it.</summary>
internal sealed record AttachmentSnapshot(string? FileName, byte[] Content, MessageSnapshot? Embedded);

/// <summary>A message as an independent reader (XstReader) sees it.</summary>
internal sealed record MessageSnapshot(
    string? Subject,
    string? From,
    string? To,
    string? Cc,
    bool IsRead,
    string? Body,
    IReadOnlyList<AttachmentSnapshot> Attachments);

/// <summary>
/// The whole content of a PST, read with XstReader: an implementation that shares no code with OutlookPst, so a file
/// it reads as expected was not only understood by the code that wrote it.
/// </summary>
internal sealed class XstSnapshot
{
    private XstSnapshot(Dictionary<string, List<MessageSnapshot>> folders) => Folders = folders;

    /// <summary>The messages of every folder by its path below the root, e.g. "Inbox/Projects".</summary>
    public IReadOnlyDictionary<string, List<MessageSnapshot>> Folders { get; }

    public IReadOnlyList<MessageSnapshot> In(string path)
    {
        Assert.True(Folders.TryGetValue(path, out var messages), $"No folder {path} in: {string.Join(", ", Folders.Keys)}");
        return messages!;
    }

    public IReadOnlyList<string?> SubjectsIn(string path) => In(path).Select(m => m.Subject).Order().ToList();

    public static XstSnapshot Read(string path)
    {
        var file = new XstFile(path);
        try
        {
            var folders = new Dictionary<string, List<MessageSnapshot>>(StringComparer.Ordinal);
            void Walk(XstFolder folder, string prefix)
            {
                foreach (var child in folder.Folders)
                {
                    var childPath = prefix.Length == 0 ? child.DisplayName : prefix + "/" + child.DisplayName;
                    folders[childPath] = child.GetMessages().Select(Snapshot).ToList();
                    Walk(child, childPath);
                }
            }
            Walk(TopOfStore(file.RootFolder), string.Empty);
            return new XstSnapshot(folders);
        }
        finally
        {
            Release(file);
        }
    }

    /// <summary>The folder Outlook shows as the top of the store, below the root of the hierarchy.</summary>
    private static XstFolder TopOfStore(XstFolder root) =>
        root.Folders.FirstOrDefault(f => f.DisplayName == "Top of Personal Folders") ?? root;

    private static MessageSnapshot Snapshot(XstMessage message) => new(
        message.Subject,
        message.From,
        message.To,
        message.Cc,
        message.IsRead,
        message.Body?.Text,
        message.Attachments.Select(a =>
        {
            if (a.IsEmail) return new AttachmentSnapshot(a.DisplayName, [], Snapshot(a.AttachedEmailMessage));
            using var content = new MemoryStream();
            a.SaveToStream(content);
            return new AttachmentSnapshot(a.LongFileName ?? a.FileName, content.ToArray(), null);
        }).ToList());

    /// <summary>XstFile keeps its file open until it is collected; Windows would not let the test delete it.</summary>
    private static void Release(XstFile file)
    {
        var clearStream = typeof(XstFile).GetMethod("ClearStream", BindingFlags.Instance | BindingFlags.NonPublic, Type.EmptyTypes);
        if (clearStream != null) clearStream.Invoke(file, null);
        else if (typeof(XstFile).GetField("_ReadStream", BindingFlags.Instance | BindingFlags.NonPublic)?.GetValue(file) is Stream stream) stream.Dispose();
    }
}

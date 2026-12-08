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
/// The recipients of a message and its body in one format, as an independent reader (XstReader) sees them. Each
/// recipient is "type|name|address", cleaned like the strings of <see cref="MessageSnapshot"/>.
/// </summary>
internal sealed record MessageDetails(IReadOnlyList<string> Recipients, string? BodyFormat, string? Body)
{
    public static string Recipient(int type, string? name, string? address) =>
        $"{type}|{ReaderSnapshot.Sanitize(name ?? string.Empty)}|{ReaderSnapshot.Sanitize(address ?? string.Empty)}";

    public override string ToString() =>
        $"[{string.Join("; ", Recipients)}] {BodyFormat}: {(Body is { Length: > 200 } ? Body[..200] + "…" : Body)}";
}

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

    /// <summary>
    /// The recipients and the body of every message below the top of the store, by folder path, in the order of
    /// <see cref="Read"/>; the body in the format XstReader picks for it. Recipients XstReader
    /// makes up from the properties of the message (the sender, for one) are left out.
    /// </summary>
    public static Dictionary<string, List<MessageDetails>> Details(string path)
    {
        var file = new XstFile(path);
        try
        {
            var folders = new Dictionary<string, List<MessageDetails>>(StringComparer.Ordinal);
            void Walk(XstFolder folder, string prefix)
            {
                foreach (var child in folder.Folders)
                {
                    var childPath = prefix.Length == 0 ? child.DisplayName : prefix + "/" + child.DisplayName;
                    folders[childPath] = child.GetMessages().Select(m => new MessageDetails(
                        m.Recipients.Items.Where(r => !r.IsGeneratedFromMessageProperties)
                            .Select(r => MessageDetails.Recipient((int)r.RecipientType, r.DisplayName, r.Address)).ToList(),
                        m.Body?.Format.ToString(),
                        m.Body?.Text)).ToList();
                    Walk(child, childPath);
                }
            }
            Walk(TopOfStore(file.RootFolder), string.Empty);
            return folders;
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

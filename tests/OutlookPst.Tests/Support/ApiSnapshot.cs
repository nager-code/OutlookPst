using OutlookPst.Messaging;

namespace OutlookPst.Tests.Support;

/// <summary>
/// The view of <see cref="XstSnapshot"/>, made with OutlookPst's messaging API (<see cref="PstStore"/>,
/// <see cref="PstFolder"/>, <see cref="PstMessage"/>) instead of property and table contexts, by the rules XstReader
/// follows: messages and attachments in the order of their IDs, attachments only of messages that say they have some,
/// strings cleaned of control characters.
/// </summary>
internal static class ApiSnapshot
{
    /// <summary>The messages of every folder below the top of the store, by path; bodies only of plain-text mails.</summary>
    public static Dictionary<string, List<MessageSnapshot>> Read(PstFile pst)
    {
        var folders = new Dictionary<string, List<MessageSnapshot>>(StringComparer.Ordinal);
        void Walk(PstFolder folder, string prefix, int depth)
        {
            if (depth > 300) return;
            foreach (var child in Listed(folder))
            {
                string path = prefix.Length == 0 ? child.Name : prefix + "/" + child.Name;
                folders[path] = child.EnumerateMessages().OrderBy(s => s.Nid.Value).Select(s => Message(s.Open(), 0)).ToList();
                Walk(child, path, depth + 1);
            }
        }
        Walk(Top(pst.Store), string.Empty, 0);
        return folders;
    }

    /// <summary>
    /// The recipients and the body of every message below the top of the store, by folder path, in the order of
    /// <see cref="Read"/>; the body in the format <paramref name="formatOf"/> names for the message at that place.
    /// </summary>
    public static Dictionary<string, List<MessageDetails>> Details(PstFile pst, Func<string, int, string?> formatOf)
    {
        var folders = new Dictionary<string, List<MessageDetails>>(StringComparer.Ordinal);
        void Walk(PstFolder folder, string prefix)
        {
            foreach (var child in Listed(folder))
            {
                string path = prefix.Length == 0 ? child.Name : prefix + "/" + child.Name;
                folders[path] = child.EnumerateMessages().OrderBy(s => s.Nid.Value)
                    .Select((s, i) => Details(s.Open(), formatOf(path, i)))
                    .ToList();
                Walk(child, path);
            }
        }
        Walk(Top(pst.Store), string.Empty);
        return folders;
    }

    /// <summary>The subfolders XstReader lists: not search folders.</summary>
    private static IEnumerable<PstFolder> Listed(PstFolder folder) => folder.GetFolders().Where(f => !f.IsSearchFolder);

    /// <summary>Where <see cref="XstSnapshot"/> starts: the folder "Top of Personal Folders" below the root, else the root.</summary>
    private static PstFolder Top(PstStore store) =>
        store.RootFolder.GetFolders().FirstOrDefault(f => f.Name == "Top of Personal Folders") ?? store.RootFolder;

    private static MessageDetails Details(PstMessage message, string? format) => new(
        message.GetRecipients().Select(r => MessageDetails.Recipient((int)r.Type, r.DisplayName, r.SmtpAddress ?? r.EmailAddress)).ToList(),
        format,
        format switch
        {
            "Rtf" => message.GetBodyRtf(),
            "Html" => message.GetBodyHtml(),
            "PlainText" => message.GetBodyText(),
            _ => null,
        });

    private static MessageSnapshot Message(PstMessage message, int depth)
    {
        var attachments = new List<AttachmentSnapshot>();
        if (message.HasAttachments)
        {
            foreach (var attachment in message.GetAttachments().OrderBy(a => a.Nid.Value))
            {
                if (attachment.IsMessage)
                {
                    var name = Clean(attachment.DisplayName) ?? Clean(attachment.FileName);
                    attachments.Add(new AttachmentSnapshot(name, [], depth < 8 ? Message(attachment.OpenMessage(), depth + 1) : null));
                }
                else
                {
                    // XstReader saves only binary data; an OLE object (stored as an object) has none for it.
                    byte[] content = attachment.Properties.TryGetValue(0x3701, out var data) && data.Type == Ltp.PropertyType.Binary
                        ? attachment.GetContent()
                        : [];
                    attachments.Add(new AttachmentSnapshot(Clean(attachment.FileName), content, null));
                }
            }
        }

        bool plain = !message.Properties.Contains(0x1013) && !message.Properties.Contains(0x1009);
        var body = plain ? message.GetBodyText() : null;
        return new MessageSnapshot(
            Clean(message.Subject),
            // XstReader shows a name that is there but empty as empty; the API reports it as no name.
            Clean(message.Sender?.DisplayName) ?? (message.Properties.Contains(PropertyTags.SenderName) ? string.Empty : null),
            Clean(message.DisplayTo),
            Clean(message.DisplayCc),
            message.IsRead,
            string.IsNullOrEmpty(body) ? null : body,
            attachments);
    }

    private static string? Clean(string? value) => value == null ? null : ReaderSnapshot.Sanitize(value);
}

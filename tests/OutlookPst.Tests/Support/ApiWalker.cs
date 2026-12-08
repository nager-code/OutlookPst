using OutlookPst.Messaging;

namespace OutlookPst.Tests.Support;

/// <summary>
/// Reads everything the messaging API offers, folder by folder and message by message. Damage the API reports
/// (<see cref="PstWalker.IsReportedDamage"/>) ends only the object it was found in; the walk goes on with the next, as an
/// application that shows a damaged file would. Any other exception ends the walk.
/// </summary>
internal static class ApiWalker
{
    /// <summary>Walks the store; returns how many objects were read and how many reported damage.</summary>
    public static (int Read, int Damaged) Walk(PstFile pst)
    {
        int read = 0, damaged = 0;
        void Try(Action action)
        {
            try
            {
                action();
                read++;
            }
            catch (Exception ex) when (PstWalker.IsReportedDamage(ex))
            {
                damaged++;
            }
        }

        PstStore? store = null;
        Try(() => store = pst.Store);
        if (store == null) return (read, damaged);
        Try(() =>
        {
            _ = store.DisplayName;
            _ = store.IpmSubtree?.Name;
            foreach (var kind in Enum.GetValues<SpecialFolder>())
                _ = store.GetSpecialFolder(kind)?.Name;
        });

        var seen = new HashSet<uint>();
        void Folder(PstFolder folder, int depth)
        {
            // A damaged hierarchy can name a folder below itself.
            if (depth > 300 || !seen.Add(folder.Nid.Value)) return;
            Try(() =>
            {
                _ = (folder.Name, folder.ContainerClass, folder.ContentCount, folder.UnreadCount, folder.HasSubfolders);
                _ = (folder.IsHidden, folder.SpecialFolder, folder.Parent?.Nid);
            });
            Try(() =>
            {
                foreach (var summary in folder.EnumerateMessages())
                    Try(() => Message(summary));
            });
            Try(() =>
            {
                foreach (var summary in folder.EnumerateAssociatedMessages())
                    Try(() => Message(summary));
            });
            IReadOnlyList<PstFolder> children = [];
            Try(() => children = folder.GetFolders());
            foreach (var child in children)
                Folder(child, depth + 1);
        }

        void Message(PstMessageSummary summary)
        {
            _ = (summary.MessageClass, summary.Subject, summary.SenderName, summary.DisplayTo, summary.DisplayCc);
            _ = (summary.SentTime, summary.ReceivedTime, summary.LastModificationTime, summary.Size, summary.Flags);
            _ = (summary.IsRead, summary.HasAttachments, summary.Importance, summary.Sensitivity, summary.ConversationTopic);
            Content(summary.Open(), 0);
        }

        void Content(PstMessage message, int depth)
        {
            Try(() =>
            {
                _ = (message.MessageClass, message.Subject, message.SubjectPrefix, message.NormalizedSubject);
                _ = (message.From?.SmtpAddress, message.Sender?.SmtpAddress, message.DisplayTo, message.DisplayCc, message.DisplayBcc);
                _ = (message.SentTime, message.ReceivedTime, message.CreationTime, message.LastModificationTime, message.Size);
                _ = (message.Flags, message.IsRead, message.IsDraft, message.HasAttachments, message.Importance, message.Sensitivity);
                _ = (message.FollowUpFlag, message.InternetMessageId, message.InReplyTo, message.References, message.TransportHeaders);
                _ = (message.ConversationTopic, message.ConversationIndex, message.Categories, message.BodyFormat);
            });
            Try(() => message.GetBodyText());
            Try(() => message.GetBodyHtml());
            Try(() => message.GetBodyRtf());
            Try(() => message.GetReplyTo());
            Try(() =>
            {
                foreach (var recipient in message.GetRecipients())
                    _ = (recipient.Type, recipient.DisplayName, recipient.SmtpAddress, recipient.ToString());
            });
            IReadOnlyList<PstAttachment> attachments = [];
            Try(() => attachments = message.GetAttachments());
            foreach (var attachment in attachments)
            {
                Try(() =>
                {
                    _ = (attachment.Method, attachment.FileName, attachment.DisplayName, attachment.MimeType, attachment.ContentId);
                    _ = (attachment.IsRenderedInBody, attachment.IsHidden, attachment.IsContactPhoto, attachment.Size);
                    if (attachment.IsMessage)
                    {
                        if (depth < 8) Content(attachment.OpenMessage(), depth + 1);
                        return;
                    }
                    _ = attachment.ContentLength;
                    using var stream = attachment.OpenRead();
                    stream.CopyTo(Stream.Null);
                });
            }
        }

        Folder(store.RootFolder, 0);
        return (read, damaged);
    }
}

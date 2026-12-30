using System;
using System.Linq;
using OutlookPst.Foundation;
using OutlookPst.Ltp;
using OutlookPst.Messaging;
using OutlookPst.Ndb;

namespace OutlookPst.Inspection;

/// <summary>Reads messages with their attachments: times that cannot be, and what Outlook acts on by itself.</summary>
internal sealed class MessageStage(InspectionContext context, PstReportContent content, ushort reminderFile) : InspectionStage(context)
{
    private const ushort AttachPathname = 0x3708;           // PidTagAttachPathname
    private const ushort AttachLongPathname = 0x370D;       // PidTagAttachLongPathname

    private readonly PstReportContent _content = content;
    private readonly ushort _reminderFile = reminderFile; // the ID of PidLidReminderFileParameter in the file; 0 when it has none
    private readonly DateTime _now = DateTime.UtcNow;

    /// <summary>Reads a message; <paramref name="where"/> names its folder.</summary>
    public void Read(NodeEntry node, string where)
    {
        Node messageNode;
        try
        {
            messageNode = Reader.OpenNode(node);
            var pc = PropertyContext.Read(messageNode);
            _content.MessagesRead++;
            var created = ValueReader.Time(Find(pc, PropertyTags.CreationTime));
            var modified = ValueReader.Time(Find(pc, PropertyTags.LastModificationTime));
            var delivered = ValueReader.Time(Find(pc, PropertyTags.MessageDeliveryTime));
            var submitted = ValueReader.Time(Find(pc, PropertyTags.ClientSubmitTime));
            if (modified is { } m && m.Year > 1601 && (_content.LastModification == null || m > _content.LastModification))
                _content.LastModification = m;

            if (created is { } c && modified is { } changed && c.Year > 1601 && changed.Year > 1601 && changed < c.AddMinutes(-1))
                Add("message-times", PstFindingSeverity.Notice, PstFindingArea.Content,
                    $"Message 0x{node.Nid.Value:X} in {where} was last changed at {changed:u}, before it was created at {c:u}.");

            DateTime limit = _now.AddDays(1);
            foreach (var time in new[] { created, modified, delivered, submitted })
            {
                if (time is not { } t || t <= limit) continue;
                Add("message-in-future", PstFindingSeverity.Notice, PstFindingArea.Content,
                    $"Message 0x{node.Nid.Value:X} in {where} carries the time {t:u}, which has not come yet.");
                break;
            }

            // CVE-2023-23397: the sound of a reminder, which Outlook plays when it is due.
            if (_reminderFile != 0 && ReportText.NameOf(Find(pc, _reminderFile), Reader.Options.AnsiEncoding) is { Length: > 0 } sound && IsRemote(sound))
                Add("reminder-sound-remote", PstFindingSeverity.Warning, PstFindingArea.Content,
                    $"Message 0x{node.Nid.Value:X} in {where} plays the sound of its reminder from '{sound}'.");
        }
        catch (Exception ex) when (IsDamage(ex))
        {
            _content.MessagesUnreadable++;
            Add("message-unreadable", PstFindingSeverity.Error, PstFindingArea.Content,
                $"Message 0x{node.Nid.Value:X} in {where} cannot be read: {ex.Message}");
            return;
        }

        ReadAttachments(node, messageNode, where);
    }

    // The attachments of a message, for names that mislead and for files they only refer to. Only those of the message
    // itself: the attachments of a message attached to it are not looked at.
    private void ReadAttachments(NodeEntry node, Node messageNode, string where)
    {
        var encoding = Reader.Options.AnsiEncoding;
        try
        {
            if (!messageNode.TryGetSubnode(Nid.AttachmentTable, out var tableNode)) return;
            foreach (var row in TableContext.Read(tableNode).Rows)
            {
                var nid = new Nid(row.RowId);
                if (!messageNode.TryGetSubnode(nid, out var attachmentNode))
                {
                    Add("attachment-unreadable", PstFindingSeverity.Error, PstFindingArea.Content,
                        $"Message 0x{node.Nid.Value:X} in {where} lists attachment 0x{nid.Value:X}, which it does not have.");
                    continue;
                }

                var pc = PropertyContext.Read(attachmentNode);
                string attachment = $"Attachment 0x{nid.Value:X} of message 0x{node.Nid.Value:X} in {where}";
                int method = ValueReader.Int32(Find(pc, PropertyTags.AttachMethod)) ?? 0;
                string fileName = ReportText.NameOf(Find(pc, PropertyTags.AttachLongFilename), encoding);
                if (fileName.Length == 0) fileName = ReportText.NameOf(Find(pc, PropertyTags.AttachFilename), encoding);
                string displayName = ReportText.NameOf(Find(pc, PropertyTags.DisplayName), encoding);
                // The name of an attached message is its subject, in which a slash is no path.
                if (AttachmentNames.IsSuspicious(fileName) || displayName.Any(AttachmentNames.IsHidden))
                    Add("attachment-name", PstFindingSeverity.Warning, PstFindingArea.Content,
                        $"{attachment} is named '{(AttachmentNames.IsSuspicious(fileName) ? fileName : displayName)}'.");

                // By reference (2), by reference to be resolved (3), by reference only (4): a path in place of the
                // _content. By web reference (7) is how Outlook attaches a link to a file in the cloud, by its URL.
                string path = ReportText.NameOf(Find(pc, AttachLongPathname), encoding);
                if (path.Length == 0) path = ReportText.NameOf(Find(pc, AttachPathname), encoding);
                if (path.Length > 0 && (method is 2 or 3 or 4 || (method == 7 && !IsWeb(path))))
                    Add("attachment-by-reference", PstFindingSeverity.Warning, PstFindingArea.Content,
                        $"{attachment} refers to the file '{path}'{(IsRemote(path) ? ", on another machine" : "")}.");
            }
        }
        catch (Exception ex) when (IsDamage(ex))
        {
            Add("attachment-unreadable", PstFindingSeverity.Error, PstFindingArea.Content,
                $"The attachments of message 0x{node.Nid.Value:X} in {where} cannot be read: {ex.Message}");
        }
    }

    // A path to a file on another machine: a UNC path (\\server\share, with either slash) or a URL, which Windows
    // follows without asking, and to which it may send the credentials of the user.
    private static bool IsRemote(string path)
    {
        var text = path.AsSpan().TrimStart();
        if (text.Length >= 2 && text[0] is '\\' or '/' && text[1] is '\\' or '/') return true;
        return text.StartsWith("file:", StringComparison.OrdinalIgnoreCase) || text.Contains("://", StringComparison.Ordinal);
    }

    private static bool IsWeb(string path)
    {
        var text = path.AsSpan().TrimStart();
        return text.StartsWith("https://", StringComparison.OrdinalIgnoreCase) || text.StartsWith("http://", StringComparison.OrdinalIgnoreCase);
    }

    private static PropertyValue? Find(PropertyContext pc, ushort id) => pc.TryGetValue(id, out var value) ? value : null;
}

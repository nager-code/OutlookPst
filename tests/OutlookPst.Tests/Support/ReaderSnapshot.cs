using OutlookPst.Foundation;
using OutlookPst.Ltp;
using OutlookPst.Ndb;

namespace OutlookPst.Tests.Support;

/// <summary>
/// The same view of a file as <see cref="XstSnapshot"/>, made with OutlookPst's reader from property and table
/// contexts, so that the two readers can be compared message by message. Strings are cleaned of control characters
/// the way XstReader does it.
/// </summary>
internal static class ReaderSnapshot
{
    private const ushort DisplayName = 0x3001;
    private const ushort Subject = 0x0037;
    private const ushort SenderName = 0x0C1A;
    private const ushort DisplayTo = 0x0E04;
    private const ushort DisplayCc = 0x0E03;
    private const ushort MessageFlags = 0x0E07;
    private const ushort Body = 0x1000;
    private const ushort BodyHtml = 0x1013;
    private const ushort RtfCompressed = 0x1009;
    private const ushort AttachDataObject = 0x3701;
    private const ushort AttachFilename = 0x3704;
    private const ushort AttachLongFilename = 0x3707;
    private const ushort AttachMethod = 0x3705;
    private const int EmbeddedMessage = 5;
    private const int HasAttachments = 0x10;

    /// <summary>The messages of every folder below the top of the store, by path; bodies only of plain-text mails.</summary>
    public static Dictionary<string, List<MessageSnapshot>> Read(PstFile pst)
    {
        var folders = new Dictionary<string, List<MessageSnapshot>>(StringComparer.Ordinal);
        var root = Nid.RootFolder;
        var top = Children(pst, root).FirstOrDefault(c => Name(pst, c) == "Top of Personal Folders");
        Walk(pst, top.Value != 0 ? top : root, string.Empty, folders, 0);
        return folders;
    }

    private static void Walk(PstFile pst, Nid folder, string prefix, Dictionary<string, List<MessageSnapshot>> into, int depth)
    {
        if (depth > 300)
            return;
        foreach (var child in Children(pst, folder))
        {
            string path = prefix.Length == 0 ? Name(pst, child) : prefix + "/" + Name(pst, child);
            var messages = new List<MessageSnapshot>();
            if (pst.Nodes.TryGetNode(new Nid(NidType.ContentsTable, child.Index), out var contents))
            {
                // XstReader lists the rows in the order of the row index: by row ID, not by their place in the table.
                foreach (var row in TableContext.Read(contents).Rows.OrderBy(r => r.RowId))
                    messages.Add(Message(NodeOf(pst, row.RowId), 0));
            }
            into[path] = messages;
            Walk(pst, child, path, into, depth + 1);
        }
    }

    private static List<Nid> Children(PstFile pst, Nid folder)
    {
        var result = new List<Nid>();
        if (pst.Nodes.TryGetNode(new Nid(NidType.HierarchyTable, folder.Index), out var hierarchy))
            result.AddRange(TableContext.Read(hierarchy).Rows.Select(r => new Nid(r.RowId)));
        return result;
    }

    private static string Name(PstFile pst, Nid folder) => Text(PropertyContext.Read(NodeOf(pst, folder.Value)), DisplayName) ?? string.Empty;

    // A row of a table names a node the file must have; GetNode would report a missing one as a missing key.
    private static Node NodeOf(PstFile pst, uint nid) =>
        pst.Nodes.TryGetNode(new Nid(nid), out var node)
            ? node
            : throw new PstFormatException($"The file is damaged: a table names node {nid:X}, which the file does not have.");

    private static MessageSnapshot Message(Node node, int depth)
    {
        var pc = PropertyContext.Read(node);
        int flags = pc.TryGetValue(MessageFlags, out var f) && f.Type == PropertyType.Integer32 ? f.GetInt32() : 1;
        bool plain = !pc.Contains(BodyHtml) && !pc.Contains(RtfCompressed);

        var attachments = new List<AttachmentSnapshot>();
        // XstReader looks for attachments only when the message says it has some.
        if ((flags & HasAttachments) != 0 && node.TryGetSubnode(new Nid(0x671), out var table))
        {
            foreach (var row in TableContext.Read(table).Rows.OrderBy(r => r.RowId))
            {
                var attachment = PropertyContext.Read(node.TryGetSubnode(new Nid(row.RowId), out var sub)
                    ? sub
                    : throw new PstFormatException($"The file is damaged: the attachment table of {node} names subnode {row.RowId:X}, which it does not have."));
                int method = attachment.TryGetValue(AttachMethod, out var m) && m.Type == PropertyType.Integer32 ? m.GetInt32() : 1;
                if (method == EmbeddedMessage && attachment.TryGetValue(AttachDataObject, out var obj) && obj.Type == PropertyType.Object)
                {
                    string? name = Text(attachment, DisplayName) ?? Text(attachment, AttachLongFilename) ?? Text(attachment, AttachFilename);
                    attachments.Add(new AttachmentSnapshot(name, [],
                        depth < 8 ? Message(obj.GetObjectNode(), depth + 1) : null));
                }
                else
                {
                    byte[] content = attachment.TryGetValue(AttachDataObject, out var data) && data.Type == PropertyType.Binary
                        ? data.GetBinary()
                        : [];
                    attachments.Add(new AttachmentSnapshot(Text(attachment, AttachLongFilename) ?? Text(attachment, AttachFilename), content, null));
                }
            }
        }

        return new MessageSnapshot(
            Text(pc, Subject),
            Text(pc, SenderName),
            Text(pc, DisplayTo),
            Text(pc, DisplayCc),
            (flags & 1) != 0,
            plain && pc.TryGetValue(Body, out var body) && body.Type is PropertyType.String or PropertyType.String8 && body.Length > 0 ? body.GetString() : null,
            attachments);
    }

    private static string? Text(PropertyContext pc, ushort id) =>
        pc.TryGetValue(id, out var value) && value.Type is PropertyType.String or PropertyType.String8
            ? Sanitize(value.GetString())
            : null;

    /// <summary>What XstReader does to strings it shows: control characters removed, white space trimmed.</summary>
    public static string Sanitize(string value) => new string(value.Where(c => !char.IsControl(c)).ToArray()).Trim();
}

using System;
using System.Collections.Generic;
using System.Linq;
using OutlookPst.Foundation;
using OutlookPst.Ltp;
using OutlookPst.Ndb;

namespace OutlookPst.Messaging;

/// <summary>
/// How much of a file the parts of a store take, at most. An export rolls into a new part before an item, with all that
/// completing the store writes after it, would no longer fit.
/// </summary>
internal static class StoreSize
{
    /// <summary>
    /// At most what the store's own nodes take: its property context, the search and receive folder tables, the
    /// nodes of the search root and the finder.
    /// </summary>
    public const long OfStore = 128 * 1024;

    // At most what a row of a message in a contents table of a copied folder takes, whose values are not known
    // before the table is written. Outlook keeps long values of a row (the names of many recipients) in subnodes.
    private const long CopiedRowBytes = 2048;

    /// <summary>
    /// At most what the property context of a folder, its three tables and its row in the hierarchy table of its parent
    /// take, apart from the rows of its contents table (a new folder takes about 1.3 KB).
    /// </summary>
    public static long OfFolder(string name) => 4096 + 4L * name.Length;

    /// <summary>
    /// At most what writing the nodes of a copied folder again takes: what they take in the source, with the blocks
    /// their data and subnodes lie in, and a quarter more for a table built anew, which may be less compact. A
    /// folder whose nodes cannot be measured counts as many rows of <see cref="CopiedRowBytes"/> as it has messages.
    /// </summary>
    public static long OfCopiedFolder(NdbReader source, FolderState folder)
    {
        var copied = folder.Source!;
        long bytes = 0, blocks = 0;
        try
        {
            foreach (var node in copied.Nodes.Values)
            {
                var data = source.ReadData(node.DataBid);
                bytes += data.Length;
                blocks += data.BlockCount + 1;
                foreach (var subnode in source.ReadSubnodeMap(node.SubnodeBid).Values)
                {
                    var subnodeData = source.ReadData(subnode.BidData);
                    bytes += subnodeData.Length;
                    blocks += subnodeData.BlockCount + 1;
                }
            }
        }
        catch (PstFormatException)
        {
            bytes = (long)copied.MessageCount * CopiedRowBytes;
            blocks = 0;
        }
        return OfFolder(folder.Name) + bytes + bytes / 4
            + blocks * (PstConstants.BlockTrailerSize + PstConstants.BlockAlignment);
    }

    // At most what a row adds to the contents table of its folder: its cells, its record in the row index, and
    // each value of variable length in the heap, with half as much again for the room a heap page may leave unused
    // (two values of a little more than a third of a page fill no more than two thirds of it), or, when it is too
    // long for the heap, in a block and a subnode of its own.
    public static long OfRow(in ContentsRow row) =>
        FolderTables.ContentsRowBytes + 8 + Variable(16) // the conversation ID
        + Variable(row.MessageClass) + Variable(row.Subject) + Variable(row.Sender) + Variable(row.DisplayTo)
        + Variable(row.DisplayCc) + Variable(row.ConversationTopic) + Variable(row.ConversationIndex?.Length ?? 0);

    private static long Variable(string? text) => Variable(2L * (text?.Length ?? 0));

    private static long Variable(long bytes) => bytes <= HeapOnNodeBuilder.MaxItemSize
        ? (bytes + 2) * 3 / 2
        : bytes + (bytes / PstConstants.MaxBlockDataSize + 2) * (PstConstants.BlockTrailerSize + PstConstants.BlockAlignment) + 64;

    /// <summary>
    /// At most about how many bytes writing <paramref name="m"/> adds to a new file: its attachments, with the
    /// messages attached to it, its texts and its properties, and the blocks they take. An export rolls into a new
    /// part before an item that would not fit. Never fails: what <see cref="StoreWriter.AddMessage"/> refuses (an item nested
    /// too deeply, a list holding null) is counted as far as it can be, and refused there.
    /// </summary>
    public static long OfItem(MessageItem m)
    {
        ArgumentNullException.ThrowIfNull(m);
        long bytes = 0;
        // Iterative, and no deeper than AddMessage allows, as an item may attach itself.
        var pending = new Stack<(MessageItem Item, int Depth)>();
        pending.Push((m, 0));
        while (pending.Count > 0)
        {
            var (item, depth) = pending.Pop();
            // The property context, the tables of recipients and attachments, and what is not counted below.
            bytes += 8 * 1024 + (item.ConversationIndex?.Length ?? 0) + 2 * (
                Length(item.MessageClass) + Length(item.Subject) + Length(item.Body) + Length(item.BodyHtml)
                + Length(item.DisplayTo) + Length(item.DisplayCc) + Length(item.DisplayBcc) + Length(item.SenderName)
                + Length(item.SenderEmail) + Length(item.ConversationTopic) + Length(item.InReplyTo)
                + Length(item.References) + Length(item.TransportHeaders) + Length(item.InternetMessageId));
            foreach (string category in item.Categories) bytes += 16 + 2 * Length(category);
            foreach (var recipient in item.Recipients.Concat(item.ReplyTo))
                bytes += 512 + 4 * (Length(recipient?.DisplayName) + Length(recipient?.EmailAddress));
            foreach (var property in item.Properties) bytes += 16 + (property?.ValueLength ?? 0);
            foreach (var named in item.NamedProperties) bytes += 16 + (named?.Data.Length ?? 0);
            foreach (var attachment in item.Attachments)
            {
                if (attachment == null) continue;
                bytes += 1024 + 2 * (Length(attachment.FileName) + Length(attachment.MimeType) + Length(attachment.ContentId));
                if (attachment.EmbeddedMessage != null)
                {
                    if (depth < PstConstants.MaxAttachedMessageDepth) pending.Push((attachment.EmbeddedMessage, depth + 1));
                }
                else
                {
                    bytes += attachment.OpenContent != null ? Math.Max(0, attachment.ContentLength) : attachment.Content?.Length ?? 0;
                }
            }
        }
        // Block trailers and alignment, the blocks that list the blocks of a long value, the pages of the
        // allocation maps, and the end of a region a block does not fit in.
        return bytes + bytes / 16;
    }

    private static long Length(string? text) => text?.Length ?? 0;
}

using System.Globalization;
using System.Security.Cryptography;
using OutlookPst.Foundation;
using OutlookPst.Ltp;
using OutlookPst.Ndb;

namespace OutlookPst.Tests.Support;

/// <summary>
/// Reads everything of a file the reader knows how to read: every node of the node B-tree, as a property context or
/// a table context by its type, and every recipient table, attachment table, attachment and attached message below
/// a message. Returns one line per value, so that two files can be compared and a damaged file read to the end.
/// </summary>
internal static class PstWalker
{
    private const int MaxEmbeddingDepth = 8;

    public static List<string> Walk(PstFile pst)
    {
        var lines = new List<string>();
        foreach (var entry in pst.Nodes.EnumerateNodes())
        {
            var node = pst.Nodes.OpenNode(entry);
            switch (entry.Nid.Type)
            {
                case NidType.NormalFolder:
                case NidType.SearchFolder:
                case NidType.NormalMessage:
                case NidType.AssocMessage:
                    ReadObject(node, $"{entry.Nid.Value:X}", lines, 0);
                    break;
                case NidType.Internal when entry.Nid == Nid.MessageStore || entry.Nid == Nid.NameToIdMap:
                    ReadProperties(node, $"{entry.Nid.Value:X}", lines);
                    break;
                case NidType.HierarchyTable:
                case NidType.ContentsTable:
                case NidType.AssocContentsTable:
                case NidType.SearchContentsTable:
                    ReadTable(node, $"{entry.Nid.Value:X}", lines);
                    break;
            }
        }
        return lines;
    }

    // A folder, message or attachment: its properties and the tables and objects in its subnodes.
    private static void ReadObject(Node node, string path, List<string> lines, int depth)
    {
        var pc = ReadProperties(node, path, lines);
        if (node.SubnodeBid.Value == 0)
            return;
        foreach (var nid in node.SubnodeIds.OrderBy(n => n.Value))
        {
            var sub = node.GetSubnode(nid);
            string subPath = $"{path}/{nid.Value:X}";
            switch (nid.Type)
            {
                case NidType.RecipientTable:
                case NidType.AttachmentTable:
                    ReadTable(sub, subPath, lines);
                    break;
                case NidType.Attachment:
                    ReadObject(sub, subPath, lines, depth);
                    break;
            }
        }

        if (depth < MaxEmbeddingDepth && pc.TryGetValue(0x3701, out var data) && data.Type == PropertyType.Object)
            ReadObject(data.GetObjectNode(), path + "/embedded", lines, depth + 1);
    }

    private static PropertyContext ReadProperties(Node node, string path, List<string> lines)
    {
        var pc = PropertyContext.Read(node);
        foreach (var value in pc.Values)
            lines.Add($"{path} {value.Tag} {Describe(value)}");
        return pc;
    }

    private static void ReadTable(Node node, string path, List<string> lines)
    {
        var tc = TableContext.Read(node);
        lines.Add($"{path} rows={tc.RowCount} columns={string.Join(",", tc.Columns.Select(c => c.Tag))}");
        foreach (var row in tc.Rows)
        {
            foreach (var value in row.Values)
                lines.Add($"{path}[{row.Index}] {value.Tag} {Describe(value)}");
        }
    }

    public static string Describe(PropertyValue value)
    {
        if (value.Length > 4096)
        {
            using var stream = value.OpenRead();
            return $"{value.Length} bytes, SHA-256 {Convert.ToHexString(SHA256.HashData(stream))}";
        }
        return value.ToObject() switch
        {
            byte[] bytes => Convert.ToHexString(bytes),
            string text => text,
            DateTime time => time.ToString("O", CultureInfo.InvariantCulture),
            IFormattable number => number.ToString(null, CultureInfo.InvariantCulture),
            System.Collections.IEnumerable items => "[" + string.Join("|", items.Cast<object>().Select(Item)) + "]",
            var other => other.ToString() ?? string.Empty,
        };
    }

    private static string Item(object item) => item switch
    {
        byte[] bytes => Convert.ToHexString(bytes),
        DateTime time => time.ToString("O", CultureInfo.InvariantCulture),
        IFormattable number => number.ToString(null, CultureInfo.InvariantCulture),
        _ => item.ToString() ?? string.Empty,
    };

    /// <summary>True for the exceptions the reader is allowed to throw for a damaged file.</summary>
    public static bool IsReportedDamage(Exception ex) => ex is PstFormatException or PstValueTooLargeException;
}

using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using OutlookPst.Ltp;

namespace OutlookPst.Messaging;

/// <summary>
/// The tables of a folder (MS-PST 2.4.4): the columns of its hierarchy, contents and associated contents table, and
/// the rows its subfolders and messages have in them.
/// </summary>
internal static class FolderTables
{
    // The columns of every folder's hierarchy, contents and FAI table: the ones this writer fills and the "template"
    // columns Outlook requires (MS-PST 2.4.4.x). The columns must exist in the schema even when a row leaves them
    // absent; a missing column makes Outlook misread the row layout. Obscure replication/view tags use literals.
    public static readonly (ushort Id, PropertyType Type)[] HierarchyColumns =
    [
        (PropertyTags.DisplayName, PropertyType.String),
        (PropertyTags.ContentCount, PropertyType.Integer32),
        (PropertyTags.ContentUnreadCount, PropertyType.Integer32),
        (PropertyTags.Subfolders, PropertyType.Boolean),
        (PropertyTags.ContainerClass, PropertyType.String),   // 0x3613
        (0x0E30, PropertyType.Binary),        // PidTagReplItemid
        (0x0E33, PropertyType.Integer64),     // PidTagReplChangenum
        (0x0E34, PropertyType.Binary),        // PidTagReplVersionHistory
        (0x0E38, PropertyType.Integer32),     // PidTagReplFlags
        (PropertyTags.PstHiddenCount, PropertyType.Integer32),  // 0x6635
        (PropertyTags.PstHiddenUnread, PropertyType.Integer32), // 0x6636
    ];

    public static readonly (ushort Id, PropertyType Type)[] ContentsColumns =
    [
        (PropertyTags.MessageClass, PropertyType.String),
        (PropertyTags.Subject, PropertyType.String),
        (PropertyTags.SentRepresentingName, PropertyType.String),
        (PropertyTags.MessageFlags, PropertyType.Integer32),
        (PropertyTags.MessageDeliveryTime, PropertyType.Time),
        (PropertyTags.MessageSize, PropertyType.Integer32),
        (PropertyTags.DisplayTo, PropertyType.String),
        (PropertyTags.Importance, PropertyType.Integer32),      // 0x0017
        (PropertyTags.Sensitivity, PropertyType.Integer32),     // 0x0036
        (PropertyTags.ClientSubmitTime, PropertyType.Time),     // 0x0039
        (0x0057, PropertyType.Boolean),       // PidTagMessageToMe
        (0x0058, PropertyType.Boolean),       // PidTagMessageCcMe
        (PropertyTags.ConversationTopic, PropertyType.String),  // 0x0070
        (0x0071, PropertyType.Binary),        // PidTagConversationIndex
        (0x0E03, PropertyType.String),        // PidTagDisplayCc
        (PropertyTags.MessageStatus, PropertyType.Integer32),   // 0x0E17
        (0x1097, PropertyType.Integer32),     // PidTagItemTemporaryFlags
        (PropertyTags.LastModificationTime, PropertyType.Time), // 0x3008
        (0x3013, PropertyType.Binary),        // PidTagConversationId
        (0x65C6, PropertyType.Integer32),     // PidTagSecureSubmitFlags
        (0x0E30, PropertyType.Binary),        // PidTagReplItemid
        (0x0E33, PropertyType.Integer64),     // PidTagReplChangenum
        (0x0E34, PropertyType.Binary),        // PidTagReplVersionHistory
        (0x0E38, PropertyType.Integer32),     // PidTagReplFlags
        (0x0E3C, PropertyType.Binary),        // replication
        (0x0E3D, PropertyType.Binary),        // replication
    ];

    // The cells of a row of a contents table: the row ID and its version, each value of a fixed size up to 8 bytes,
    // and a reference of 4 bytes to any other in the heap; and the bits that say which cells exist. Declared after
    // ContentsColumns, which it is computed from.
    public static readonly long ContentsRowBytes = 8
        + ContentsColumns.Sum(c => PropertyTypes.FixedSize(c.Type) is > 0 and <= 8 ? PropertyTypes.FixedSize(c.Type) : 4)
        + (ContentsColumns.Length + 2 + 7) / 8;

    public static readonly (ushort Id, PropertyType Type)[] AssocContentsColumns =
    [
        (PropertyTags.MessageClass, PropertyType.String),
        (PropertyTags.MessageFlags, PropertyType.Integer32),    // 0x0E07
        (PropertyTags.MessageStatus, PropertyType.Integer32),   // 0x0E17
        (PropertyTags.DisplayName, PropertyType.String),        // 0x3001
        (0x7003, PropertyType.Integer32),     // view descriptor flags
        (0x7004, PropertyType.Binary),        // view descriptor link
        (0x7005, PropertyType.Binary),        // view descriptor view folder
        (0x7006, PropertyType.String),        // view descriptor name
        (0x7007, PropertyType.Integer32),     // view descriptor version
        (0x6800, PropertyType.String),        // user-config
        (0x6803, PropertyType.Boolean),       // user-config
        (0x6805, PropertyType.MultipleInteger32),
        (0x682F, PropertyType.String),        // user-config (roaming dictionary)
    ];

    // The row of a folder in its parent's hierarchy table.
    public static Dictionary<uint, byte[]> HierarchyCells(FolderState sub)
    {
        var row = new Dictionary<uint, byte[]>
        {
            [Col(PropertyTags.DisplayName, PropertyType.String)] = Utf16(sub.Name),
            [Col(PropertyTags.ContentCount, PropertyType.Integer32)] = BitConverter.GetBytes(sub.MessageCount),
            [Col(PropertyTags.ContentUnreadCount, PropertyType.Integer32)] = BitConverter.GetBytes(sub.UnreadCount),
            [Col(PropertyTags.Subfolders, PropertyType.Boolean)] = [(byte)(sub.HasSubfolders ? 1 : 0)],
            [Col(PropertyTags.PstHiddenCount, PropertyType.Integer32)] = BitConverter.GetBytes(0),
            [Col(PropertyTags.PstHiddenUnread, PropertyType.Integer32)] = BitConverter.GetBytes(0),
        };
        if (!string.IsNullOrEmpty(sub.ContainerClass))
            row[Col(PropertyTags.ContainerClass, PropertyType.String)] = Utf16(sub.ContainerClass);
        return row;
    }

    // The row of a message in its folder's contents table.
    public static Dictionary<uint, byte[]> ContentsCells(ContentsRow row)
    {
        var cells = new Dictionary<uint, byte[]>
        {
            [Col(PropertyTags.MessageClass, PropertyType.String)] = Utf16(row.MessageClass),
            [Col(PropertyTags.Subject, PropertyType.String)] = Utf16(row.Subject),
            [Col(PropertyTags.SentRepresentingName, PropertyType.String)] = Utf16(row.Sender),
            [Col(PropertyTags.MessageFlags, PropertyType.Integer32)] = BitConverter.GetBytes(row.Flags),
            [Col(PropertyTags.MessageDeliveryTime, PropertyType.Time)] = BitConverter.GetBytes(row.DeliveryFileTime),
            [Col(PropertyTags.MessageSize, PropertyType.Integer32)] = BitConverter.GetBytes(row.Size),
            [Col(PropertyTags.Importance, PropertyType.Integer32)] = BitConverter.GetBytes(row.Importance),
            [Col(PropertyTags.Sensitivity, PropertyType.Integer32)] = BitConverter.GetBytes(row.Sensitivity),
            [Col(PropertyTags.MessageStatus, PropertyType.Integer32)] = BitConverter.GetBytes(0),
            [Col(PropertyTags.ClientSubmitTime, PropertyType.Time)] = BitConverter.GetBytes(row.SubmitFileTime),
            [Col(PropertyTags.LastModificationTime, PropertyType.Time)] = BitConverter.GetBytes(row.LastModFileTime),
            [Col(PropertyTags.ConversationTopic, PropertyType.String)] = Utf16(row.ConversationTopic),
        };
        if (row.ConversationIndex != null && row.ConversationIndex.Length > 0)
            cells[Col(PropertyTags.ConversationIndex, PropertyType.Binary)] = row.ConversationIndex;
        if (!string.IsNullOrEmpty(row.DisplayTo))
            cells[Col(PropertyTags.DisplayTo, PropertyType.String)] = Utf16(row.DisplayTo);
        if (!string.IsNullOrEmpty(row.DisplayCc))
            cells[Col(PropertyTags.DisplayCc, PropertyType.String)] = Utf16(row.DisplayCc);
        return cells;
    }

    // Adds the columns the table does not have yet.
    public static TableContextBuilder AddColumns(TableContextBuilder tc, (ushort Id, PropertyType Type)[] columns)
    {
        foreach (var (id, type) in columns)
            if (!tc.HasColumn(Col(id, type))) tc.AddColumn(id, type);
        return tc;
    }

    // The columns a moved row brings, which the table it goes to may not have.
    public static void AddColumns(TableContextBuilder tc, List<PropertyTag> columns)
    {
        foreach (var tag in columns)
            if (!tc.HasColumn(tag.Value) && tc.ColumnCount < TableContextBuilder.MaxColumns)
                tc.AddColumn(tag.Id, tag.Type);
    }

    // The columns of a copied table, but the two every table context starts with.
    public static void AddColumnsOf(TableContextBuilder tc, TableContext table)
    {
        foreach (var column in table.Columns)
        {
            uint tag = column.Tag.Value;
            if (tag == TableContextBuilder.TagLtpRowId || tag == TableContextBuilder.TagLtpRowVer || tc.HasColumn(tag)) continue;
            if (column.Tag.Type == PropertyType.Object)
                throw new NotSupportedException($"The column {column.Tag} of table {table.Node.Nid} refers to objects, which cannot be carried over.");
            tc.AddColumn(column.Tag.Id, column.Tag.Type);
        }
    }

    // The row of a copied folder in the hierarchy table of its parent, with its name and counts as they are now.
    public static Dictionary<uint, byte[]> UpdatedHierarchyCells(Dictionary<uint, byte[]> cells, FolderState child)
    {
        cells[Col(PropertyTags.DisplayName, PropertyType.String)] = Utf16(child.Name);
        cells[Col(PropertyTags.ContentCount, PropertyType.Integer32)] = BitConverter.GetBytes(child.MessageCount);
        cells[Col(PropertyTags.ContentUnreadCount, PropertyType.Integer32)] = BitConverter.GetBytes(child.UnreadCount);
        cells[Col(PropertyTags.Subfolders, PropertyType.Boolean)] = [(byte)(child.HasSubfolders ? 1 : 0)];
        if (!string.IsNullOrEmpty(child.ContainerClass))
            cells[Col(PropertyTags.ContainerClass, PropertyType.String)] = Utf16(child.ContainerClass);
        return cells;
    }

    // The cells of a copied row, its row version included.
    public static Dictionary<uint, byte[]> CellsOf(TableRow row)
    {
        var cells = new Dictionary<uint, byte[]>();
        foreach (var value in row.Values)
            if (value.Tag.Value != TableContextBuilder.TagLtpRowId)
                cells[value.Tag.Value] = value.GetRawBytes();
        return cells;
    }

    /// <summary>The tag of a column.</summary>
    public static uint Col(ushort propId, PropertyType type) => TableContextBuilder.Tag(propId, type);

    /// <summary>The cell of a text.</summary>
    public static byte[] Utf16(string s) => Encoding.Unicode.GetBytes(s ?? string.Empty);
}

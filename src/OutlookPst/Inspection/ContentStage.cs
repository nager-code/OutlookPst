using System;
using System.Collections.Generic;
using System.Linq;
using OutlookPst.Foundation;
using OutlookPst.Ltp;
using OutlookPst.Messaging;
using OutlookPst.Ndb;

namespace OutlookPst.Inspection;

/// <summary>
/// Looks at what the file holds, the store, the folders and the messages, and at what each says of the others. The
/// folders and messages are taken from the node B-tree, so those that nothing lists are found as well.
/// </summary>
internal sealed class ContentStage(InspectionContext context) : InspectionStage(context)
{
    private const uint ReminderFileParameter = 0x851F;      // PidLidReminderFileParameter, in PSETID_Common

    public void Read()
    {
        var content = new PstReportContent();
        Context.Report.Content = content;
        var nodes = new Dictionary<uint, NodeEntry>(Nodes.Count);
        foreach (var node in Nodes) nodes[node.Nid.Value] = node;

        ReadStore(content, nodes);
        ushort reminderFile = ReadNamedProperties(content);
        var folders = new FolderStage(Context, content, nodes).Read();
        var messages = Options.ReadMessages ? new MessageStage(Context, content, reminderFile) : null;
        ReadMessages(content, folders, messages);
    }

    // Returns the ID of PidLidReminderFileParameter in this file; 0 when the file has none.
    private ushort ReadNamedProperties(PstReportContent content)
    {
        try
        {
            var named = Context.Pst.NamedProperties;
            content.NamedPropertyCount = named.Count;
            if (named.TryGetId(PropertyName.FromLid(PropertySets.Common, ReminderFileParameter), out ushort id)) return id;
        }
        catch (Exception ex) when (IsDamage(ex))
        {
            Add("named-properties-unreadable", PstFindingSeverity.Error, PstFindingArea.Content,
                $"The map of the named properties cannot be read: {ex.Message}");
        }
        return 0;
    }

    private void ReadStore(PstReportContent content, Dictionary<uint, NodeEntry> nodes)
    {
        if (!nodes.ContainsKey(Nid.MessageStore.Value))
        {
            Add("store-missing", PstFindingSeverity.Error, PstFindingArea.Content, $"The file has no message store.");
            return;
        }

        try
        {
            var store = Context.Pst.Store;
            content.StoreName = ReportText.NameOf(Find(store.Properties, PropertyTags.DisplayName), store.AnsiEncoding);
            if (ValueReader.Binary(Find(store.Properties, PropertyTags.RecordKey)) is { } key)
                content.StoreKey = Convert.ToHexString(key);
            content.HasPassword = (ValueReader.Int32(Find(store.Properties, PropertyTags.PstPassword)) ?? 0) != 0;
            if (content.HasPassword)
                Add("store-password", PstFindingSeverity.Information, PstFindingArea.Content, $"The store has a password.");
        }
        catch (Exception ex) when (IsDamage(ex))
        {
            Add("store-unreadable", PstFindingSeverity.Error, PstFindingArea.Content, $"The message store cannot be read: {ex.Message}");
        }
    }

    private static PropertyValue? Find(PropertyContext pc, ushort id) => pc.TryGetValue(id, out var value) ? value : null;

    // The messages: whether the folder each belongs to is there and lists it, and what each says of itself.
    private void ReadMessages(PstReportContent content, Dictionary<uint, InspectedFolder> folders, MessageStage? messages)
    {
        foreach (var node in Nodes)
        {
            if (node.Nid.Type == NidType.AssocMessage) content.AssociatedMessageCount++;
            if (node.Nid.Type != NidType.NormalMessage) continue;
            content.MessageCount++;
            if ((content.MessageCount & 0xFF) == 0) Cancel();
            string where;
            if (!folders.TryGetValue(node.ParentNid.Value, out var parent))
            {
                where = $"0x{node.ParentNid.Value:X}";
                Add("message-without-folder", PstFindingSeverity.Warning, PstFindingArea.Content,
                    $"Message 0x{node.Nid.Value:X} belongs to folder 0x{node.ParentNid.Value:X}, which the file does not have.");
            }
            else
            {
                where = $"'{parent.Path}'";
                if (parent.Node.Nid.Type == NidType.NormalFolder && !parent.Listed.Contains(node.Nid.Value))
                {
                    content.MessagesNotListed++;
                    Add("message-not-listed", PstFindingSeverity.Warning, PstFindingArea.Content,
                        $"Message 0x{node.Nid.Value:X} is in the file as a message of the folder {where}, which does not list it.");
                }
            }

            messages?.Read(node, where);
        }
    }
}

using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using OutlookPst.Foundation;
using OutlookPst.Ltp;
using OutlookPst.Messaging;
using OutlookPst.Ndb;

namespace OutlookPst.Inspection;

/// <summary>A folder as the report sees it.</summary>
internal sealed class InspectedFolder(NodeEntry node)
{
    public NodeEntry Node { get; } = node;

    /// <summary>What its properties say; as it is here when they cannot be read.</summary>
    public string Name { get; set; } = "?";
    public int Count { get; set; }
    public int Unread { get; set; }
    public bool HasHomePage { get; set; }

    /// <summary>Whether its properties could be read.</summary>
    public bool IsRead { get; set; }

    public string? Path { get; set; }

    /// <summary>The messages its contents table lists; none for a search folder.</summary>
    public HashSet<uint> Listed { get; } = [];

    /// <summary>The folders whose node names this one as their parent, in the order of the folders.</summary>
    public List<InspectedFolder> Children { get; } = [];

    public bool IsSearchFolder => Node.Nid.Type == NidType.SearchFolder;
}

/// <summary>
/// Looks at every folder and its three tables: whether what they count, list and belong to agrees.
/// </summary>
internal sealed class FolderStage(InspectionContext context, PstReportContent content, Dictionary<uint, NodeEntry> nodes)
    : InspectionStage(context)
{
    // The most distinct message classes the report keeps apart; the rest fall under "(other)". A file can give each
    // message its own class made of shared blocks, so without a cap the count of classes it holds has no bound.
    private const int MaxClasses = 1000;
    private const string NoClass = "(none)";

    // What Outlook acts on by itself, which attackers have used (docs/security-review-2026-12-known-patterns.md).
    private const ushort FolderWebViewInfo = 0x36DF;        // PR_FOLDER_WEBVIEWINFO: the home page of a folder
    // The class of the associated message in which Outlook keeps the custom forms of a folder.
    private const string FormsClass = "IPM.Microsoft.FolderDesign.FormsDescription";

    private readonly PstReportContent _content = content;
    private readonly Dictionary<uint, NodeEntry> _nodes = nodes;
    private readonly Dictionary<uint, InspectedFolder> _folders = [];

    private Encoding Encoding => Reader.Options.AnsiEncoding;

    /// <summary>Reads the folders into the report, and returns them by their node IDs.</summary>
    public Dictionary<uint, InspectedFolder> Read()
    {
        foreach (var node in Nodes)
        {
            if (node.Nid.Type is not (NidType.NormalFolder or NidType.SearchFolder)) continue;
            Cancel();
            _folders[node.Nid.Value] = ReadProperties(node);
        }
        foreach (var folder in _folders.Values)
        {
            Cancel();
            PathOf(folder, 0);
            // Grouped once, so that each folder's subfolders are compared with what it lists without going through
            // all folders for each of them.
            if (folder.Node.ParentNid != folder.Node.Nid && _folders.TryGetValue(folder.Node.ParentNid.Value, out var parent))
                parent.Children.Add(folder);
        }

        var reports = new List<PstReportFolder>(_folders.Count);
        foreach (var folder in _folders.Values.OrderBy(f => f.Path, StringComparer.Ordinal))
        {
            Cancel();
            reports.Add(Check(folder));
        }
        _content.Folders = reports;
        _content.FolderCount = _folders.Values.Count(f => !f.IsSearchFolder);
        _content.SearchFolderCount = _folders.Count - _content.FolderCount;
        return _folders;
    }

    private InspectedFolder ReadProperties(NodeEntry node)
    {
        var folder = new InspectedFolder(node);
        try
        {
            var pc = PropertyContext.Read(Reader.OpenNode(node));
            folder.Name = ReportText.NameOf(Find(pc, PropertyTags.DisplayName), Encoding);
            folder.Count = ValueReader.Int32(Find(pc, PropertyTags.ContentCount)) ?? 0;
            folder.Unread = ValueReader.Int32(Find(pc, PropertyTags.ContentUnreadCount)) ?? 0;
            folder.HasHomePage = pc.Contains(FolderWebViewInfo);
            folder.IsRead = true;
        }
        catch (Exception ex) when (IsDamage(ex))
        {
            Add("folder-unreadable", PstFindingSeverity.Error, PstFindingArea.Content,
                $"The folder 0x{node.Nid.Value:X} cannot be read: {ex.Message}");
        }
        return folder;
    }

    private string PathOf(InspectedFolder folder, int depth)
    {
        if (folder.Path != null) return folder.Path;
        uint parent = folder.Node.ParentNid.Value;
        if (folder.Node.Nid == Nid.RootFolder || parent == folder.Node.Nid.Value) return folder.Path = string.Empty;
        // A chain of parents that does not end is cut; so is one that leads out of the file.
        if (depth > 256 || !_folders.TryGetValue(parent, out var parentFolder)) return folder.Path = "?/" + folder.Name;
        folder.Path = "?"; // seen: a folder that is its own ancestor ends here
        return folder.Path = ReportText.PathOf(PathOf(parentFolder, depth + 1), folder.Name);
    }

    private PstReportFolder Check(InspectedFolder folder)
    {
        var nid = folder.Node.Nid;
        string name = $"'{folder.Path}'";
        var report = new PstReportFolder(folder.Path!, nid);

        if (nid != Nid.RootFolder && !_folders.ContainsKey(folder.Node.ParentNid.Value))
            Add("folder-without-parent", PstFindingSeverity.Warning, PstFindingArea.Content,
                $"The folder {name} (0x{nid.Value:X}) belongs to folder 0x{folder.Node.ParentNid.Value:X}, which the file does not have.");
        if (folder.HasHomePage)
            Add("folder-home-page", PstFindingSeverity.Notice, PstFindingArea.Content,
                $"The folder {name} has a home page (PR_FOLDER_WEBVIEWINFO).");

        if (TableOf(folder, folder.IsSearchFolder ? NidType.SearchContentsTable : NidType.ContentsTable) is { } contents)
        {
            ReadMessageList(folder, name, contents, report);
            CompareCounts(folder, name, report);
        }
        else if (folder.IsRead && folder.Count != 0)
        {
            Add("folder-count", PstFindingSeverity.Warning, PstFindingArea.Content,
                $"The folder {name} counts {folder.Count:N0} messages and has no list of them.");
        }
        if (!folder.IsSearchFolder) AddToTotals(report);

        if (TableOf(folder, NidType.AssocContentsTable) is { } associated) ReadAssociatedList(name, associated, report);
        if (!folder.IsSearchFolder && TableOf(folder, NidType.HierarchyTable) is { } hierarchy) CompareSubfolders(folder, name, hierarchy);
        return report;
    }

    private NodeEntry? TableOf(InspectedFolder folder, NidType type) =>
        _nodes.TryGetValue(new Nid(type, folder.Node.Nid.Index).Value, out var node) ? node : null;

    // ----- The messages of a folder -----

    private void ReadMessageList(InspectedFolder folder, string name, NodeEntry table, PstReportFolder report)
    {
        // A row whose values cannot be read still names its message: it is counted, and the message is listed.
        int rowsDamaged = 0;
        string? firstDamage = null;
        try
        {
            foreach (var row in TableContext.Read(Reader.OpenNode(table)).Rows)
            {
                report.MessageCount++;
                if ((report.MessageCount & 0xFF) == 0) Cancel();
                var listed = ReadRow(row, folder.IsSearchFolder, out var damage);
                if (damage != null && rowsDamaged++ == 0) firstDamage = $"message 0x{row.RowId:X}: {damage.Message}";
                AddToFolder(report, listed);
                CompareRow(folder, name, row.RowId, listed);
            }
        }
        catch (Exception ex) when (IsDamage(ex))
        {
            Add("table-unreadable", PstFindingSeverity.Error, PstFindingArea.Content,
                $"The list of the messages of the folder {name} cannot be read to its end: {ex.Message}");
        }
        if (rowsDamaged > 0)
            Add("row-unreadable", PstFindingSeverity.Warning, PstFindingArea.Content,
                $"The list of the messages of the folder {name} has {rowsDamaged:N0} {(rowsDamaged == 1 ? "row" : "rows")} whose values cannot be read, first {firstDamage}");
    }

    // What a contents table says of a message.
    private record struct ListedMessage(PstMessageFlags Flags, long Size, DateTime? Time, string MessageClass);

    // Reads what the report takes from a row, up to the first value that is damaged.
    private ListedMessage ReadRow(TableRow row, bool search, out Exception? damage)
    {
        damage = null;
        var listed = new ListedMessage(PstMessageFlags.Read, 0, null, NoClass);
        try
        {
            listed.Flags = (PstMessageFlags?)ValueReader.Int32(Cell(row, PropertyTags.MessageFlags)) ?? PstMessageFlags.Read;
            listed.Size = ValueReader.Int64(Cell(row, PropertyTags.MessageSize)) ?? 0;
            listed.Time = ValueReader.Time(Cell(row, PropertyTags.MessageDeliveryTime)) ?? ValueReader.Time(Cell(row, PropertyTags.ClientSubmitTime));
            if (!search && ReportText.NameOf(Cell(row, PropertyTags.MessageClass), Encoding) is { Length: > 0 } messageClass)
                listed.MessageClass = messageClass;
        }
        catch (Exception ex) when (IsDamage(ex))
        {
            damage = ex;
        }
        return listed;
    }

    private static void AddToFolder(PstReportFolder report, ListedMessage listed)
    {
        if ((listed.Flags & PstMessageFlags.Read) == 0) report.UnreadCount++;
        report.MessageBytes += Math.Max(0, listed.Size);
        if (listed.Time is not { Year: > 1601 } time) return;
        if (report.Earliest == null || time < report.Earliest) report.Earliest = time;
        if (report.Latest == null || time > report.Latest) report.Latest = time;
    }

    // A row against the message it names.
    private void CompareRow(InspectedFolder folder, string name, uint id, ListedMessage listed)
    {
        if (!_nodes.TryGetValue(id, out var message))
        {
            if (folder.IsSearchFolder)
                Add("search-folder-stale", PstFindingSeverity.Information, PstFindingArea.Content,
                    $"The search folder {name} lists message 0x{id:X}, which the file does not have.");
            else
                Add("row-without-message", PstFindingSeverity.Warning, PstFindingArea.Content,
                    $"The folder {name} lists message 0x{id:X}, which the file does not have.");
            return;
        }

        if (folder.IsSearchFolder) return;
        folder.Listed.Add(id);
        if (message.ParentNid != folder.Node.Nid)
            Add("message-in-other-folder", PstFindingSeverity.Warning, PstFindingArea.Content,
                $"The folder {name} lists message 0x{id:X}, which belongs to folder 0x{message.ParentNid.Value:X}.");
        if ((listed.Flags & PstMessageFlags.HasAttachments) != 0) _content.MessagesWithAttachments++;
        var byClass = (Dictionary<string, int>)_content.MessagesByClass;
        string messageClass = byClass.ContainsKey(listed.MessageClass) || byClass.Count < MaxClasses ? listed.MessageClass : "(other)";
        byClass[messageClass] = byClass.GetValueOrDefault(messageClass) + 1;
    }

    private void CompareCounts(InspectedFolder folder, string name, PstReportFolder report)
    {
        if (!folder.IsRead) return;
        if (report.MessageCount != folder.Count)
            Add("folder-count", PstFindingSeverity.Warning, PstFindingArea.Content,
                $"The folder {name} counts {folder.Count:N0} messages; its list has {report.MessageCount:N0}.");
        else if (report.UnreadCount != folder.Unread)
            Add("folder-unread-count", PstFindingSeverity.Notice, PstFindingArea.Content,
                $"The folder {name} counts {folder.Unread:N0} unread messages; its list has {report.UnreadCount:N0}.");
    }

    private void AddToTotals(PstReportFolder report)
    {
        _content.UnreadCount += report.UnreadCount;
        _content.MessageBytes += report.MessageBytes;
        if (report.Earliest is { } earliest && (_content.Earliest == null || earliest < _content.Earliest)) _content.Earliest = earliest;
        if (report.Latest is { } latest && (_content.Latest == null || latest > _content.Latest)) _content.Latest = latest;
    }

    // ----- Its associated messages and subfolders -----

    // Outlook finds the rules and forms of a folder by the class of its associated messages, in this list.
    private void ReadAssociatedList(string name, NodeEntry associated, PstReportFolder report)
    {
        int rules = 0, forms = 0;
        try
        {
            var table = TableContext.Read(Reader.OpenNode(associated));
            report.AssociatedCount = table.RowCount;
            foreach (var row in table.Rows)
            {
                string messageClass = ReportText.NameOf(Cell(row, PropertyTags.MessageClass), Encoding);
                if (IsRuleClass(messageClass)) rules++;
                else if (messageClass.Equals(FormsClass, StringComparison.OrdinalIgnoreCase)) forms++;
            }
        }
        catch (Exception ex) when (IsDamage(ex))
        {
            Add("table-unreadable", PstFindingSeverity.Error, PstFindingArea.Content,
                $"The list of the associated messages of the folder {name} cannot be read: {ex.Message}");
        }
        if (rules > 0)
            Add("folder-rules", PstFindingSeverity.Information, PstFindingArea.Content,
                $"The folder {name} holds {rules:N0} {(rules == 1 ? "rule" : "rules")}.");
        if (forms > 0)
            Add("folder-forms", PstFindingSeverity.Notice, PstFindingArea.Content,
                $"The folder {name} holds {forms:N0} {(forms == 1 ? "description" : "descriptions")} of custom forms.");
    }

    // The classes of the associated messages that hold rules: those of the server (MS-OXORULE 2.2.4, 2.2.6) and the
    // one in which Outlook keeps the rules it runs itself.
    private static bool IsRuleClass(string messageClass) =>
        messageClass.Equals("IPM.Rule.Version2.Message", StringComparison.OrdinalIgnoreCase)
        || messageClass.Equals("IPM.ExtendedRule.Message", StringComparison.OrdinalIgnoreCase)
        || messageClass.Equals("IPM.RuleOrganizer", StringComparison.OrdinalIgnoreCase);

    private void CompareSubfolders(InspectedFolder folder, string name, NodeEntry hierarchy)
    {
        try
        {
            var listed = new HashSet<uint>();
            foreach (var row in TableContext.Read(Reader.OpenNode(hierarchy)).Rows) listed.Add(row.RowId);
            foreach (var child in folder.Children)
            {
                if (!listed.Remove(child.Node.Nid.Value))
                    Add("folder-not-listed", PstFindingSeverity.Warning, PstFindingArea.Content,
                        $"The folder '{child.Path}' (0x{child.Node.Nid.Value:X}) is in the file as a folder of {name}, which does not list it.");
            }

            foreach (uint id in listed)
                Add("row-without-folder", PstFindingSeverity.Warning, PstFindingArea.Content,
                    $"The folder {name} lists the folder 0x{id:X}, which is not below it{(_folders.ContainsKey(id) ? "." : ": the file does not have it.")}");
        }
        catch (Exception ex) when (IsDamage(ex))
        {
            Add("table-unreadable", PstFindingSeverity.Error, PstFindingArea.Content,
                $"The list of the folders of the folder {name} cannot be read: {ex.Message}");
        }
    }

    private static PropertyValue? Find(PropertyContext pc, ushort id) => pc.TryGetValue(id, out var value) ? value : null;

    private static PropertyValue? Cell(TableRow row, ushort id) => row.TryGetValue(id, out var value) ? value : null;
}

using System;
using System.Collections.Generic;
using System.IO;

namespace OutlookPst.Messaging;

/// <summary>A message as the contents table of its folder lists it.</summary>
internal struct ContentsRow
{
    public uint RowId;
    public string MessageClass;
    public string Subject;
    public string Sender;
    public string DisplayTo;
    public string DisplayCc;
    public string ConversationTopic;
    public byte[]? ConversationIndex;
    public int Flags;
    public int Importance;
    public int Sensitivity;
    public long DeliveryFileTime;
    public long SubmitFileTime;
    public long LastModFileTime;
    public int Size;
}

/// <summary>
/// The rows of the messages added, by folder, until their contents tables are written when the store is completed.
/// Once there are many, they wait in a temporary file, so a folder with a million messages takes no more memory than
/// a small one.
/// </summary>
internal sealed class FolderListings : IDisposable
{
    public const int DefaultMaxRowsInMemory = 20000;

    private RowSpool? _spool;
    private int _rowsInMemory;
    private bool _spoolFailed;

    /// <summary>
    /// How many rows are kept in memory before they are moved to the temporary file. Each holds the subject, the
    /// sender and the recipient names of a message.
    /// </summary>
    public int MaxRowsInMemory { get; set; } = DefaultMaxRowsInMemory;

    /// <summary>
    /// The directory where the temporary file is made; the directory for temporary files when null. See
    /// <see cref="PstExportSession.SpoolDirectory"/>.
    /// </summary>
    public string? SpoolDirectory { get; set; }

    /// <summary>What writing the rows takes at most.</summary>
    public long BytesToWrite { get; private set; }

    /// <summary>Lists a message in its folder and counts it there.</summary>
    public void Add(FolderState folder, in ContentsRow row)
    {
        folder.MessageCount++;
        if ((row.Flags & (int)PstMessageFlags.Read) == 0) folder.UnreadCount++;
        folder.Rows.Add(row);
        _rowsInMemory++;
        BytesToWrite += StoreSize.OfRow(row);
    }

    /// <summary>Moves the rows of <paramref name="folders"/> to the temporary file once there are too many in memory.</summary>
    /// <remarks>
    /// Where that cannot be done (no room, no directory for temporary files) the rows stay where they are, which costs
    /// memory and nothing else: a run of rows leaves the memory only once all of it is in the file.
    /// </remarks>
    public void SpoolIfMany(IEnumerable<FolderState> folders)
    {
        if (_rowsInMemory < Math.Max(1, MaxRowsInMemory) || _spoolFailed) return;
        try
        {
            _spool ??= new RowSpool(SpoolDirectory);
            foreach (var folder in folders)
            {
                if (folder.Rows.Count == 0) continue;
                folder.SpooledRows.Add((_spool.Append(folder.Rows), folder.Rows.Count));
                folder.Rows.Clear();
            }
            _rowsInMemory = 0;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            _spoolFailed = true;
        }
    }

    /// <summary>The rows of a folder, in the order the messages were added.</summary>
    public IEnumerable<ContentsRow> RowsOf(FolderState folder)
    {
        foreach (var (offset, count) in folder.SpooledRows)
            foreach (var row in _spool!.Read(offset, count))
                yield return row;
        foreach (var row in folder.Rows)
            yield return row;
    }

    /// <summary>Lets go of the temporary file, if one was needed.</summary>
    public void Dispose()
    {
        _spool?.Dispose();
        _spool = null;
    }
}

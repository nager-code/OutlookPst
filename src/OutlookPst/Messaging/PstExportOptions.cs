using System;

namespace OutlookPst.Messaging;

/// <summary>How a new PST is written (see <see cref="PstExportSession.Create(string, PstExportOptions)"/>).</summary>
public sealed class PstExportOptions
{
    internal const int DefaultQueueCapacity = 1024;
    internal const int DefaultProgressInterval = 256;

    /// <summary>The name of the store, which Outlook shows for the file.</summary>
    public string StoreDisplayName { get; init; } = "Personal Folders";

    /// <summary>
    /// How many items may wait to be written; adding another one then waits. 1024 by default, at least 1.
    /// </summary>
    public int QueueCapacity { get; init => field = CheckQueueCapacity(value); } = DefaultQueueCapacity;

    /// <summary>
    /// Told about the items written, every <see cref="ProgressInterval"/> items and once more when all files are
    /// finished. It is called from the thread that writes.
    /// </summary>
    public IProgress<ExportProgress>? Progress { get; init; }

    /// <summary>After how many items <see cref="Progress"/> is told. 256 by default; less than 1 counts as 1.</summary>
    public int ProgressInterval { get; init; } = DefaultProgressInterval;

    /// <summary>
    /// Whether each part is zipped in the background as it closes and its <c>.pst</c> removed after that. Only for
    /// an export to files: a stream the caller gave stays as it is written.
    /// </summary>
    public bool Compress { get; init; }

    internal static PstExportOptions Default { get; } = new();

    // Checked where it is given, so before an export opens a file that a failure would leave behind.
    internal static int CheckQueueCapacity(int value) => value >= 1
        ? value
        : throw new ArgumentOutOfRangeException(nameof(value), value, "The queue needs room for one item at least.");
}

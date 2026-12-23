using System;
using System.Collections.Generic;
using System.Threading.Tasks;
using OutlookPst.Ndb;

namespace OutlookPst.Messaging;

/// <summary>One output file produced by an export (a "part" when splitting is enabled).</summary>
public sealed class PstPart
{
    /// <summary>The file name/identifier of this part.</summary>
    public string Name { get; }
    /// <summary>The size of the PST of this part in bytes, before it is compressed.</summary>
    public long Length => (long)Header.IbFileEof;
    // The header the part was completed with.
    internal PstHeader Header { get; }
    /// <summary>
    /// Completes when the file of this part is final: at once, or when its background compression has finished.
    /// Already-completed when compression is off (the part is durable the moment it's returned).
    /// </summary>
    public Task WhenReady { get; }
    internal PstPart(string name, PstHeader header, Task whenReady) { Name = name; Header = header; WhenReady = whenReady; }
}

/// <summary>An item that could not be written and was left out of the export.</summary>
public sealed class ExportItemError
{
    /// <summary>The folder the item was meant for.</summary>
    public string FolderPath { get; }
    /// <summary>The subject of the item.</summary>
    public string Subject { get; }
    /// <summary>The message class of the item, e.g. IPM.Note.</summary>
    public string MessageClass { get; }
    /// <summary>What went wrong.</summary>
    public Exception Error { get; }
    /// <summary>The <see cref="MessageItem.Tag"/> of the item; null when it had none.</summary>
    public object? Tag { get; }
    internal ExportItemError(string folderPath, string subject, string messageClass, Exception error, object? tag)
    {
        FolderPath = folderPath; Subject = subject; MessageClass = messageClass; Error = error; Tag = tag;
    }
}

/// <summary>The result of a completed export: one part per PST file written.</summary>
public sealed class PstExportResult
{
    /// <summary>All PST files written, in order.</summary>
    public IReadOnlyList<PstPart> Parts { get; }
    /// <summary>The items that could not be written and were left out.</summary>
    public IReadOnlyList<ExportItemError> Failures { get; }
    internal PstExportResult(IReadOnlyList<PstPart> parts, IReadOnlyList<ExportItemError> failures) { Parts = parts; Failures = failures; }
}


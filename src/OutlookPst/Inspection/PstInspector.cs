using System;
using System.IO;
using System.Security.Cryptography;
using OutlookPst.Foundation;

namespace OutlookPst.Inspection;

/// <summary>
/// Makes a <see cref="PstReport"/>: reads the file from the header down to the messages, stage by stage. A part of the
/// file that fails one stage does not keep the next from being made.
/// </summary>
internal sealed class PstInspector(PstFile pst, PstReportOptions options)
{
    private readonly InspectionContext _context = new(pst, options);

    public PstReport Run()
    {
        var report = _context.Report;
        report.Created = DateTime.UtcNow;
        report.FilePath = pst.FilePath;
        report.FileLength = pst.Nodes.FileLength;
        if (pst.FilePath is { } path)
        {
            try { report.FileModified = File.GetLastWriteTimeUtc(path); }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }
        }

        var header = new HeaderStage(_context);
        var space = new SpaceStage(_context);
        header.Read();
        space.Prepare();
        Stage("B-trees", PstFindingArea.Structure, new TreeStage(_context, space).Read);
        Stage("blocks", PstFindingArea.Structure, new BlockStage(_context, space).Read);
        Stage("allocation maps", PstFindingArea.Space, space.Compare);
        header.CheckCounters();
        if (options.CheckContent) Stage("content", PstFindingArea.Content, new ContentStage(_context).Read);
        if (options.ComputeHash) Stage("hash", PstFindingArea.Structure, ComputeHash);

        report.Findings = _context.Findings.InOrder();
        report.FindingCounts = _context.Findings.Counts;
        return report;
    }

    // A part of the report that fails as a whole is a finding, and the parts after it are still made.
    private void Stage(string name, PstFindingArea area, Action stage)
    {
        try
        {
            stage();
        }
        catch (Exception ex) when (ex is not OperationCanceledException and not OutOfMemoryException)
        {
            _context.Findings.Add("report-incomplete", PstFindingSeverity.Error, area,
                $"The {name} could not be read to the end: {ex.Message}", (ex as PstFormatException)?.Offset);
        }
    }

    private void ComputeHash()
    {
        var reader = _context.Pst.Nodes;
        using var hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        var buffer = new byte[1 << 20];
        for (long at = 0; at < reader.FileLength; at += buffer.Length)
        {
            _context.Options.CancellationToken.ThrowIfCancellationRequested();
            var chunk = buffer.AsSpan(0, (int)Math.Min(buffer.Length, reader.FileLength - at));
            reader.ReadRaw(at, chunk);
            hash.AppendData(chunk);
        }

        _context.Report.Sha256 = Convert.ToHexString(hash.GetHashAndReset());
    }
}

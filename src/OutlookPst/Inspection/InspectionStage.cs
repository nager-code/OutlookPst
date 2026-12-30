using System;
using System.Collections.Generic;
using OutlookPst.Foundation;
using OutlookPst.Ndb;

namespace OutlookPst.Inspection;

/// <summary>What the stages of a report share: the file, the options, and what they found so far.</summary>
internal sealed class InspectionContext(PstFile pst, PstReportOptions options)
{
    public PstFile Pst { get; } = pst;

    public PstReportOptions Options { get; } = options;

    public PstReport Report { get; } = new();

    public FindingList Findings { get; } = new(options.MaxFindingsPerCode);

    /// <summary>The nodes and blocks the B-trees list, in the order of their IDs once <see cref="TreeStage"/> is done.</summary>
    public List<NodeEntry> Nodes { get; } = [];

    /// <inheritdoc cref="Nodes"/>
    public List<BlockEntry> Blocks { get; } = [];
}

/// <summary>
/// A stage of a report: looks at one part of the file, and where the reader would stop at the first damaged piece of it,
/// notes it and goes on.
/// </summary>
internal abstract class InspectionStage(InspectionContext context)
{
    private protected InspectionContext Context { get; } = context;

    private protected PstReportOptions Options => Context.Options;

    private protected NdbReader Reader => Context.Pst.Nodes;

    private protected FormatLayout Layout => Reader.Layout;

    private protected long FileLength => Reader.FileLength;

    private protected PstReportStorage Storage => Context.Report.Storage;

    private protected List<NodeEntry> Nodes => Context.Nodes;

    private protected List<BlockEntry> Blocks => Context.Blocks;

    private protected void Add(string code, PstFindingSeverity severity, PstFindingArea area, InvariantMessage message, long? offset = null) =>
        Context.Findings.Add(code, severity, area, message, offset);

    // A part of a message that is put together before it goes in.
    private protected static string Invariant(InvariantMessage text) => text.ToStringAndClear();

    private protected void Cancel() => Options.CancellationToken.ThrowIfCancellationRequested();

    /// <summary>The ID of a block without its lowest bit, which the format ignores.</summary>
    private protected static ulong Key(Bid bid) => bid.Value & ~Bid.ReservedMask;

    private protected static long ToLong(ulong value) => value > long.MaxValue ? long.MaxValue : (long)value;

    // What reading a damaged part throws. The reader keeps to PstFormatException and PstValueTooLargeException when
    // it checks checksums; the report reads without, so that a part whose checksum is wrong is still looked at, and
    // then takes whatever comes of it as damage.
    private protected static bool IsDamage(Exception ex) => ex is not OperationCanceledException and not OutOfMemoryException;
}

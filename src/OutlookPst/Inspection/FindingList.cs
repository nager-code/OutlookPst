using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Runtime.CompilerServices;

namespace OutlookPst.Inspection;

/// <summary>The findings of a report, as its stages make them: all are counted, the first of each kind are kept.</summary>
/// <param name="maxPerCode">How many findings of one kind are kept.</param>
internal sealed class FindingList(int maxPerCode)
{
    private readonly List<PstFinding> _findings = [];
    private readonly Dictionary<string, int> _counts = new(StringComparer.Ordinal);

    /// <summary>How many findings of each kind there are, those not kept included.</summary>
    public IReadOnlyDictionary<string, int> Counts => _counts;

    /// <summary>Notes a finding.</summary>
    /// <remarks>
    /// The message is written the same way whatever the culture of the machine: the report is compared, stored and
    /// read by programs, and "266,360 bytes" must not become "266.360 bytes" on one machine and "266 360" on another.
    /// Taking only an interpolated string (no string) keeps a message from being put together in the current culture.
    /// </remarks>
    public void Add(string code, PstFindingSeverity severity, PstFindingArea area, InvariantMessage message, long? offset = null)
    {
        int count = _counts.GetValueOrDefault(code) + 1;
        _counts[code] = count;
        string text = message.ToStringAndClear();
        if (count <= Math.Max(1, maxPerCode))
            _findings.Add(new PstFinding(code, severity, area, text, FindingMeanings.Of(code), offset));
    }

    /// <summary>The gravest first; findings of one kind together, in the order they were found.</summary>
    public List<PstFinding> InOrder()
    {
        var firstOfCode = new Dictionary<string, int>(StringComparer.Ordinal);
        for (int i = 0; i < _findings.Count; i++) firstOfCode.TryAdd(_findings[i].Code, i);
        return [.. _findings
            .Select((finding, index) => (finding, index))
            .OrderByDescending(f => f.finding.Severity).ThenBy(f => firstOfCode[f.finding.Code]).ThenBy(f => f.index)
            .Select(f => f.finding)];
    }
}

/// <summary>A message of a finding, formatted in the invariant culture.</summary>
[InterpolatedStringHandler]
internal ref struct InvariantMessage(int literalLength, int formattedCount)
{
    private DefaultInterpolatedStringHandler _inner = new(literalLength, formattedCount, CultureInfo.InvariantCulture);

    public void AppendLiteral(string value) => _inner.AppendLiteral(value);

    public void AppendFormatted<T>(T value) => _inner.AppendFormatted(value);

    public void AppendFormatted<T>(T value, string? format) => _inner.AppendFormatted(value, format);

    public void AppendFormatted<T>(T value, int alignment) => _inner.AppendFormatted(value, alignment);

    public void AppendFormatted<T>(T value, int alignment, string? format) => _inner.AppendFormatted(value, alignment, format);

    public void AppendFormatted(ReadOnlySpan<char> value) => _inner.AppendFormatted(value);

    public void AppendFormatted(string? value) => _inner.AppendFormatted(value);

    public string ToStringAndClear() => _inner.ToStringAndClear();
}

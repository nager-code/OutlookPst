using System;
using System.Text;

namespace OutlookPst;

/// <summary>Settings for reading a file with <see cref="PstFile.Open(string, PstReadOptions?)"/>.</summary>
public sealed class PstReadOptions
{
    // Static initializers run in the order they are written: this one is used by the instance initializers below,
    // so it comes before Default, which runs them.
    internal static Encoding Windows1252 { get; } =
        CodePagesEncodingProvider.Instance.GetEncoding(1252) ?? Encoding.Latin1;

    /// <summary>The default: checksums are verified, values up to 256 MiB are read into memory.</summary>
    public static PstReadOptions Default { get; } = new PstReadOptions();

    /// <summary>
    /// Whether the checksums of the header, the B-tree pages and the blocks are verified as they are read. A block
    /// whose checksum does not match is reported as damaged with a <see cref="Foundation.PstFormatException"/>.
    /// On by default; turn it off to read what is left of a file that is known to be damaged.
    /// </summary>
    public bool VerifyChecksums { get; init; } = true;

    /// <summary>
    /// The largest value, in bytes, that is read into memory as a whole: a property value, a heap or a table. A
    /// larger value raises <see cref="Foundation.PstValueTooLargeException"/> before anything is allocated; it can
    /// still be read as a stream. 256 MiB by default. The format allows values of up to 4 GiB, and a damaged or
    /// prepared file can claim them, so without such a limit a small file could make the reader allocate gigabytes.
    /// </summary>
    public long MaxValueLength
    {
        get => _maxValueLength;
        init => _maxValueLength = value > 0 ? value : throw new ArgumentOutOfRangeException(nameof(value), value, "The limit must be positive.");
    }

    private readonly long _maxValueLength = 256L * 1024 * 1024;

    /// <summary>
    /// The code page 8-bit strings (<see cref="Ltp.PropertyType.String8"/>) are decoded with when the caller gives
    /// none. Such strings are found mostly in ANSI files, where they are in the code page of the Windows that wrote
    /// them. Windows-1252 (Western European) by default.
    /// </summary>
    public Encoding AnsiEncoding { get; init; } = Windows1252;
}

using System;
using System.IO;

namespace OutlookPst.Foundation;

/// <summary>
/// The file is not a PST or OST file, uses a variant OutlookPst does not read, or is damaged: a structure in it is
/// not what the format allows. Raised by the reader before it uses a value that failed a check, so a damaged or
/// prepared file ends in this exception and not in a crash, a hang or an allocation the file did not justify.
/// </summary>
public class PstFormatException : IOException
{
    /// <summary>Creates the exception with a message that says what was found.</summary>
    public PstFormatException(string message)
        : base(message)
    {
    }

    /// <summary>Creates the exception with a message and the exception that led to it.</summary>
    public PstFormatException(string message, Exception innerException)
        : base(message, innerException)
    {
    }

    /// <summary>Creates the exception for a structure at a known place in the file.</summary>
    public PstFormatException(string message, long offset)
        : base($"{message} (at offset 0x{offset:X})")
    {
        Offset = offset;
    }

    /// <summary>The offset in the file of the structure that failed its check, where known.</summary>
    public long? Offset { get; }
}

/// <summary>
/// A value is larger than <see cref="PstReadOptions.MaxValueLength"/> allows to read into memory at once. Nothing
/// was read or allocated. Read such a value as a stream instead, or raise the limit.
/// </summary>
public sealed class PstValueTooLargeException : IOException
{
    /// <summary>Creates the exception for a value of <paramref name="length"/> bytes and the limit it exceeds.</summary>
    public PstValueTooLargeException(long length, long limit)
        : base($"The value is {length} bytes long, more than the {limit} bytes the reader reads into memory at once.")
    {
        Length = length;
        Limit = limit;
    }

    /// <summary>The length of the value in bytes, as the file gives it.</summary>
    public long Length { get; }

    /// <summary>The limit that applied.</summary>
    public long Limit { get; }
}

/// <summary>
/// A file being written has reached the size a single PST file may have. A <see cref="NotSupportedException"/>, as
/// it was before this type; an export session that writes to a path rolls into a new part before it happens.
/// </summary>
internal sealed class PstFileFullException : NotSupportedException
{
    public PstFileFullException(string message) : base(message) { }
}

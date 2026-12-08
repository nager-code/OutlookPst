using System;
using System.IO;
using Microsoft.Win32.SafeHandles;

namespace OutlookPst.Foundation;

/// <summary>
/// The file a PST is changed in: written at offsets and made durable at the points a change depends on. The tests
/// put a target in its place that stops writing at a chosen point, as a crash would.
/// </summary>
internal class UpdateTarget : IDisposable
{
    private readonly SafeFileHandle _handle;
    private readonly bool _ownsHandle;

    public UpdateTarget(SafeFileHandle handle, bool ownsHandle)
    {
        _handle = handle ?? throw new ArgumentNullException(nameof(handle));
        _ownsHandle = ownsHandle;
    }

    /// <summary>The handle the file is read and written through.</summary>
    public SafeFileHandle Handle => _handle;

    /// <summary>The length of the file now.</summary>
    public long Length => RandomAccess.GetLength(_handle);

    /// <summary>Writes <paramref name="data"/> at <paramref name="offset"/>; a write past the end makes the file longer.</summary>
    public virtual void Write(long offset, ReadOnlySpan<byte> data) => RandomAccess.Write(_handle, data, offset);

    /// <summary>Waits until everything written so far is on the disk.</summary>
    public virtual void Flush() => RandomAccess.FlushToDisk(_handle);

    /// <summary>Cuts the file back, or makes it longer.</summary>
    public virtual void SetLength(long length) => RandomAccess.SetLength(_handle, length);

    public void Dispose()
    {
        if (_ownsHandle) _handle.Dispose();
    }
}

using System;
using System.IO;
using Microsoft.Win32.SafeHandles;

namespace OutlookPst.Foundation;

/// <summary>
/// The bytes of a file the reader reads from, by offset. Reads at different offsets may run on several threads at
/// once: a file is read with positional reads, which share no position, and a stream under a lock.
/// </summary>
internal abstract class PstSource : IDisposable
{
    /// <summary>The length of the file when it was opened.</summary>
    public abstract long Length { get; }

    /// <summary>The full path of the file read, or null when the data comes from a stream.</summary>
    public virtual string? FilePath => null;

    /// <summary>Opens the file at <paramref name="path"/> for reading; other programs may go on writing it.</summary>
    public static PstSource OpenFile(string path) => new FileSource(path, FileShare.ReadWrite | FileShare.Delete);

    // Opens the file and lets other openers only do what `share` allows while it is open. FileShare.Read gives a
    // reader a stable view: no other process may change the bytes under it (used for a report and its hash).
    public static PstSource OpenFile(string path, FileShare share) => new FileSource(path, share);

    /// <summary>Reads through a handle that is open for writing too; the handle stays open when the source is disposed.</summary>
    public static PstSource FromHandle(SafeFileHandle handle, string path) => new HandleSource(handle, path);

    /// <summary>Reads from a seekable stream, which the source disposes only when <paramref name="leaveOpen"/> is false.</summary>
    public static PstSource FromStream(Stream stream, bool leaveOpen) => new StreamSource(stream, leaveOpen);

    /// <summary>
    /// Fills <paramref name="buffer"/> from <paramref name="offset"/>. A range that does not lie within the file is
    /// damage: something in the file pointed there.
    /// </summary>
    public void ReadExactly(long offset, Span<byte> buffer)
    {
        if (offset < 0 || offset > Length || buffer.Length > Length - offset)
            throw new PstFormatException($"The file is damaged: it refers to {buffer.Length} bytes beyond its end", offset);
        int done = 0;
        while (done < buffer.Length)
        {
            int n = ReadAt(offset + done, buffer.Slice(done));
            if (n <= 0)
                throw new PstFormatException("The file became shorter while it was read", offset + done);
            done += n;
        }
    }

    /// <summary>Reads up to <c>buffer.Length</c> bytes from <paramref name="offset"/>; fewer only at the end of the file.</summary>
    public int ReadAtMost(long offset, Span<byte> buffer)
    {
        int wanted = (int)Math.Min(buffer.Length, Math.Max(0, Length - offset));
        int done = 0;
        while (done < wanted)
        {
            int n = ReadAt(offset + done, buffer.Slice(done, wanted - done));
            if (n <= 0)
                break;
            done += n;
        }
        return done;
    }

    protected abstract int ReadAt(long offset, Span<byte> buffer);

    public abstract void Dispose();

    private sealed class FileSource : PstSource
    {
        private readonly SafeFileHandle _handle;

        public FileSource(string path, FileShare share)
        {
            FilePath = Path.GetFullPath(path);
            _handle = File.OpenHandle(path, FileMode.Open, FileAccess.Read, share, FileOptions.RandomAccess);
            try
            {
                Length = RandomAccess.GetLength(_handle);
            }
            catch
            {
                _handle.Dispose();
                throw;
            }
        }

        public override long Length { get; }

        public override string? FilePath { get; }

        protected override int ReadAt(long offset, Span<byte> buffer) => RandomAccess.Read(_handle, buffer, offset);

        public override void Dispose() => _handle.Dispose();
    }

    private sealed class HandleSource : PstSource
    {
        private readonly SafeFileHandle _handle;

        public HandleSource(SafeFileHandle handle, string path)
        {
            _handle = handle;
            FilePath = Path.GetFullPath(path);
            Length = RandomAccess.GetLength(handle);
        }

        public override long Length { get; }

        public override string? FilePath { get; }

        protected override int ReadAt(long offset, Span<byte> buffer) => RandomAccess.Read(_handle, buffer, offset);

        public override void Dispose()
        {
        }
    }

    private sealed class StreamSource : PstSource
    {
        private readonly Stream _stream;
        private readonly bool _leaveOpen;

        public StreamSource(Stream stream, bool leaveOpen)
        {
            if (stream == null) throw new ArgumentNullException(nameof(stream));
            if (!stream.CanRead || !stream.CanSeek)
                throw new ArgumentException("The stream must be readable and seekable.", nameof(stream));
            _stream = stream;
            _leaveOpen = leaveOpen;
            Length = stream.Length;
        }

        public override long Length { get; }

        protected override int ReadAt(long offset, Span<byte> buffer)
        {
            lock (_stream)
            {
                _stream.Position = offset;
                return _stream.Read(buffer);
            }
        }

        public override void Dispose()
        {
            if (!_leaveOpen)
                _stream.Dispose();
        }
    }
}

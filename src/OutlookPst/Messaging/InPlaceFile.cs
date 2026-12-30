using System;
using System.IO;
using System.Threading;
using Microsoft.Win32.SafeHandles;
using OutlookPst.Foundation;
using OutlookPst.Ndb;

namespace OutlookPst.Messaging;

/// <summary>A file changed in place: the file as it is read, and the change written into it.</summary>
internal sealed class InPlaceFile : IDisposable
{
    private readonly SafeFileHandle _handle;
    private readonly UpdateTarget _target;

    private InPlaceFile(string path, SafeFileHandle handle, PstFile file, UpdateTarget target, NdbUpdater updater)
    {
        Path = path;
        _handle = handle;
        File = file;
        _target = target;
        Updater = updater;
    }

    public string Path { get; }
    public PstFile File { get; }
    public NdbUpdater Updater { get; }

    public static InPlaceFile Open(string path, Func<SafeFileHandle, UpdateTarget> openTarget, bool verifyReferenceCounts = false)
    {
        var handle = System.IO.File.OpenHandle(path, FileMode.Open, FileAccess.ReadWrite, FileShare.Read);
        PstFile? file = null;
        UpdateTarget? target = null;
        try
        {
            file = PstFile.Open(handle, path);
            target = openTarget(handle);
            return new InPlaceFile(path, handle, file, target, new NdbUpdater(file.Nodes, target, verifyReferenceCounts));
        }
        catch
        {
            target?.Dispose();
            file?.Dispose();
            handle.Dispose();
            throw;
        }
    }

    public void Dispose()
    {
        if (Interlocked.Exchange(ref _disposed, 1) == 1) return;
        File.Dispose();
        _target.Dispose();
        _handle.Dispose();
    }

    private int _disposed;
}


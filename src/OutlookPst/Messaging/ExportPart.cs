using System;
using System.IO;
using System.Threading;
using OutlookPst.Foundation;
using OutlookPst.Ndb;

namespace OutlookPst.Messaging;

/// <summary>
/// A part of an export while it is written: its store, and what that is written to. It ends in one of two ways: it is
/// completed and closed, or given up.
/// </summary>
internal abstract class ExportPart(int index, string name, StoreWriter store)
{
    private volatile bool _open = true;
    private volatile bool _completed;
    private int _released;

    /// <summary>The number of the part, from 1 on.</summary>
    public int Index { get; } = index;

    /// <summary>The file the part is in, or what stands for it.</summary>
    public string Name { get; } = name;

    public StoreWriter Store { get; } = store;

    /// <summary>How many items were written to it.</summary>
    public long Items { get; set; }

    /// <summary>True when a folder was asked for by name, without an item.</summary>
    public bool HasFoldersAskedFor { get; set; }

    /// <summary>
    /// True when the store is the copy of a file or the file changed, not a new one: it holds what the source holds, and
    /// its folders are found by the node IDs they have there.
    /// </summary>
    public bool HoldsSource => Store is ChangedStoreWriter;

    /// <summary>True until the store is completed or the part given up: what is written to it still counts.</summary>
    public bool IsOpen => _open;

    /// <summary>True when the store is completed, and the part whole.</summary>
    private protected bool IsCompleted => _completed;

    /// <summary>How far the part reaches so far.</summary>
    public abstract long Position { get; }

    /// <summary>Completes the store. The part still has to be closed.</summary>
    public PstHeader Complete()
    {
        var header = Store.Complete();
        _completed = true;
        _open = false;
        return header;
    }

    /// <summary>Closes a part that is completed. When this fails, the part is whole all the same.</summary>
    public void Close()
    {
        CloseOutput();
        Interlocked.Exchange(ref _released, 1);
    }

    /// <summary>
    /// Lets go of a part that is not to be finished: a new file is removed again, a change in place is given up and the
    /// file stays what it was. A part that is completed stays; nothing happens to one that is closed or given up already.
    /// </summary>
    public void GiveUp()
    {
        if (Interlocked.Exchange(ref _released, 1) == 1) return;
        _open = false;
        try
        {
            Store.Dispose();
        }
        finally
        {
            ReleaseOutput();
        }
    }

    private protected abstract void CloseOutput();

    private protected abstract void ReleaseOutput();
}

/// <summary>A part in a file of its own.</summary>
internal sealed class FilePart(int index, string name, StoreWriter store, PstOutputStream output) : ExportPart(index, name, store)
{
    private readonly PstOutputStream _output = output;

    public override long Position => _output.Position;

    private protected override void CloseOutput()
    {
        _output.FlushToDisk();
        _output.Dispose();
    }

    // One whose store was completed is whole even if closing it failed, and stays.
    private protected override void ReleaseOutput()
    {
        if (IsCompleted) _output.Dispose();
        else Discard(_output, Name);
    }

    /// <summary>
    /// Closes and removes the file of a part that was not completed. That its last bytes could not be written (a full
    /// disk) does not matter then.
    /// </summary>
    public static void Discard(PstOutputStream output, string name)
    {
        try
        {
            output.Dispose();
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            // Removed below.
        }
        finally
        {
            PartFiles.DeleteUnfinished(name);
        }
    }
}

/// <summary>The part in a stream of the caller, who keeps it: it is neither closed nor removed.</summary>
internal sealed class StreamPart(StoreWriter store, PstOutputStream output) : ExportPart(1, "(stream)", store)
{
    private readonly PstOutputStream _output = output;

    public override long Position => _output.Position;

    private protected override void CloseOutput()
    {
    }

    private protected override void ReleaseOutput()
    {
    }
}

/// <summary>The file that is changed where it lies.</summary>
internal sealed class InPlacePart(StoreWriter store, InPlaceFile file) : ExportPart(1, file.Path, store)
{
    private readonly InPlaceFile _file = file;

    public override long Position => _file.Updater.FileEnd;

    private protected override void CloseOutput() => _file.Dispose(); // committed: the change is on the disk

    private protected override void ReleaseOutput() => Discard(_file);

    /// <summary>Gives up a change that was not committed, and closes the file.</summary>
    public static void Discard(InPlaceFile file)
    {
        try
        {
            file.Updater.Abort();
        }
        finally
        {
            file.Dispose();
        }
    }
}

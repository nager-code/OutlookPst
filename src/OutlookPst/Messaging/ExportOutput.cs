using System;
using OutlookPst.Foundation;
using OutlookPst.Ndb;

namespace OutlookPst.Messaging;

/// <summary>
/// Where an export goes: into files, one per part (<see cref="FilesOutput"/>), into a stream of the caller
/// (<see cref="StreamOutput"/>), or into a file that is changed where it lies (<see cref="InPlaceOutput"/>).
/// </summary>
internal abstract class ExportOutput
{
    /// <summary>Whether a further part can follow when one is full.</summary>
    public virtual bool CanRoll => false;

    /// <summary>Begins the N-th part, from 1 on. When that fails, nothing of the part is left.</summary>
    public abstract ExportPart Begin(int index, StoreSettings settings);
}

/// <summary>Writes each part into a file of its own.</summary>
/// <param name="open">Opens the file of the N-th part.</param>
/// <param name="nameOf">The file of the N-th part.</param>
/// <param name="beginFirst">Begins the store of the first part when that is not a new one, as in a copy.</param>
internal sealed class FilesOutput(Func<int, PstOutputStream> open, Func<int, string> nameOf,
    Func<PstOutputStream, StoreSettings, StoreWriter>? beginFirst = null) : ExportOutput
{
    public override bool CanRoll => true;

    public override ExportPart Begin(int index, StoreSettings settings)
    {
        var output = open(index);
        try
        {
            var store = index == 1 && beginFirst != null ? beginFirst(output, settings) : StoreWriter.Create(output, settings);
            return new FilePart(index, nameOf(index), store, output);
        }
        catch
        {
            // Only a file this export opened is removed: one it could not open may be the source of a copy.
            FilePart.Discard(output, nameOf(index));
            throw;
        }
    }
}

/// <summary>Writes the only part into a stream, which stays the caller's: it is neither closed nor removed.</summary>
internal sealed class StreamOutput(PstOutputStream stream) : ExportOutput
{
    public override ExportPart Begin(int index, StoreSettings settings) =>
        index == 1
            ? new StreamPart(StoreWriter.Create(stream, settings), stream)
            : throw new InvalidOperationException("Caller-owned output cannot be split.");
}

/// <summary>Changes a file where it lies.</summary>
/// <param name="open">Opens the file.</param>
/// <param name="options">What changes in it.</param>
internal sealed class InPlaceOutput(Func<InPlaceFile> open, PstUpdateOptions? options) : ExportOutput
{
    public override ExportPart Begin(int index, StoreSettings settings)
    {
        if (index != 1) throw new InvalidOperationException("A file changed in place does not roll into further parts.");
        var file = open();
        try
        {
            return new InPlacePart(StoreWriter.Update(file.File, file.Updater, options, settings), file);
        }
        catch
        {
            InPlacePart.Discard(file);
            throw;
        }
    }
}

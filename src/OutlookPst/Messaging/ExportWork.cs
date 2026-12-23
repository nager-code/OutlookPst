using System.Threading.Tasks;

namespace OutlookPst.Messaging;

/// <summary>What a caller of <see cref="PstExportSession"/> hands to its writer, which does it in the order given.</summary>
internal abstract record ExportWork
{
    // Closed: the kinds of work are those below.
    private ExportWork()
    {
    }

    /// <summary>Write a message to a folder; the class is for a folder made for it.</summary>
    internal sealed record AddItem(string FolderPath, MessageItem Item, string? ContainerClass) : ExportWork;

    /// <summary>Make a folder, or give one that is empty a class.</summary>
    internal sealed record EnsureFolder(string FolderPath, string? ContainerClass) : ExportWork;

    /// <summary>Give a folder the role of a standard folder.</summary>
    internal sealed record AssignRole(string FolderPath, SpecialFolder Kind) : ExportWork;

    /// <summary>
    /// Seal the current part. <paramref name="Sealed"/> is completed with the part, or with null when nothing was
    /// added since the last one.
    /// </summary>
    internal sealed record Checkpoint(TaskCompletionSource<PstPart?> Sealed) : ExportWork;
}

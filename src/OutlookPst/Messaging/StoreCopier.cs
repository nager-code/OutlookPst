using System.Linq;
using OutlookPst.Foundation;
using OutlookPst.Ndb;

namespace OutlookPst.Messaging;

/// <summary>Writes a copy of a file, with changes, into a new one.</summary>
internal sealed class StoreCopier : ChangedStoreWriter
{
    private readonly NdbWriter _writer;
    // What writing the folders of the source again takes, at most.
    private readonly long _folderBytes;

    public StoreCopier(ChangePlan plan, PstOutputStream output, PstCopyOptions options, StoreSettings settings)
        : this(plan, WriterFor(plan, output, settings), options, settings)
    {
    }

    private StoreCopier(ChangePlan plan, NdbWriter writer, PstCopyOptions options, StoreSettings settings)
        : base(plan, writer, new NodeCopier(plan.Source.Nodes, writer), options, settings)
    {
        _writer = writer;
        _folderBytes = plan.RemainingFolders.Sum(folder => StoreSize.OfCopiedFolder(plan.Source.Nodes, folder));
    }

    private static NdbWriter WriterFor(ChangePlan plan, PstOutputStream output, StoreSettings settings)
    {
        var writer = new NdbWriter(output, settings.RegionLimit);
        writer.ReserveNids(plan.Source.Header.Rgnid);
        return writer;
    }

    public override long BytesToComplete() => BytesToComplete(_writer, _folderBytes);

    private protected override PstHeader CompleteStore()
    {
        // What completes the store may use the space kept for it past the regions the items may fill.
        _writer.BeginCompletion();
        WriteFoldersAndStore();
        return _writer.Finalize();
    }
}

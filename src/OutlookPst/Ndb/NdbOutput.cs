using OutlookPst.Foundation;

namespace OutlookPst.Ndb;

/// <summary>
/// Where the blocks and nodes of a store are written: a new file (<see cref="NdbWriter"/>), or a file changed in
/// place (<see cref="NdbUpdater"/>). The builders of data trees, subnode trees and copied nodes write through it.
/// </summary>
internal abstract class NdbOutput
{
    private protected NdbOutput()
    {
    }

    /// <summary>Writes a block and returns its ID. Internal blocks are the lists above data and subnodes.</summary>
    public abstract Bid AddBlock(byte[] data, bool isInternal = false);

    /// <summary>Adds a node, or gives a node the file has new data, subnodes or parent.</summary>
    public abstract void AddNode(Nid nid, Bid bidData, Bid bidSub, Nid nidParent);

    /// <summary>
    /// Records the current state, to return to if what is written next has to be undone. Only the mark made last
    /// is sure to be good: an output may let go of the marks before it.
    /// </summary>
    public abstract NdbMark CreateMark();

    /// <summary>Undoes everything written since <paramref name="mark"/>.</summary>
    public abstract void RollbackTo(NdbMark mark);
}

/// <summary>A state of an <see cref="NdbOutput"/> to return to (see <see cref="NdbOutput.RollbackTo"/>).</summary>
internal readonly struct NdbMark
{
    internal NdbMark(object state) => State = state;

    internal object? State { get; }
}

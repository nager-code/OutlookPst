using System;
using System.Buffers.Binary;
using System.Collections.Generic;
using OutlookPst.Foundation;

namespace OutlookPst.Ndb;

/// <summary>
/// Changes the node database of a Unicode PST in place (MS-PST 2.6.1): new blocks go to space that was free when the
/// change began, or to regions added at the end of the file; the node and block B-trees get new pages where they
/// change; blocks no longer referred to are given up. Nothing the file as it was uses is written over, so until
/// <see cref="Commit"/> writes the new header, the file still is what it was.
/// </summary>
/// <remarks>
/// <para><see cref="Commit"/> writes in this order, waiting for the disk after each step: the header marked as having
/// allocation maps that are not valid (<c>fAMapValid</c> 0, MS-PST 2.6.1.3.7); the maps with the space taken marked as
/// used; the header with the new B-trees; the maps with the space given up marked as free; the header with the maps
/// marked valid again. A crash at any point leaves the old or the new file, at most with space marked as used that
/// nothing uses, which the next change takes back when it rebuilds the maps.</para>
/// <para>Maps the header calls valid are held against what the B-trees use before anything is written
/// (<see cref="SpaceMap"/>): space a wrong map calls free is not taken, and the header is left saying the maps are not
/// valid, so that they are made anew.</para>
/// <para>Reference counts follow MS-PST 2.6.1.1.7: a block referred to once counts 2, and is given up when its count
/// drops below 2; the blocks it lists lose a reference then. The counts are taken from the file, which a damaged file
/// keeps too low: a block that loses a reference would be given up while another node still names it. With
/// <c>verifyReferenceCounts</c>, the references to every block are counted before anything is written, and a block the
/// file counts too few for is taken, and written, with the count it should have.</para>
/// </remarks>
internal sealed class NdbUpdater : NdbOutput
{
    private const int OneReference = NdbFormat.DefaultRefCount; // a block referred to once counts 2
    private const long DensityListOffset = 0x4200;

    private enum NodeState { Kept, Written, Deleted }

    private sealed class NodeChange
    {
        public NodeEntry? Old;
        public NodeState State;
        public NbtLeafEntry New;
    }

    private sealed class NewBlock
    {
        public NewBlock(Bid bid, long offset, int size, int span, byte[]? listData)
        {
            Bid = bid;
            Offset = offset;
            Size = size;
            Span = span;
            ListData = listData;
        }

        public readonly Bid Bid;
        public readonly long Offset;
        public readonly int Size, Span;
        // An internal block keeps its data, so the blocks it lists can lose their reference when it is given up.
        public readonly byte[]? ListData;
    }

    private enum UndoKind { Block, Reference, Node, KeptAsIs }

    private readonly struct Undo
    {
        public Undo(UndoKind kind, ulong key, int delta = 0, NodeChange? before = null, bool existed = false)
        {
            Kind = kind;
            Key = key;
            Delta = delta;
            Before = before;
            Existed = existed;
        }

        public readonly UndoKind Kind;
        public readonly ulong Key;
        public readonly int Delta;
        public readonly NodeChange? Before;
        public readonly bool Existed;
    }

    private enum Phase { Open, Committed, Failed }

    private readonly NdbReader _reader;
    private readonly UpdateTarget _target;
    private readonly PstHeader _header;
    private readonly byte[] _headerImage;
    private readonly long _initialLength;
    private readonly SpaceMap _space;
    // The blocks the file counts too few references for, with the counts they should have; null when not counted.
    private readonly Dictionary<ulong, (BlockEntry Entry, int Count)>? _tooLow;
    private readonly Dictionary<ulong, NewBlock> _newBlocks = new Dictionary<ulong, NewBlock>();
    private readonly Dictionary<ulong, int> _references = new Dictionary<ulong, int>();
    // The nodes this change writes, deletes or gives another parent. A node that stays as it is, which in a large
    // file is nearly every node, is only noted in _keptAsIs.
    private readonly Dictionary<uint, NodeChange> _nodes = new Dictionary<uint, NodeChange>();
    private readonly NidSet _keptAsIs = new NidSet();
    // What was done since the last mark, to undo it; nothing is noted before the first mark.
    private readonly List<Undo> _undo = new List<Undo>();
    private int _markSerial;
    private readonly uint[] _rgnid;
    private ulong _nextBlockBid;
    private ulong _nextPageBid;
    private uint _unique;
    private Phase _phase;
    // How far a commit got: the header marked as having maps that are not valid, the maps changed, the new header
    // begun, the new header on the disk. The first three are set before their step begins.
    private bool _marked, _taken, _switching, _switched;

    internal NdbUpdater(NdbReader reader, UpdateTarget target, bool verifyReferenceCounts = false)
    {
        _reader = reader ?? throw new ArgumentNullException(nameof(reader));
        _target = target ?? throw new ArgumentNullException(nameof(target));
        _header = reader.Header;
        if (_header.Format != PstFormat.Unicode)
            throw new NotSupportedException($"Only a Unicode PST (Outlook 2003 and later) can be changed in place; this file has the {_header.Format} format.");
        if (_header.IsOst)
            throw new NotSupportedException("An OST file cannot be changed: it is the offline copy of a mailbox, which Outlook keeps in step with the server.");

        _headerImage = new byte[PstConstants.HeaderSize];
        reader.ReadRaw(0, _headerImage);
        _rgnid = (uint[])_header.Rgnid.Clone();
        _nextBlockBid = NextBlockBid(reader, _header);
        _nextPageBid = _header.BidNextP;
        _unique = _header.DwUnique;

        // A change that stopped halfway may have left the file longer than its header says; that part is not used,
        // and the commit cuts it off.
        _initialLength = target.Length;
        if (_initialLength < (long)_header.IbFileEof)
            throw new PstFormatException($"The file is damaged: it is {_initialLength:N0} bytes long, its header says {_header.IbFileEof:N0}.");
        _space = new SpaceMap(reader);
        if (verifyReferenceCounts) _tooLow = CountReferences(reader);
    }

    /// <summary>The blocks the file counts fewer references for than refer to them; empty unless they were counted.</summary>
    internal int BlocksCountedTooLow => _tooLow?.Count ?? 0;

    // Counts the references to every block, from the nodes and from the blocks that list blocks, and notes each
    // block the file counts fewer for, with the count it should have. A list that cannot be read counts nothing, so
    // the count of a block is only ever raised: a count too high keeps a block that nothing uses, which wastes space;
    // one too low gives up a block that is in use, which loses data.
    private static Dictionary<ulong, (BlockEntry Entry, int Count)> CountReferences(NdbReader reader)
    {
        var references = new Dictionary<ulong, int>();
        void Refer(ulong bid)
        {
            if (bid == 0) return;
            ulong key = bid & ~Bid.ReservedMask;
            references[key] = references.TryGetValue(key, out int n) ? n + 1 : 1;
        }

        foreach (var node in reader.EnumerateNodes())
        {
            Refer(node.DataBid.Value);
            Refer(node.SubnodeBid.Value);
        }
        foreach (var block in reader.EnumerateBlocks())
        {
            if (!block.Bid.IsInternal) continue;
            byte[] data;
            try
            {
                data = reader.ReadBlock(block);
            }
            catch (PstFormatException)
            {
                continue;
            }
            foreach (ulong child in ListedIn(data)) Refer(child);
        }

        var tooLow = new Dictionary<ulong, (BlockEntry, int)>();
        foreach (var block in reader.EnumerateBlocks())
        {
            if (!references.TryGetValue(Key(block.Bid), out int n)) continue;
            int count = Math.Min(n + 1, ushort.MaxValue); // a block referred to n times counts n + 1
            if (block.RefCount < count) tooLow[Key(block.Bid)] = (block, count);
        }
        return tooLow;
    }

    // The count of a block of the file to start from: the file's, or the one counted when it is higher.
    private int CountOf(BlockEntry entry) =>
        _tooLow != null && _tooLow.TryGetValue(Key(entry.Bid), out var counted) ? counted.Count : entry.RefCount;

    // The header counts the block IDs given out (bidNextB), but a counter that lags behind the blocks of the file,
    // in a file that is damaged or was written by a program that does not keep it, would give a new block the ID of
    // one the file has, and the new block would take its place in the block B-tree. So the IDs go on after the
    // largest the tree holds. The two lowest bits of an ID are flags, not part of the count.
    private static ulong NextBlockBid(NdbReader reader, PstHeader header)
    {
        const ulong flags = 0x3;
        ulong next = header.BidNextB & ~flags;
        if (reader.LastKey(header.BrefBbt, PageType.Bbt) is { } last)
        {
            if (last >= ulong.MaxValue - 0xFFFF)
                throw new PstFormatException($"The file is damaged: it has a block with the ID 0x{last:X}, after which none is left.");
            next = Math.Max(next, (last & ~flags) + 4);
        }
        return next;
    }

    /// <summary>True when the allocation maps of the file were not valid and are made anew from its B-trees.</summary>
    public bool RebuildsAllocationMaps => _space.Rebuilt;

    // ---------------------------------------------------------------------------------------------------------------
    // Blocks and nodes

    /// <inheritdoc/>
    public override Bid AddBlock(byte[] data, bool isInternal = false)
    {
        if (data == null) throw new ArgumentNullException(nameof(data));
        CheckOpen();
        if (data.Length > PstConstants.MaxBlockDataSize)
            throw new ArgumentException($"A block holds at most {PstConstants.MaxBlockDataSize} bytes.", nameof(data));

        var bid = new Bid(isInternal ? _nextBlockBid | Bid.InternalMask : _nextBlockBid);
        _nextBlockBid += 4;
        byte[] stored = data;
        if (!isInternal && _header.Encoding != BlockEncoding.None)
        {
            stored = (byte[])data.Clone();
            BlockCodec.Encode(stored, _header.Encoding, bid.Value);
        }
        int span = NdbFormat.TotalBlockSize(stored.Length);
        long offset = _space.Allocate(span, page: false);
        var block = new Block(bid, stored) { Ib = offset };
        try
        {
            _target.Write(offset, BlockSerializer.Serialize(block));
        }
        catch
        {
            // The block is not in the file, and nothing knows of it yet: its space is free again.
            _space.ReleaseNow(offset, span);
            throw;
        }
        _newBlocks[Key(bid)] = new NewBlock(bid, offset, stored.Length, span, isInternal ? (byte[])data.Clone() : null);
        Note(new Undo(UndoKind.Block, Key(bid)));
        return bid;
    }

    /// <inheritdoc/>
    /// <remarks>
    /// A node the file has gives up the blocks it referred to. Blocks the new entry shares with the old one, or with
    /// another node, must have been referred to again with <see cref="AddReference"/>.
    /// </remarks>
    public override void AddNode(Nid nid, Bid bidData, Bid bidSub, Nid nidParent)
    {
        CheckOpen();
        var change = Change(nid, null);
        Remember(nid, change);
        ReleaseCurrent(change);
        change.State = NodeState.Written;
        change.New = new NbtLeafEntry(nid, bidData, bidSub, nidParent);
        uint type = (uint)nid.Type;
        if (type < 32 && nid.Index >= _rgnid[type]) _rgnid[type] = nid.Index + 1;
    }

    /// <summary>Keeps a node of the file as it is, under <paramref name="parent"/>.</summary>
    public void KeepNode(NodeEntry node, Nid parent)
    {
        CheckOpen();
        if (parent == node.ParentNid && !_nodes.ContainsKey(node.Nid.Value))
        {
            // Nothing of the node changes: that it was kept is all there is to know of it.
            if (_keptAsIs.Add(node.Nid.Value)) Note(new Undo(UndoKind.KeptAsIs, node.Nid.Value));
            return;
        }
        var change = Change(node.Nid, node);
        if (change.State != NodeState.Kept)
            throw new InvalidOperationException($"Node {node.Nid} was written or deleted in this change, so it cannot be kept.");
        Remember(node.Nid, change);
        change.New = new NbtLeafEntry(node.Nid, node.DataBid, node.SubnodeBid, parent);
    }

    /// <summary>Deletes a node of the file; the blocks it referred to lose a reference.</summary>
    public void DeleteNode(Nid nid)
    {
        CheckOpen();
        Delete(nid, null);
    }

    /// <summary>Deletes the nodes of <paramref name="nodes"/> this change neither kept, wrote nor deleted.</summary>
    public void DeleteUntouched(IEnumerable<NodeEntry> nodes)
    {
        if (nodes == null) throw new ArgumentNullException(nameof(nodes));
        CheckOpen();
        foreach (var node in nodes)
            if (!_nodes.ContainsKey(node.Nid.Value) && !_keptAsIs.Contains(node.Nid.Value))
                Delete(node.Nid, node);
    }

    private void Delete(Nid nid, NodeEntry? known)
    {
        var change = Change(nid, known);
        if (change.State == NodeState.Deleted) return;
        Remember(nid, change);
        ReleaseCurrent(change);
        change.State = NodeState.Deleted;
    }

    /// <summary>Records one more reference to a block, as when a new node or list refers to a block of the file.</summary>
    public void AddReference(Bid bid)
    {
        CheckOpen();
        Reference(bid, +1);
    }

    private void Reference(Bid bid, int delta)
    {
        if (bid.Value == 0) return;
        ulong key = Key(bid);
        _references[key] = _references.TryGetValue(key, out int current) ? current + delta : delta;
        Note(new Undo(UndoKind.Reference, key, delta));
    }

    // The node as this change has it; a node of the file is looked up the first time.
    private NodeChange Change(Nid nid, NodeEntry? known)
    {
        if (_nodes.TryGetValue(nid.Value, out var change)) return change;
        NodeEntry? old = known;
        if (old == null && _reader.TryFindNode(nid, out var found)) old = found;
        change = new NodeChange { Old = old, State = NodeState.Kept };
        if (old is { } o) change.New = new NbtLeafEntry(o.Nid, o.DataBid, o.SubnodeBid, o.ParentNid);
        return change;
    }

    // Records the node as it was before this step, for RollbackTo, and makes the change the current one.
    private void Remember(Nid nid, NodeChange change)
    {
        bool existed = _nodes.TryGetValue(nid.Value, out var before);
        if (_markSerial > 0)
            Note(new Undo(UndoKind.Node, nid.Value, before: existed ? Copy(before!) : null, existed: existed));
        _nodes[nid.Value] = change;
    }

    // Notes a step for RollbackTo. Before the first mark there is nothing to go back to.
    private void Note(Undo undo)
    {
        if (_markSerial > 0) _undo.Add(undo);
    }

    private static NodeChange Copy(NodeChange change) =>
        new NodeChange { Old = change.Old, State = change.State, New = change.New };

    // The blocks a node refers to now lose that reference: those of the file, or those written for it in this change.
    private void ReleaseCurrent(NodeChange change)
    {
        if (change.State == NodeState.Deleted) return;
        if (change.State == NodeState.Kept && change.Old == null) return;
        Reference(change.New.BidData, -1);
        Reference(change.New.BidSub, -1);
    }

    // ---------------------------------------------------------------------------------------------------------------
    // Marks

    /// <inheritdoc/>
    /// <remarks>
    /// Only the mark made last can be gone back to: a new mark lets go of what was noted for the one before it.
    /// A change of a large file takes very many steps, and what is noted for them would otherwise stay until the
    /// change ends.
    /// </remarks>
    public override NdbMark CreateMark()
    {
        CheckOpen();
        _undo.Clear();
        return new NdbMark(new UpdateMark(this, ++_markSerial));
    }

    private sealed class UpdateMark
    {
        public UpdateMark(NdbUpdater owner, int serial)
        {
            Owner = owner;
            Serial = serial;
        }

        public readonly NdbUpdater Owner;
        public readonly int Serial;
    }

    /// <inheritdoc/>
    public override void RollbackTo(NdbMark mark)
    {
        if (mark.State is not UpdateMark m || m.Owner != this)
            throw new ArgumentException("The mark is not one of this updater.", nameof(mark));
        CheckOpen();
        if (m.Serial != _markSerial)
            throw new InvalidOperationException("Another mark was made since: only the mark made last can be gone back to.");
        for (int i = _undo.Count - 1; i >= 0; i--)
        {
            var undo = _undo[i];
            switch (undo.Kind)
            {
                case UndoKind.Block:
                    if (_newBlocks.Remove(undo.Key, out var block)) _space.ReleaseNow(block.Offset, block.Span);
                    break;
                case UndoKind.Reference:
                    _references[undo.Key] -= undo.Delta;
                    break;
                case UndoKind.Node:
                    if (undo.Existed) _nodes[(uint)undo.Key] = undo.Before!;
                    else _nodes.Remove((uint)undo.Key);
                    break;
                case UndoKind.KeptAsIs:
                    _keptAsIs.Remove((uint)undo.Key);
                    break;
            }
        }
        _undo.Clear();
    }

    // A set of node IDs that takes a bit per ID where the IDs lie close together, as those of the messages of a
    // file do: a page of bits for every 512 indexes of a node type that has a member.
    private sealed class NidSet
    {
        private const int PageBits = 9;
        private readonly Dictionary<uint, ulong[]> _pages = new Dictionary<uint, ulong[]>();

        // An ID is a type in its 5 lowest bits and an index above them: the page is named by the type and the
        // index without its 9 lowest bits.
        private static uint Page(uint nid) => (nid >> (5 + PageBits) << 5) | (nid & 0x1F);
        private static int Bit(uint nid) => (int)((nid >> 5) & ((1u << PageBits) - 1));

        public bool Add(uint nid)
        {
            uint page = Page(nid);
            if (!_pages.TryGetValue(page, out var bits)) _pages[page] = bits = new ulong[(1 << PageBits) / 64];
            int bit = Bit(nid);
            ulong mask = 1UL << (bit & 63);
            if ((bits[bit >> 6] & mask) != 0) return false;
            bits[bit >> 6] |= mask;
            return true;
        }

        public bool Contains(uint nid)
        {
            int bit = Bit(nid);
            return _pages.TryGetValue(Page(nid), out var bits) && (bits[bit >> 6] & (1UL << (bit & 63))) != 0;
        }

        public void Remove(uint nid)
        {
            int bit = Bit(nid);
            if (_pages.TryGetValue(Page(nid), out var bits)) bits[bit >> 6] &= ~(1UL << (bit & 63));
        }
    }

    /// <summary>Where the file ends with what the change has written so far.</summary>
    internal long FileEnd => _space.FileEnd;

    // ---------------------------------------------------------------------------------------------------------------
    // Commit

    /// <summary>
    /// Writes the change into the file: the B-trees, the allocation maps and the header, in an order that keeps the
    /// file whole if it stops at any point. Returns the new header; a change that changes nothing writes nothing.
    /// Once the header with the new B-trees is on the disk, the change counts as made: a failure after that leaves the
    /// maps marked as not valid (<see cref="PstHeader.AMapValid"/> 0 in the header returned) and is not thrown.
    /// </summary>
    public PstHeader Commit()
    {
        CheckOpen();
        try
        {
            var header = CommitCore();
            _phase = Phase.Committed;
            return header;
        }
        catch
        {
            Abort();
            throw;
        }
    }

    /// <summary>
    /// Gives up a change that was not committed: the file keeps what it was, and what was written for the change
    /// lies in space the file does not use.
    /// </summary>
    public void Abort()
    {
        if (_phase != Phase.Open) return;
        _phase = Phase.Failed;
        if (_switched) return; // the new header is written: the change is in the file, only the maps lag behind
        try
        {
            if (_switching)
            {
                // The new header may be in the file, in whole or in part, and it names pages beyond the old end of
                // the file. The old header goes back first, and only when it is on the disk is the file cut; when it
                // cannot be written, the file keeps its length, with which the old and the new header both hold.
                // The maps have changed, so a header that called them valid says so no longer.
                if (_header.AMapValid != 0) WriteHeader(_header.BrefNbt, _header.BrefBbt, valid: false, old: true);
                else _target.Write(0, _headerImage);
                _target.Flush();
            }
            else if (_marked && !_taken)
            {
                _target.Write(0, _headerImage);
            }
            _target.SetLength(_initialLength);
            _target.Flush();
        }
        catch (Exception)
        {
            // The file still describes itself as it was; what is left over lies beyond its end or in free space.
        }
    }

    private PstHeader CommitCore()
    {
        var blockChanges = new SortedDictionary<ulong, byte[]?>();
        ResolveReferences(blockChanges);

        var nodeChanges = new SortedDictionary<ulong, byte[]?>();
        foreach (var (nid, change) in _nodes)
        {
            switch (change.State)
            {
                case NodeState.Kept:
                    if (change.Old is { } old && old.ParentNid != change.New.NidParent)
                        nodeChanges[nid] = BTreeUpdater.NodeEntry(old.Nid, old.DataBid, old.SubnodeBid, change.New.NidParent);
                    break;
                case NodeState.Written:
                    var e = change.New;
                    nodeChanges[nid] = BTreeUpdater.NodeEntry(e.Nid, e.BidData, e.BidSub, e.NidParent);
                    break;
                case NodeState.Deleted:
                    if (change.Old != null) nodeChanges[nid] = null;
                    break;
            }
        }
        if (nodeChanges.Count == 0 && blockChanges.Count == 0 && !_space.HasChanges)
            return _header;

        Bref NewPage()
        {
            long offset = _space.Allocate(PstConstants.PageSize, page: true);
            return new Bref(new Bid(_nextPageBid++), (ulong)offset);
        }
        void ReleasePage(long offset) => _space.Release(offset, PstConstants.PageSize);
        void Write(long offset, byte[] page) => _target.Write(offset, page);

        var nbt = new BTreeUpdater(_reader, PageType.Nbt, NewPage, ReleasePage, Write)
            .Update(_header.BrefNbt, ToList(nodeChanges));
        var bbt = new BTreeUpdater(_reader, PageType.Bbt, NewPage, ReleasePage, Write)
            .Update(_header.BrefBbt, ToList(blockChanges));

        // 1. The maps are about to change: the header says they cannot be trusted until the change is done.
        // Each step is noted before it begins: a step that fails half way has touched the file, and Abort must know.
        if (_header.AMapValid != 0)
        {
            _marked = true;
            WriteHeader(_header.BrefNbt, _header.BrefBbt, valid: false, old: true);
            _target.Flush();
        }
        // 2. The space taken is marked as used, and the file is as long as its regions. The density list no longer
        // matches the maps; Outlook makes it anew.
        _taken = true;
        _space.WriteTaken(_target);
        InvalidateDensityList();
        _target.SetLength(_space.FileEnd);
        _target.Flush();
        // 3. The new header: from here on the file is the changed one.
        _switching = true;
        WriteHeader(nbt, bbt, valid: false, old: false);
        _target.Flush();
        _switched = true;
        // 4. The space the file no longer uses is marked free, and the maps are valid again; unless some of them called
        // space free that the file uses, when those this change did not touch may be as wrong and are made anew.
        // The change is in the file now. What fails from here on leaves only the maps behind, and the header on the
        // disk already says they are not valid: Outlook and the next change make them anew. The change has not failed,
        // and a caller told it had would make it again.
        try
        {
            _space.WriteReleased(_target);
            _target.Flush();
            var header = WriteHeader(nbt, bbt, valid: !_space.FoundWrongMaps, old: false);
            _target.Flush();
            return header;
        }
        catch (Exception)
        {
            // The last header may have been written in part, or not have reached the disk: the one that calls the
            // maps not valid goes in again. Only when that fails too is the file in doubt, and the caller hears of it.
            var header = WriteHeader(nbt, bbt, valid: false, old: false);
            _target.Flush();
            return header;
        }
    }

    private static List<(ulong Key, byte[]? Entry)> ToList(SortedDictionary<ulong, byte[]?> changes)
    {
        var list = new List<(ulong, byte[]?)>(changes.Count);
        foreach (var (key, entry) in changes) list.Add((key, entry));
        return list;
    }

    // Works out the reference count of every block whose references changed. A block whose count drops below 2 is
    // given up, and the blocks it lists lose a reference in turn. New blocks no node refers to are given back at once.
    private void ResolveReferences(SortedDictionary<ulong, byte[]?> changes)
    {
        var counts = new Dictionary<ulong, int>(_references);
        var given = new HashSet<ulong>();
        var known = new Dictionary<ulong, BlockEntry>();
        var pending = new Queue<ulong>();
        foreach (var (key, delta) in counts)
            if (delta != 0) pending.Enqueue(key);

        while (pending.Count > 0)
        {
            ulong key = pending.Dequeue();
            if (given.Contains(key)) continue;
            int count;
            if (_newBlocks.ContainsKey(key))
            {
                count = OneReference + counts[key];
            }
            else
            {
                if (!known.TryGetValue(key, out var entry))
                {
                    if (!_reader.TryFindBlock(new Bid(key), out entry)) continue; // not in the file: nothing to count
                    known[key] = entry;
                }
                count = CountOf(entry) + counts[key];
            }
            if (count >= OneReference) continue;
            given.Add(key);
            foreach (ulong child in Listed(key, known))
            {
                counts[child] = counts.TryGetValue(child, out int d) ? d - 1 : -1;
                pending.Enqueue(child);
            }
        }

        foreach (var (key, block) in _newBlocks)
        {
            if (given.Contains(key))
            {
                _space.ReleaseNow(block.Offset, block.Span);
                continue;
            }
            int count = OneReference + (counts.TryGetValue(key, out int d) ? d : 0);
            changes[key] = BTreeUpdater.BlockEntry(block.Bid, block.Offset, block.Size, Math.Min(count, ushort.MaxValue));
        }
        foreach (var (key, entry) in known)
        {
            if (given.Contains(key))
            {
                changes[key] = null;
                _space.Release(entry.Offset, NdbFormat.TotalBlockSize(entry.StoredSize));
                continue;
            }
            int count = CountOf(entry) + counts[key];
            if (count != entry.RefCount)
                changes[key] = BTreeUpdater.BlockEntry(entry.Bid, entry.Offset, entry.StoredSize, Math.Min(count, ushort.MaxValue));
        }

        // The counts that were too low are put right also where this change does not touch the block, so that a
        // later change, or Outlook, does not give it up while it is in use.
        if (_tooLow != null)
            foreach (var (key, (entry, count)) in _tooLow)
                if (!known.ContainsKey(key))
                    changes[key] = BTreeUpdater.BlockEntry(entry.Bid, entry.Offset, entry.StoredSize, count);
    }

    // The blocks an internal block lists: data blocks under an XBLOCK or XXBLOCK, the data and subnodes of an SLBLOCK,
    // the SLBLOCKs under an SIBLOCK. A list that cannot be read keeps what it lists: that space stays used.
    private IEnumerable<ulong> Listed(ulong key, Dictionary<ulong, BlockEntry> known)
    {
        if ((key & Bid.InternalMask) == 0) return Array.Empty<ulong>();
        byte[] data;
        try
        {
            data = _newBlocks.TryGetValue(key, out var block) ? block.ListData! : _reader.ReadBlock(known[key]);
        }
        catch (PstFormatException)
        {
            return Array.Empty<ulong>();
        }
        return ListedIn(data);
    }

    // The block IDs a list of blocks names, without their reserved bits.
    private static List<ulong> ListedIn(byte[] data)
    {
        var listed = new List<ulong>();
        if (data.Length < 8) return listed;
        int count = BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(2));
        void Add(int offset)
        {
            if (offset + 8 > data.Length) return;
            ulong bid = BinaryPrimitives.ReadUInt64LittleEndian(data.AsSpan(offset));
            if (bid != 0) listed.Add(bid & ~Bid.ReservedMask);
        }
        if (data[0] == 0x01)
        {
            for (int i = 0; i < count; i++) Add(8 + i * 8);
        }
        else if (data[0] == 0x02 && data[1] == 0)
        {
            for (int i = 0; i < count; i++)
            {
                Add(8 + i * 24 + 8);
                Add(8 + i * 24 + 16);
            }
        }
        else if (data[0] == 0x02 && data[1] == 1)
        {
            for (int i = 0; i < count; i++) Add(8 + i * 16 + 8);
        }
        return listed;
    }

    // The header as the file has it, with the fields this change sets; the fields this library does not know, which
    // Outlook uses for data of its own, stay as they are.
    private PstHeader WriteHeader(Bref nbt, Bref bbt, bool valid, bool old)
    {
        var image = (byte[])_headerImage.Clone();
        var span = image.AsSpan();
        _unique++;
        BinaryPrimitives.WriteUInt32LittleEndian(span.Slice(40), _unique);
        long eof = old ? _space.InitialFileEnd : _space.FileEnd;
        long amapLast = old ? (long)_header.IbAMapLast : _space.LastAMapOffset;
        long free = old ? (long)_header.CbAMapFree : _space.FreeBytes;
        if (!old)
        {
            BinaryPrimitives.WriteUInt64LittleEndian(span.Slice(32), _nextPageBid);
            for (int i = 0; i < 32; i++) BinaryPrimitives.WriteUInt32LittleEndian(span.Slice(44 + 4 * i), _rgnid[i]);
            BinaryPrimitives.WriteUInt64LittleEndian(span.Slice(184), (ulong)eof);
            BinaryPrimitives.WriteUInt64LittleEndian(span.Slice(192), (ulong)amapLast);
            BinaryPrimitives.WriteUInt64LittleEndian(span.Slice(200), (ulong)free);
            BinaryPrimitives.WriteUInt64LittleEndian(span.Slice(216), nbt.Bid.Value);
            BinaryPrimitives.WriteUInt64LittleEndian(span.Slice(224), nbt.Ib);
            BinaryPrimitives.WriteUInt64LittleEndian(span.Slice(232), bbt.Bid.Value);
            BinaryPrimitives.WriteUInt64LittleEndian(span.Slice(240), bbt.Ib);
            BinaryPrimitives.WriteUInt64LittleEndian(span.Slice(516), _nextBlockBid);
        }
        image[248] = valid ? (byte)0x02 : (byte)0x00;
        BinaryPrimitives.WriteUInt32LittleEndian(span.Slice(4), Crc.Compute(span.Slice(8, 471)));
        BinaryPrimitives.WriteUInt32LittleEndian(span.Slice(524), Crc.Compute(span.Slice(8, 516)));
        _target.Write(0, image);

        return new PstHeader
        {
            Format = _header.Format,
            Encoding = _header.Encoding,
            IsOst = _header.IsOst,
            Version = _header.Version,
            ClientVersion = _header.ClientVersion,
            BidNextB = old ? _header.BidNextB : _nextBlockBid,
            BidNextP = old ? _header.BidNextP : _nextPageBid,
            DwUnique = _unique,
            Rgnid = old ? (uint[])_header.Rgnid.Clone() : (uint[])_rgnid.Clone(),
            IbFileEof = (ulong)eof,
            IbAMapLast = (ulong)amapLast,
            CbAMapFree = (ulong)free,
            CbPMapFree = _header.CbPMapFree,
            BrefNbt = nbt,
            BrefBbt = bbt,
            AMapValid = image[248],
        };
    }

    // The density list (MS-PST 2.2.2.7.4) orders the allocation maps by their free space. A list that no longer
    // matches the maps would send Outlook to the wrong ones; without one, Outlook makes it anew from the maps.
    private void InvalidateDensityList()
    {
        var page = new byte[PstConstants.PageSize];
        _reader.ReadRaw(DensityListOffset, page);
        int t = NdbFormat.PageTrailerOffset;
        if (page[t] == (byte)PageType.DensityList || page[t + 1] == (byte)PageType.DensityList)
            _target.Write(DensityListOffset, new byte[PstConstants.PageSize]);
    }

    private static ulong Key(Bid bid) => bid.Value & ~Bid.ReservedMask;

    private void CheckOpen()
    {
        if (_phase != Phase.Open)
            throw new InvalidOperationException(_phase == Phase.Committed
                ? "The change has been committed."
                : "The change failed and was given up.");
    }
}

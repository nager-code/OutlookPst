using System;
using System.Buffers.Binary;
using System.Collections.Generic;
using OutlookPst.Foundation;

namespace OutlookPst.Ltp;

/// <summary>
/// Builds a Heap-on-Node (HN). MS-PST 2.3.1. The heap may span multiple data blocks, its pages, laid out as
/// <see cref="HeapPages"/> says: the first with an HNHDR, the pages 8, 136, … with an HNBITMAPHDR, the others
/// with an HNPAGEHDR, each with its own HNPAGEMAP, every page but the last a full block, and how full each one is
/// noted where the heap notes it. Items are addressed by <see cref="Hid"/> (heap index + block index) and MUST be
/// ≤ 3580 bytes; larger values belong in a subnode. <see cref="Build"/> returns one payload per block, which the
/// caller stages directly (single block) or as a data-tree (multiple).
/// </summary>
internal sealed class HeapOnNodeBuilder
{
    /// <summary>HNHDR block signature.</summary>
    public const byte HnSignature = 0xEC;
    /// <summary>bClientSig for a Property Context.</summary>
    public const byte ClientSigPc = 0xBC;
    /// <summary>bClientSig for a Table Context.</summary>
    public const byte ClientSigTc = 0x7C;
    /// <summary>bClientSig for a bare BTree-on-Heap.</summary>
    public const byte ClientSigBth = 0xB5;

    /// <summary>Maximum size of a single heap allocation (MS-PST 2.3.1 / "Allocating from the HN").</summary>
    public const int MaxItemSize = 3580;

    private sealed class BlockState
    {
        public readonly List<byte[]> Items = new List<byte[]>();
        public int ItemBytes;
    }

    /// <summary>The most blocks a heap can span: an HID names the block in 16 bits.</summary>
    public const int MaxBlocks = 0x10000;

    private readonly byte _clientSig;
    private readonly List<BlockState?> _blocks = new List<BlockState?> { new BlockState() };
    private readonly List<int> _levels = new List<int>(); // of the pages that are full, by index
    private readonly Action<int, byte[]>? _blockDone;

    /// <summary>Creates a heap builder for the given higher-level client type.</summary>
    public HeapOnNodeBuilder(byte clientSig) => _clientSig = clientSig;

    /// <summary>
    /// Creates a heap builder that hands every block on as soon as nothing more goes into it and its head is known,
    /// so that a heap of many blocks is never held as a whole. <paramref name="blockDone"/> gets the index of the
    /// block and its payload, not in the order of the blocks: a page that notes the fill levels of the 128 pages
    /// it starts (8, 136, …) waits until they are full, and the first page, which notes the user root, until
    /// <see cref="Finish"/>.
    /// </summary>
    internal HeapOnNodeBuilder(byte clientSig, Action<int, byte[]> blockDone)
    {
        _clientSig = clientSig;
        _blockDone = blockDone ?? throw new ArgumentNullException(nameof(blockDone));
    }

    /// <summary>The HID designated as the heap's user root (HNHDR.hidUserRoot).</summary>
    public Hid UserRoot { get; set; } = Hid.Null;

    /// <summary>True when the heap currently spans more than one block.</summary>
    public bool IsMultiBlock => _blocks.Count > 1;

    /// <summary>Appends a heap item and returns its HID (placed in the last block, or a new one when it has no room).</summary>
    public Hid Add(byte[] item)
    {
        if (item == null) throw new ArgumentNullException(nameof(item));
        if (item.Length == 0) throw new ArgumentException("Heap items must be non-empty.", nameof(item));
        if (item.Length > MaxItemSize)
            throw new ArgumentException($"Heap item {item.Length} exceeds max {MaxItemSize}; use a subnode.", nameof(item));

        int blockIndex = _blocks.Count - 1;
        var block = _blocks[blockIndex]!;
        if (block.Items.Count >= HeapPages.MaxItems
            || HeapPages.Size(HeapPages.HeaderSize(blockIndex), block.ItemBytes + item.Length, block.Items.Count + 1) > HeapPages.BlockSize)
        {
            if (_blocks.Count >= MaxBlocks)
                throw new NotSupportedException($"A heap holds at most {MaxBlocks} blocks; the values of this one need more.");
            Full(blockIndex);
            _blocks.Add(block = new BlockState());
            blockIndex = _blocks.Count - 1;
        }

        block.Items.Add(item);
        block.ItemBytes += item.Length;
        return new Hid(block.Items.Count, blockIndex); // hidIndex is 1-based within the block
    }

    // Nothing more goes into a page: its fill level is known, and it is handed on unless its head notes levels.
    private void Full(int blockIndex)
    {
        var block = _blocks[blockIndex]!;
        _levels.Add(HeapPages.LevelOfFull(HeapPages.Size(HeapPages.HeaderSize(blockIndex), block.ItemBytes, block.Items.Count)));
        if (_blockDone == null) return;
        if (blockIndex > 0 && !HeapPages.IsLevelsPage(blockIndex)) HandOn(blockIndex, isFinal: false);
        // The page of levels of a run is handed on once the last page of the run is full.
        int holder = HeapPages.LevelPlace(blockIndex).Holder;
        if (holder > 0 && blockIndex == holder + HeapPages.LevelsPerPage - 1) HandOn(holder, isFinal: false);
    }

    private void HandOn(int blockIndex, bool isFinal)
    {
        byte[] payload = BuildBlock(blockIndex, isFinal);
        _blocks[blockIndex] = null;
        _blockDone!(blockIndex, payload);
    }

    /// <summary>
    /// Hands on the blocks not handed on yet: the last one, the page of levels of the last run, and the first one.
    /// Nothing can be added after.
    /// </summary>
    internal void Finish()
    {
        if (_blockDone == null) throw new InvalidOperationException("This heap hands no blocks on; use Build().");
        int last = _blocks.Count - 1;
        if (last > 0) HandOn(last, isFinal: true);
        int holder = HeapPages.LevelPlace(last).Holder;
        if (holder > 0 && holder != last) HandOn(holder, isFinal: false);
        HandOn(0, isFinal: last == 0);
    }

    /// <summary>Serializes the HN, returning one raw block payload per data block.</summary>
    public IReadOnlyList<byte[]> Build()
    {
        if (_blockDone != null) throw new InvalidOperationException("This heap hands its blocks on; use Finish().");
        var result = new List<byte[]>(_blocks.Count);
        for (int bi = 0; bi < _blocks.Count; bi++)
            result.Add(BuildBlock(bi, isFinal: bi == _blocks.Count - 1));
        return result;
    }

    private byte[] BuildBlock(int blockIndex, bool isFinal)
    {
        var block = _blocks[blockIndex] ?? throw new InvalidOperationException("The block was handed on already.");
        var header = new byte[HeapPages.HeaderSize(blockIndex)];
        if (blockIndex == 0)
        {
            header[2] = HnSignature;
            header[3] = _clientSig;
            BinaryPrimitives.WriteUInt32LittleEndian(header.AsSpan(4), UserRoot.Value);
        }
        if (blockIndex == 0 || HeapPages.IsLevelsPage(blockIndex))
        {
            // The levels of the pages this head notes; the last page has none, as Outlook writes it.
            int run = blockIndex == 0 ? HeapPages.FirstLevels : HeapPages.LevelsPerPage;
            for (int page = blockIndex; page < blockIndex + run && page < _levels.Count; page++)
                HeapPages.SetLevel(header, page, _levels[page]);
        }
        return HeapPages.Write(header, block.Items, block.ItemBytes, freePlaces: 0, full: !isFinal);
    }
}

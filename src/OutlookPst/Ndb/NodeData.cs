using System;
using System.IO;
using OutlookPst.Foundation;

namespace OutlookPst.Ndb;

/// <summary>
/// The data of a node or subnode: one or more data blocks that together form one stream of bytes (MS-PST
/// 2.2.2.8.3.2). The blocks are listed and their sizes checked when the instance is made; their contents are read
/// only when asked for, one block at a time, so a large value can be streamed without holding it in memory.
/// </summary>
public sealed class NodeData
{
    private readonly NdbReader _reader;
    private readonly BlockEntry[] _blocks;
    private readonly long[] _starts;

    internal NodeData(NdbReader reader, BlockEntry[] blocks, long length)
    {
        _reader = reader;
        _blocks = blocks;
        Length = length;
        _starts = new long[blocks.Length];
        long start = 0;
        for (int i = 0; i < blocks.Length; i++)
        {
            _starts[i] = start;
            start += blocks[i].Size;
        }
    }

    /// <summary>The length of the data in bytes.</summary>
    public long Length { get; }

    /// <summary>The number of data blocks.</summary>
    public int BlockCount => _blocks.Length;

    /// <summary>The entry of a data block, in the order of the data.</summary>
    public BlockEntry GetBlockEntry(int index) => _blocks[index];

    /// <summary>Reads one data block. Heaps and tables are made of blocks that each stand on their own.</summary>
    public byte[] ReadBlock(int index) => _reader.ReadBlock(_blocks[index]);

    /// <summary>Reads all of the data into one array.</summary>
    /// <exception cref="PstValueTooLargeException">The data is longer than <see cref="PstReadOptions.MaxValueLength"/>.</exception>
    public byte[] ToArray()
    {
        long limit = _reader.Options.MaxValueLength;
        if (Length > limit || Length > Array.MaxLength)
            throw new PstValueTooLargeException(Length, Math.Min(limit, Array.MaxLength));

        var result = new byte[Length];
        for (int i = 0; i < _blocks.Length; i++)
            ReadBlock(i).CopyTo(result, _starts[i]);
        return result;
    }

    /// <summary>Opens a read-only stream over the data, which reads one block at a time.</summary>
    public Stream OpenRead() => new NodeDataStream(this);

    /// <summary>The index of the block that holds the byte at <paramref name="position"/>.</summary>
    internal int BlockAt(long position)
    {
        int index = Array.BinarySearch(_starts, position);
        return index >= 0 ? index : ~index - 1;
    }

    internal long BlockStart(int index) => _starts[index];

    private sealed class NodeDataStream : Stream
    {
        private readonly NodeData _data;
        private long _position;
        private int _blockIndex = -1;
        private byte[] _block = Array.Empty<byte>();
        private bool _disposed;

        public NodeDataStream(NodeData data) => _data = data;

        public override bool CanRead => !_disposed;
        public override bool CanSeek => !_disposed;
        public override bool CanWrite => false;
        public override long Length => _data.Length;

        public override long Position
        {
            get => _position;
            set => _position = value >= 0 ? value : throw new ArgumentOutOfRangeException(nameof(value));
        }

        public override int Read(byte[] buffer, int offset, int count) => Read(buffer.AsSpan(offset, count));

        public override int Read(Span<byte> buffer)
        {
            ObjectDisposedException.ThrowIf(_disposed, this);
            int done = 0;
            while (done < buffer.Length && _position < _data.Length)
            {
                int index = _data.BlockAt(_position);
                if (index != _blockIndex)
                {
                    _block = _data.ReadBlock(index);
                    _blockIndex = index;
                }
                int within = (int)(_position - _data.BlockStart(index));
                int n = Math.Min(buffer.Length - done, _block.Length - within);
                if (n <= 0)
                    throw new PstFormatException("The file is damaged: a data block is shorter than its entry says.");
                _block.AsSpan(within, n).CopyTo(buffer.Slice(done));
                done += n;
                _position += n;
            }
            return done;
        }

        public override long Seek(long offset, SeekOrigin origin)
        {
            long target = origin switch
            {
                SeekOrigin.Begin => offset,
                SeekOrigin.Current => _position + offset,
                SeekOrigin.End => _data.Length + offset,
                _ => throw new ArgumentOutOfRangeException(nameof(origin)),
            };
            Position = target;
            return _position;
        }

        public override void Flush()
        {
        }

        public override void SetLength(long value) => throw new NotSupportedException();

        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();

        protected override void Dispose(bool disposing)
        {
            _disposed = true;
            _block = Array.Empty<byte>();
            base.Dispose(disposing);
        }
    }
}

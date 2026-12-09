using System;
using System.Collections.Generic;
using System.Threading;
using System.Threading.Tasks;

namespace OutlookPst.Messaging;

/// <summary>
/// A bounded queue with any number of producers and one consumer that runs on a thread of its own. Producers wait
/// for free space, blocking or awaiting. The consumer blocks without needing the thread pool, so producers that
/// block pool threads cannot starve it.
/// </summary>
/// <remarks>
/// Every release of the item signal stands for one queued item or for the closing of the queue. The consumer takes
/// one signal per item; finding the queue empty after a signal therefore means that the queue was closed and every
/// item has been taken.
/// </remarks>
[System.Diagnostics.CodeAnalysis.SuppressMessage("Design", "CA1001",
    Justification = "A SemaphoreSlim holds a handle only once its AvailableWaitHandle is used, which this class never does; "
        + "disposing them would turn an item added after the end into an ObjectDisposedException instead of a refusal.")]
internal sealed class WorkQueue<T>
{
    private readonly Queue<T> _items = new Queue<T>();
    private readonly SemaphoreSlim _space;
    private readonly SemaphoreSlim _signals = new SemaphoreSlim(0, int.MaxValue);
    private bool _closed;

    public WorkQueue(int capacity)
    {
        if (capacity < 1) throw new ArgumentOutOfRangeException(nameof(capacity), capacity, "The queue needs room for one item at least.");
        _space = new SemaphoreSlim(capacity, int.MaxValue);
    }

    /// <summary>Adds an item, blocking while the queue is full. False when the queue no longer accepts items.</summary>
    public bool TryAdd(T item, CancellationToken cancellationToken = default)
    {
        _space.Wait(cancellationToken);
        return Enqueue(item);
    }

    /// <summary>Adds an item, awaiting free space while the queue is full. False when the queue no longer accepts items.</summary>
    public async Task<bool> TryAddAsync(T item, CancellationToken cancellationToken)
    {
        await _space.WaitAsync(cancellationToken).ConfigureAwait(false);
        return Enqueue(item);
    }

    /// <summary>Takes the next item, blocking until there is one. False once the queue is closed and empty.</summary>
    public bool TryTake(out T item)
    {
        _signals.Wait();
        lock (_items)
        {
            if (_items.Count > 0)
            {
                item = _items.Dequeue();
                _space.Release();
                return true;
            }
        }
        item = default!;
        return false;
    }

    /// <summary>Accepts no further items. The consumer still takes the ones that are queued.</summary>
    public void Close()
    {
        lock (_items)
        {
            if (_closed) return;
            _closed = true;
        }
        _signals.Release();
        // Wakes a producer that waits for space; it finds the queue closed and wakes the next one.
        _space.Release();
    }

    /// <summary>Accepts no further items and removes the queued ones, which are returned.</summary>
    public List<T> CloseAndDrain()
    {
        List<T> left;
        lock (_items)
        {
            left = new List<T>(_items);
            _items.Clear();
            if (_closed) return left;
            _closed = true;
        }
        _signals.Release();
        _space.Release();
        return left;
    }

    private bool Enqueue(T item)
    {
        lock (_items)
        {
            if (_closed)
            {
                // Passes the slot on, so a further waiting producer learns of the closing as well.
                _space.Release();
                return false;
            }
            _items.Enqueue(item);
        }
        _signals.Release();
        return true;
    }
}

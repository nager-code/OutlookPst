using System.Collections.Concurrent;

namespace OutlookPst.Foundation;

/// <summary>
/// A small cache that keeps the values used most recently and may be used from several threads. Finding a value takes
/// no lock: many readers share the cache without waiting for one another. Only adding a value does.
/// </summary>
/// <remarks>
/// Which value goes when the cache is full is decided by a clock (second chance), which comes close to "the least
/// recently used" without keeping an order that every read would have to change: a read only marks the value as used.
/// When a value has to go, a hand goes round the values; one marked as used is unmarked and passed over, the first one
/// not used since the hand last came by goes.
/// </remarks>
internal sealed class LruCache<TKey, TValue>
    where TKey : notnull
{
    private sealed class Entry(TKey key, TValue value, int slot)
    {
        public readonly TKey Key = key;
        public readonly TValue Value = value;
        public readonly int Slot = slot;
        public volatile bool Used;
    }

    private readonly ConcurrentDictionary<TKey, Entry> _map;
    // The values in the order the hand passes them; changed under the lock only.
    private readonly Entry[] _slots;
    private int _count;
    private int _hand;

    public LruCache(int capacity)
    {
        if (capacity < 1) capacity = 1;
        _slots = new Entry[capacity];
        _map = new ConcurrentDictionary<TKey, Entry>(concurrencyLevel: -1, capacity);
    }

    /// <summary>How many values the cache holds.</summary>
    public int Count => _map.Count;

    public bool TryGet(TKey key, out TValue value)
    {
        if (_map.TryGetValue(key, out var entry))
        {
            // Written only when it changes, so a value read by many threads does not have its line of memory written
            // by every one of them.
            if (!entry.Used) entry.Used = true;
            value = entry.Value;
            return true;
        }
        value = default!;
        return false;
    }

    public void Add(TKey key, TValue value)
    {
        lock (_slots)
        {
            int slot;
            if (_map.TryGetValue(key, out var existing))
            {
                slot = existing.Slot;
            }
            else if (_count < _slots.Length)
            {
                slot = _count++;
            }
            else
            {
                slot = Victim();
                _map.TryRemove(_slots[slot].Key, out _);
            }
            var entry = new Entry(key, value, slot);
            _slots[slot] = entry;
            _map[key] = entry;
        }
    }

    // The slot whose value goes. Readers may mark values again while the hand goes round; after two rounds the value
    // under the hand goes all the same, so adding never waits on readers.
    private int Victim()
    {
        for (int step = 0; ; step++)
        {
            int slot = _hand;
            _hand = slot + 1 == _slots.Length ? 0 : slot + 1;
            var entry = _slots[slot];
            if (!entry.Used || step >= 2 * _slots.Length) return slot;
            entry.Used = false;
        }
    }
}

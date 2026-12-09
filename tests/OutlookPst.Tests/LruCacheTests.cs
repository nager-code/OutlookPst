using OutlookPst.Foundation;

namespace OutlookPst.Tests;

/// <summary>The cache of B-tree pages: it keeps what was used last and is read by many threads at once.</summary>
public sealed class LruCacheTests
{
    [Fact]
    public void It_holds_no_more_than_its_capacity()
    {
        var cache = new LruCache<int, int>(8);
        for (int i = 0; i < 100; i++) cache.Add(i, i);

        Assert.Equal(8, cache.Count);
        Assert.True(cache.TryGet(99, out int last));
        Assert.Equal(99, last);
        Assert.False(cache.TryGet(0, out _));
    }

    [Fact]
    public void A_value_used_since_it_was_added_stays_and_one_not_used_goes()
    {
        var cache = new LruCache<string, int>(3);
        cache.Add("a", 1);
        cache.Add("b", 2);
        cache.Add("c", 3);
        Assert.True(cache.TryGet("a", out _));

        cache.Add("d", 4);

        Assert.True(cache.TryGet("a", out int a));
        Assert.Equal(1, a);
        Assert.False(cache.TryGet("b", out _));
        Assert.True(cache.TryGet("c", out _));
        Assert.True(cache.TryGet("d", out _));
    }

    [Fact]
    public void Adding_a_key_again_replaces_its_value()
    {
        var cache = new LruCache<int, string>(2);
        cache.Add(1, "first");
        cache.Add(1, "second");

        Assert.Equal(1, cache.Count);
        Assert.True(cache.TryGet(1, out var value));
        Assert.Equal("second", value);
    }

    [Fact]
    public void Many_threads_reading_and_adding_at_once_get_the_value_of_their_key()
    {
        var cache = new LruCache<int, int>(64);
        int wrong = 0;
        var threads = Enumerable.Range(0, 8).Select(t => new Thread(() =>
        {
            var random = new Random(t);
            for (int i = 0; i < 200_000; i++)
            {
                int key = random.Next(256);
                if (cache.TryGet(key, out int value))
                {
                    if (value != key * 2) Interlocked.Increment(ref wrong);
                }
                else
                {
                    cache.Add(key, key * 2);
                }
            }
        })).ToList();
        threads.ForEach(t => t.Start());
        threads.ForEach(t => t.Join());

        Assert.Equal(0, wrong);
        Assert.InRange(cache.Count, 1, 64);
    }
}

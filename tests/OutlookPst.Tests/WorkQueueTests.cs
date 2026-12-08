using OutlookPst.Messaging;

namespace OutlookPst.Tests;

/// <summary>The queue between the threads that add items and the thread that writes them.</summary>
public sealed class WorkQueueTests
{
    [Fact]
    public void Items_come_out_in_the_order_they_went_in()
    {
        var queue = new WorkQueue<int>(capacity: 4);
        var taken = new List<int>();
        var consumer = new Thread(() => { while (queue.TryTake(out var i)) taken.Add(i); });
        consumer.Start();

        for (var i = 0; i < 1000; i++) Assert.True(queue.TryAdd(i, TestContext.Current.CancellationToken));
        queue.Close();
        consumer.Join();

        Assert.Equal(Enumerable.Range(0, 1000), taken);
    }

    [Fact]
    public async Task Closing_wakes_every_producer_that_waits_for_space()
    {
        var queue = new WorkQueue<int>(capacity: 1);
        Assert.True(queue.TryAdd(0, TestContext.Current.CancellationToken));
        var waiting = Enumerable.Range(1, 3).Select(i => Task.Run(() => queue.TryAdd(i, TestContext.Current.CancellationToken)))
            .Append(queue.TryAddAsync(4, TestContext.Current.CancellationToken)).ToList();

        var left = queue.CloseAndDrain();

        Assert.Equal([0], left);
        Assert.All(await Task.WhenAll(waiting).WaitAsync(TimeSpan.FromSeconds(10), TestContext.Current.CancellationToken), Assert.False);
    }

    [Fact]
    public void The_consumer_takes_what_was_queued_before_closing_and_then_stops()
    {
        var queue = new WorkQueue<string>(capacity: 8);
        queue.TryAdd("a", TestContext.Current.CancellationToken);
        queue.TryAdd("b", TestContext.Current.CancellationToken);
        queue.Close();

        Assert.False(queue.TryAdd("c", TestContext.Current.CancellationToken));
        Assert.True(queue.TryTake(out var first));
        Assert.True(queue.TryTake(out var second));
        Assert.False(queue.TryTake(out _));
        Assert.Equal(["a", "b"], new[] { first, second });
    }
}

using System.Runtime.ExceptionServices;

namespace OutlookPst.Tests.Support;

/// <summary>
/// Runs work on a thread with a small stack, so that a recursion that grows with the input ends the test run with a
/// stack overflow, which no catch can stop, instead of passing on the larger stack of the test thread.
/// </summary>
internal static class SmallStack
{
    public const int Size = 256 * 1024;

    public static T Run<T>(Func<T> work)
    {
        T result = default!;
        ExceptionDispatchInfo? error = null;
        var thread = new Thread(() =>
        {
            try { result = work(); }
            catch (Exception e) { error = ExceptionDispatchInfo.Capture(e); }
        }, Size);
        thread.Start();
        thread.Join();
        error?.Throw();
        return result;
    }
}

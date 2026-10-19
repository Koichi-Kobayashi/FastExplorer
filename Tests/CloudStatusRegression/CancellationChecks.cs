using System.IO;
using System.Runtime.ExceptionServices;
using FastExplorer.Services;

internal static partial class Program
{
    private static void CancellationChecks()
    {
        int cancellations = 0;
        EventHandler<FirstChanceExceptionEventArgs> capture = (_, e) => { if (e.Exception is OperationCanceledException) Interlocked.Increment(ref cancellations); };
        AppDomain.CurrentDomain.FirstChanceException += capture;
        try
        {
            using var firstToken = new CancellationTokenSource();
            var shared = new TaskCompletionSource<int>(TaskCreationOptions.RunContinuationsAsynchronously);
            var first = TaskCancellation.TryWaitAsync(shared.Task, firstToken.Token);
            var second = TaskCancellation.TryWaitAsync(shared.Task, CancellationToken.None);
            firstToken.Cancel();
            Check(!Run(first).Completed && !shared.Task.IsCompleted, "cancelled waiter leaves shared work alive");
            shared.SetResult(42);
            var remaining = Run(second); Check(remaining.Completed && remaining.Value == 42, "another waiter receives the shared result");
            Check(!Run(TaskCancellation.TryWaitAsync(Task.FromResult(42), firstToken.Token)).Completed, "pre-cancelled completed result is discarded");
            Check(!Run(TaskCancellation.TryWaitAsync(Task.FromCanceled<int>(firstToken.Token), CancellationToken.None)).Completed, "cancelled shared task is not awaited with an exception");
            Check(Run(TaskCancellation.TryWaitAsync(Task.FromResult(7), default)).Value == 7, "warm result fast path");
            bool faultObserved = false;
            try { Run(TaskCancellation.TryWaitAsync(Task.FromException<int>(new IOException("real failure")), default)); }
            catch (IOException) { faultObserved = true; }
            Check(faultObserved, "real faults still propagate");

            using var entered = new ManualResetEventSlim(); using var release = new ManualResetEventSlim();
            using var cacheToken = new CancellationTokenSource();
            int queries = 0;
            var cache = new CloudStatusCache(path => { Interlocked.Increment(ref queries); entered.Set(); release.Wait(10000); return Status(path); });
            var cancelled = cache.GetAsync("shared", cacheToken.Token);
            Check(entered.Wait(5000), "metadata query entered STA");
            var survivor = cache.GetAsync("shared", default);
            cacheToken.Cancel(); Check(Run(cancelled) == null, "metadata waiter cancellation returns no result");
            release.Set(); Check(Run(survivor) != null && queries == 1, "metadata cancellation preserves other waiters and deduplication");
            long before = cache.Statistics.Queries;
            Check(Run(cache.GetAsync("pre-cancelled", cacheToken.Token)) == null && cache.Statistics.Queries == before, "pre-cancelled metadata never queues work");

            using var gateToken = new CancellationTokenSource();
            UiInteractionGate.SetActive(true);
            try
            {
                var gate = UiInteractionGate.TryWaitAsync(gateToken.Token);
                Check(!gate.IsCompleted, "interactive move gate waits");
                gateToken.Cancel(); Check(!Run(gate) && UiInteractionGate.IsActive, "cancelled image waiter leaves UI interaction active");
            }
            finally { UiInteractionGate.SetActive(false); }
            Check(Run(UiInteractionGate.TryWaitAsync(default)), "UI gate release still works");
            Check(cancellations == 0, "normal cancellation raises zero first-chance exceptions");
        }
        finally { AppDomain.CurrentDomain.FirstChanceException -= capture; }
    }
}

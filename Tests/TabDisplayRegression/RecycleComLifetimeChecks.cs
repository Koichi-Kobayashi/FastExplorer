using System.Reflection;
using System.IO;
using System.Runtime.ExceptionServices;
using System.Runtime.InteropServices;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;

internal static partial class Program
{
    private static void CheckRecycleComLifetime(string root)
    {
        CheckShellFolderCancellation();
        var models = Enumerable.Range(0, 2).Select(i => new ExplorerViewModel(
            new FastExplorer.Services.FileSystemService(), windowSettingsService: FakeService(Path.Combine(root, $"com-{i}.json")))).ToArray();
        Models.AddRange(models);
        var method = typeof(ExplorerViewModel).GetMethod("GetShellFolderItemsAsync", BindingFlags.Instance | BindingFlags.NonPublic)!;
        Task<IEnumerable<FileSystemItem>> Read(ExplorerViewModel model) =>
            (Task<IEnumerable<FileSystemItem>>)method.Invoke(model, ["shell:RecycleBinFolder", CancellationToken.None])!;
        int invalid = 0;
        EventHandler<FirstChanceExceptionEventArgs> observe = (_, args) =>
        {
            if (args.Exception is InvalidComObjectException)
            {
                Interlocked.Increment(ref invalid);
                Console.WriteLine(args.Exception);
            }
        };
        AppDomain.CurrentDomain.FirstChanceException += observe;
        try
        {
            for (int cycle = 0; cycle < 50; cycle++)
            {
                var pending = Task.WhenAll(models.Select(Read));
                Await(pending);
                var results = pending.GetAwaiter().GetResult();
                Assert(results[0].Count() == results[1].Count(), "Concurrent recycle panes have complete matching listings");
                if (cycle % 10 == 0) Console.WriteLine($"Recycle lifetime cycle {cycle}: {results[0].Count()} items, invalid RCW={invalid}");
            }
            Assert(invalid == 0, $"Concurrent recycle refresh has no invalid COM wrappers ({invalid})");
        }
        finally { AppDomain.CurrentDomain.FirstChanceException -= observe; }
    }

    private static void CheckShellFolderCancellation()
    {
        using var started = new ManualResetEventSlim();
        using var finish = new ManualResetEventSlim();
        using var runningCancellation = new CancellationTokenSource();
        using var queuedCancellation = new CancellationTokenSource();
        int thread = 0;
        var running = ShellFolderStaWorker.RunAsync(() =>
        {
            thread = Environment.CurrentManagedThreadId;
            Assert(Thread.CurrentThread.GetApartmentState() == ApartmentState.STA, "Shell reader runs on STA");
            started.Set();
            if (!finish.Wait(TimeSpan.FromSeconds(10))) throw new TimeoutException("Release shell reader");
            return true;
        }, runningCancellation.Token);
        Assert(started.Wait(TimeSpan.FromSeconds(10)), "Shell read started");
        bool entered = false;
        var queued = ShellFolderStaWorker.RunAsync(() => entered = true, queuedCancellation.Token);
        try
        {
            queuedCancellation.Cancel(); runningCancellation.Cancel();
            try { running.GetAwaiter().GetResult(); } catch (OperationCanceledException) { }
            try { queued.GetAwaiter().GetResult(); } catch (OperationCanceledException) { }
            Assert(running.IsCanceled && queued.IsCanceled, "Both callers can cancel without waiting for COM");
        }
        finally { finish.Set(); }
        var next = ShellFolderStaWorker.RunAsync(() => Environment.CurrentManagedThreadId, CancellationToken.None);
        Await(next);
        Assert(!entered && next.Result == thread, "Canceled queued read does not run and the same STA survives");
    }
}

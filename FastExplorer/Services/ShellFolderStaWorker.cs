using System.Windows.Threading;

namespace FastExplorer.Services;

// Shell automation can return shared RCWs. Keep their apartment alive between
// pane loads; a per-request STA can tear down a wrapper another pane is using.
internal static class ShellFolderStaWorker
{
    private static readonly Lazy<Dispatcher> Worker = new(() =>
    {
        var ready = new TaskCompletionSource<Dispatcher>(TaskCreationOptions.RunContinuationsAsynchronously);
        var thread = new Thread(() =>
        {
            ready.SetResult(Dispatcher.CurrentDispatcher);
            Dispatcher.Run();
        }) { IsBackground = true, Name = "FastExplorer shell folder reader" };
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        return ready.Task.GetAwaiter().GetResult();
    });

    internal static Task<T> RunAsync<T>(Func<T> read, CancellationToken cancellationToken)
    {
        if (cancellationToken.IsCancellationRequested) return Task.FromCanceled<T>(cancellationToken);
        // Cancel a queued read or the caller's wait, never shut down the STA
        // while COM is still executing. Only managed snapshots leave it.
        var operation = Worker.Value.InvokeAsync(read, DispatcherPriority.Background, cancellationToken);
        return operation.Task.WaitAsync(cancellationToken);
    }
}

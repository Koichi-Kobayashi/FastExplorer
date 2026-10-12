using System.Windows.Threading;

namespace FastExplorer.Services;

/// <summary>同じSTAとメッセージループでシェル処理を順番に実行する。</summary>
internal sealed class StaDispatcherWorker
{
    private readonly TaskCompletionSource<Dispatcher> _ready = new(TaskCreationOptions.RunContinuationsAsynchronously);

    internal StaDispatcherWorker()
    {
        var thread = new Thread(() =>
        {
            _ready.TrySetResult(Dispatcher.CurrentDispatcher);
            Dispatcher.Run();
        }) { IsBackground = true, Name = "FastExplorer shell icon worker" };
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
    }

    internal async Task<T> RunAsync<T>(Func<T> work)
    {
        var dispatcher = await _ready.Task.ConfigureAwait(false);
        return await dispatcher.InvokeAsync(work, DispatcherPriority.Background).Task.ConfigureAwait(false);
    }
}

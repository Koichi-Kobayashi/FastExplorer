using System.Windows.Threading;
using System.Runtime.InteropServices;

namespace FastExplorer.Services;

/// <summary>同じSTAとメッセージループでシェル処理を順番に実行する。</summary>
internal sealed class StaDispatcherWorker
{
    [DllImport("ole32.dll")] private static extern int OleInitialize(IntPtr reserved);
    [DllImport("ole32.dll")] private static extern void OleUninitialize();
    private readonly TaskCompletionSource<Dispatcher> _ready = new(TaskCreationOptions.RunContinuationsAsynchronously);
    private readonly TaskCompletionSource _stopped = new(TaskCreationOptions.RunContinuationsAsynchronously);

    internal StaDispatcherWorker()
    {
        var thread = new Thread(() =>
        {
            int initialized = OleInitialize(IntPtr.Zero);
            if (initialized < 0)
            {
                _ready.TrySetException(Marshal.GetExceptionForHR(initialized) ?? new COMException("Shell COM initialization failed", initialized));
                _stopped.TrySetResult();
                return;
            }
            try
            {
                _ready.TrySetResult(Dispatcher.CurrentDispatcher);
                Dispatcher.Run();
            }
            finally { OleUninitialize(); _stopped.TrySetResult(); }
        }) { IsBackground = true, Name = "FastExplorer shell icon worker" };
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
    }

    internal async Task<T> RunAsync<T>(Func<T> work)
    {
        var dispatcher = await _ready.Task.ConfigureAwait(false);
        return await dispatcher.InvokeAsync(work, DispatcherPriority.Background).Task.ConfigureAwait(false);
    }

    internal async Task ShutdownAsync()
    {
        var dispatcher = await _ready.Task.ConfigureAwait(false);
        dispatcher.BeginInvokeShutdown(DispatcherPriority.Background);
        await _stopped.Task.ConfigureAwait(false);
    }
}

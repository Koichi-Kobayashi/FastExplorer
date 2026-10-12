using System.Collections.ObjectModel;
using System.Windows;
using System.Windows.Threading;

namespace FastExplorer.Services;

internal sealed class TagCollectionLoader<T>
{
    private int _revision;

    // 接続と項目の構築はworker側、コレクションの差し替えはUI側だけで行う。
    internal async Task<bool> LoadAsync(Func<CancellationToken, Task<ObservableCollection<T>?>> read,
        Action<ObservableCollection<T>> publish, CancellationToken ct)
    {
        int revision = Interlocked.Increment(ref _revision);
        var dispatcher = Application.Current?.Dispatcher;
        ObservableCollection<T> items;
        bool success = true;
        try
        {
            var result = await read(ct).ConfigureAwait(false);
            success = result != null;
            items = result ?? new();
        }
        catch (OperationCanceledException) when (ct.IsCancellationRequested) { return false; }
        catch { items = new(); success = false; }
        bool applied = false;
        void Apply()
        {
            if (revision != Volatile.Read(ref _revision) || ct.IsCancellationRequested) return;
            publish(items); applied = true;
        }
        if (ct.IsCancellationRequested || revision != Volatile.Read(ref _revision) || dispatcher?.HasShutdownStarted == true) return false;
        if (dispatcher == null) Apply();
        else
        {
            try { await dispatcher.InvokeAsync(Apply, DispatcherPriority.Background); }
            catch (OperationCanceledException) when (dispatcher.HasShutdownStarted || ct.IsCancellationRequested) { return false; }
        }
        return applied && success;
    }
}

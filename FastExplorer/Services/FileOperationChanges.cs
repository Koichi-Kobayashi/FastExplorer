using System.IO;
using FastExplorer.ViewModels.Pages;

namespace FastExplorer.Services;

// Explicit completion is independent of watcher availability. Weak subscribers
// include both panes and inactive tabs without retaining closed windows.
internal static class FileOperationChanges
{
    private static readonly object Gate = new();
    private static readonly List<WeakReference<ExplorerViewModel>> Views = new();
    private static readonly HashSet<string> PendingPaths = new(StringComparer.OrdinalIgnoreCase);
    private static int _batchDepth;
    private static int _batchRevision;
    internal static bool IsBatchActive { get { lock (Gate) return _batchDepth > 0; } }
    internal static int BatchRevision { get { lock (Gate) return _batchRevision; } }

    // Keep both explicit notifications and watcher refreshes behind the same
    // boundary, including nested batches and partially successful operations.
    internal static IDisposable BeginBatch()
    {
        lock (Gate) { ++_batchDepth; ++_batchRevision; }
        return new BatchScope();
    }

    private sealed class BatchScope : IDisposable
    {
        private int _disposed;
        public void Dispose()
        {
            if (Interlocked.Exchange(ref _disposed, 1) != 0) return;
            string[] paths;
            lock (Gate)
            {
                if (--_batchDepth != 0) return;
                ++_batchRevision;
                paths = PendingPaths.ToArray();
                PendingPaths.Clear();
            }
            if (paths.Length > 0) Publish(paths, atomic: true);
        }
    }
    internal static void Register(ExplorerViewModel view)
    {
        lock (Gate)
        {
            Views.RemoveAll(reference => !reference.TryGetTarget(out _));
            Views.Add(new(view));
        }
    }
    internal static void Notify(params string[] paths)
    {
        try
        {
            var changed = paths.Select(Path.GetFullPath).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
            lock (Gate)
            {
                if (_batchDepth > 0) { PendingPaths.UnionWith(changed); return; }
            }
            Publish(changed, atomic: false);
        }
        catch (Exception error) { System.Diagnostics.Trace.TraceError("操作結果の通知に失敗: " + error); }
    }

    private static void Publish(string[] changed, bool atomic)
    {
        try
        {
            ExplorerViewModel[] targets;
            lock (Gate) targets = Views.Select(reference => reference.TryGetTarget(out var view) ? view : null).OfType<ExplorerViewModel>().ToArray();
            foreach (var view in targets)
                try { view.QueueFileOperationChanges(changed, atomic); }
                catch (Exception error) { System.Diagnostics.Trace.TraceError("タブへの操作通知に失敗: " + error); }
            foreach (var path in changed)
            {
                try
                {
                    CloudStatusCache.Shared.Invalidate(path, folder: true);
                    ShellOverlayCache.Shared.InvalidateFolder(path);
                }
                catch (Exception error) { System.Diagnostics.Trace.TraceError("操作後のアイコン更新に失敗: " + error); }
            }
        }
        catch (Exception error) { System.Diagnostics.Trace.TraceError("操作結果の通知に失敗: " + error); }
    }
}

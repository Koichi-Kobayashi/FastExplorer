using System.IO;
using FastExplorer.ViewModels.Pages;

namespace FastExplorer.Services;

// Explicit completion is independent of watcher availability. Weak subscribers
// include both panes and inactive tabs without retaining closed windows.
internal static class FileOperationChanges
{
    private static readonly object Gate = new();
    private static readonly List<WeakReference<ExplorerViewModel>> Views = new();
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
            ExplorerViewModel[] targets;
            lock (Gate) targets = Views.Select(reference => reference.TryGetTarget(out var view) ? view : null).OfType<ExplorerViewModel>().ToArray();
            foreach (var view in targets)
                try { view.QueueFileOperationChanges(changed); }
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

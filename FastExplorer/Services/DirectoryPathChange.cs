using FastExplorer.ViewModels.Pages;

namespace FastExplorer.Services;

/// <summary>配下のタブの監視を一時停止し、成功時に表示パスを移す。</summary>
internal sealed class DirectoryPathChange : IDisposable
{
    private static readonly object Gate = new();
    private static readonly List<WeakReference<ExplorerViewModel>> Views = new();
    private readonly List<(ExplorerViewModel View, bool Watched)> _affected = new();
    private readonly string _source;
    private readonly List<(string Source, string Destination)> _completed = new();

    internal static void Register(ExplorerViewModel view)
    {
        lock (Gate)
        {
            Views.RemoveAll(reference => !reference.TryGetTarget(out _));
            Views.Add(new(view));
        }
    }

    internal DirectoryPathChange(string source)
    {
        _source = System.IO.Path.TrimEndingDirectorySeparator(System.IO.Path.GetFullPath(source));
        ExplorerViewModel[] views;
        lock (Gate)
            views = Views.Select(reference => reference.TryGetTarget(out var view) ? view : null)
                .OfType<ExplorerViewModel>().ToArray();
        try
        {
            foreach (var view in views)
                view.InvokeForPathChange(() =>
                {
                    if (view.CurrentPath.Equals(_source, StringComparison.OrdinalIgnoreCase) ||
                        view.CurrentPath.StartsWith(_source + System.IO.Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase))
                        _affected.Add((view, view.SuspendForPathChange()));
                });
        }
        catch
        {
            Dispose();
            throw;
        }
    }

    internal void Complete(string destination) => Complete(_source, destination);

    internal void Complete(string source, string destination) => _completed.Add((
        System.IO.Path.GetFullPath(source), System.IO.Path.GetFullPath(destination)));

    public void Dispose()
    {
        foreach (var (view, watched) in _affected)
        {
            try
            {
                view.InvokeForPathChange(() =>
                {
                    try
                    {
                        foreach (var change in _completed.OrderByDescending(change => change.Source.Length))
                            view.UpdatePathsAfterRename(change.Source, change.Destination);
                    }
                    finally { view.ResumeAfterPathChange(watched, _completed.Count > 0); }
                });
            }
            catch (Exception ex)
            {
                System.Diagnostics.Trace.TraceError($"移動後のタブ更新に失敗: {ex}");
            }
        }
        _affected.Clear();
    }
}

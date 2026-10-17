using System.IO;
using FastExplorer.Models;

namespace FastExplorer.Services;

// 画面を組み立てる間に、最初に見えるローカルフォルダーだけを列挙する。
// 保存済みの一覧ではなく今回の起動で読み取った結果を一度だけ引き渡す。
internal sealed class StartupDirectoryPrefetch
{
    internal static StartupDirectoryPrefetch Shared { get; } = new();
    private readonly object _gate = new();
    private readonly Dictionary<string, Task<Snapshot?>> _pending = new(StringComparer.OrdinalIgnoreCase);
    private Timer? _expiration;
    private int _generation;

    internal void Prepare(WindowSettings? settings, string? startupPath, bool singleTab)
    {
        Clear();
        var paths = new List<string?>();
        if (!string.IsNullOrEmpty(startupPath)) paths.Add(startupPath);
        else if (!singleTab && settings != null)
        {
            if (settings.IsSplitPaneEnabled)
            {
                paths.Add(SelectedPath(settings.LeftPaneTabPaths, settings.SelectedLeftPaneTabIndex));
                paths.Add(SelectedPath(settings.RightPaneTabPaths, settings.SelectedRightPaneTabIndex));
            }
            else paths.Add(SelectedPath(settings.TabPaths, settings.SelectedTabIndex));
        }

        lock (_gate)
        {
            foreach (var path in paths)
            {
                var key = LocalPathKey(path);
                if (key == null || _pending.ContainsKey(key)) continue;
                _pending[key] = Task.Run<Snapshot?>(() =>
                {
                    Snapshot? snapshot = null;
                    try
                    {
                        // マップされたネットワークドライブも先読みの対象外にする。
                        if (new DriveInfo(Path.GetPathRoot(key)!).DriveType != DriveType.Fixed) return null;
                        snapshot = new Snapshot(key);
                        snapshot.Items = new FileSystemService().GetItems(key, throwOnError: true).ToArray();
                        return snapshot;
                    }
                    catch (Exception) { snapshot?.Dispose(); return null; } // 通常の読み込みで再確認・エラー表示する。
                });
            }
            // 起動先が途中で変わった場合も、使われなかった一覧を保持し続けない。
            if (_pending.Count > 0)
            {
                int generation = _generation;
                _expiration = new Timer(_ => { lock (_gate) { if (generation == _generation) Clear(); } },
                    null, TimeSpan.FromSeconds(30), Timeout.InfiniteTimeSpan);
            }
        }
    }

    internal bool TryTake(string path, out Task<Snapshot?>? load)
    {
        lock (_gate)
        {
            load = null;
            var key = LocalPathKey(path);
            return key != null && _pending.Remove(key, out load);
        }
    }

    internal bool TryTakeReady(string path, int maximumCount, out IReadOnlyList<FileSystemItem>? items)
    {
        lock (_gate)
        {
            items = null;
            var key = LocalPathKey(path);
            if (key == null || !_pending.TryGetValue(key, out var load) || !load.IsCompletedSuccessfully) return false;
            var snapshot = load.Result;
            // 大量の項目は通常の段階的反映へ渡す。UIでは待機・列挙・ソートを行わない。
            if (snapshot?.Items.Count > maximumCount) return false;
            _pending.Remove(key);
            items = snapshot?.TakeItemsIfUnchanged();
            return items != null;
        }
    }

    internal void Clear()
    {
        lock (_gate)
        {
            ++_generation;
            foreach (var load in _pending.Values)
                _ = load.ContinueWith(task => task.Result?.Dispose(), CancellationToken.None,
                    TaskContinuationOptions.ExecuteSynchronously, TaskScheduler.Default);
            _pending.Clear();
            _expiration?.Dispose();
            _expiration = null;
        }
    }

    internal sealed class Snapshot : IDisposable
    {
        private readonly FileSystemWatcher _watcher;
        private readonly FileSystemWatcher? _parentWatcher;
        private int _changed;
        internal IReadOnlyList<FileSystemItem> Items { get; set; } = Array.Empty<FileSystemItem>();

        internal Snapshot(string path)
        {
            _watcher = new FileSystemWatcher(path)
            {
                NotifyFilter = NotifyFilters.FileName | NotifyFilters.DirectoryName | NotifyFilters.Size |
                    NotifyFilters.LastWrite | NotifyFilters.Attributes
            };
            _watcher.Changed += Changed;
            _watcher.Created += Changed;
            _watcher.Deleted += Changed;
            _watcher.Renamed += Changed;
            _watcher.Error += (_, _) => Interlocked.Exchange(ref _changed, 1);
            try
            {
                var parent = Path.GetDirectoryName(Path.TrimEndingDirectorySeparator(path));
                if (!string.IsNullOrEmpty(parent))
                {
                    // 対象フォルダー自身の削除・改名・同じパスへの置換も検出する。
                    _parentWatcher = new FileSystemWatcher(parent) { NotifyFilter = NotifyFilters.DirectoryName };
                    void TargetChanged(object sender, FileSystemEventArgs args)
                    {
                        if (string.Equals(args.FullPath, path, StringComparison.OrdinalIgnoreCase) ||
                            args is RenamedEventArgs renamed && string.Equals(renamed.OldFullPath, path, StringComparison.OrdinalIgnoreCase))
                            Interlocked.Exchange(ref _changed, 1);
                    }
                    _parentWatcher.Created += TargetChanged;
                    _parentWatcher.Deleted += TargetChanged;
                    _parentWatcher.Renamed += TargetChanged;
                    _parentWatcher.Error += (_, _) => Interlocked.Exchange(ref _changed, 1);
                    _parentWatcher.EnableRaisingEvents = true;
                }
                _watcher.EnableRaisingEvents = true;
            }
            catch { Dispose(); throw; }
        }

        private void Changed(object sender, FileSystemEventArgs args) => Interlocked.Exchange(ref _changed, 1);
        internal IReadOnlyList<FileSystemItem>? TakeItemsIfUnchanged()
        {
            // 先読みから画面表示までに変更があれば、通常の列挙で取り直す。
            Dispose();
            return Volatile.Read(ref _changed) == 0 ? Items : null;
        }
        public void Dispose() { _watcher.Dispose(); _parentWatcher?.Dispose(); }
    }

    private static string? SelectedPath(List<string>? paths, int index)
        => paths is { Count: > 0 } ? paths[Math.Clamp(index, 0, paths.Count - 1)] : null;

    private static string? LocalPathKey(string? path)
    {
        if (string.IsNullOrWhiteSpace(path) || NetworkBrowserService.IsUnc(path) || !Path.IsPathFullyQualified(path)) return null;
        try { return Path.TrimEndingDirectorySeparator(Path.GetFullPath(path)); }
        catch (Exception) { return null; }
    }
}

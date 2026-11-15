using System.IO;
using System.Windows.Threading;
using FastExplorer.Models;
using FastExplorer.Services;

namespace FastExplorer.ViewModels.Pages;

public partial class ExplorerViewModel
{
    private readonly HashSet<string> _operationChanges = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, int> _operationRetries = new(StringComparer.OrdinalIgnoreCase);
    private DispatcherTimer? _operationChangesTimer;
    private bool _applyingOperationChanges;
    private Task? _activeOperationChanges;
    private bool _atomicOperationChanges;
    private sealed record PasteRowsRequest(HashSet<string> Remaining, Action Published);
    private PasteRowsRequest? _pasteRowsRequest;

    internal void AfterPasteRowsPublished(string[] paths, Action published)
    {
        _pasteRowsRequest = new(new HashSet<string>(paths, StringComparer.OrdinalIgnoreCase), published);
        QueueFileOperationChanges(paths);
    }

    internal void QueueFileOperationChanges(string[] paths, bool atomic = false)
    {
        if (_isClosed || string.IsNullOrEmpty(CurrentPath) || !paths.Any(path =>
            string.Equals(Path.GetDirectoryName(path), Path.TrimEndingDirectorySeparator(CurrentPath), StringComparison.OrdinalIgnoreCase) ||
            ShellOverlayCache.IsWithin(CurrentPath, path))) return;
        var dispatcher = _cachedDispatcher ?? System.Windows.Application.Current?.Dispatcher;
        if (dispatcher == null || dispatcher.HasShutdownStarted) return;
        dispatcher.BeginInvoke(DispatcherPriority.Background, new Action(() =>
        {
            if (_isClosed || IsHomePage || IsNetworkContainer || IsTagView || IsRecycleBinView) return;
            foreach (var path in paths)
            {
                if (string.Equals(Path.GetDirectoryName(path), Path.TrimEndingDirectorySeparator(CurrentPath), StringComparison.OrdinalIgnoreCase))
                    _operationChanges.Add(path);
                else if (ShellOverlayCache.IsWithin(CurrentPath, path)) ScheduleRefresh();
            }
            if (_operationChanges.Count == 0) return;
            _atomicOperationChanges |= atomic;
            _operationChangesTimer ??= CreateOperationChangesTimer();
            if (!_applyingOperationChanges) _operationChangesTimer.Start();
        }));
    }

    private DispatcherTimer CreateOperationChangesTimer()
    {
        var timer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(75) };
        timer.Tick += async (_, _) =>
        {
            if (_isClosed) { timer.Stop(); _operationChanges.Clear(); return; }
            // Do not erase an editor or race a navigation snapshot. Keep the batch
            // until the transaction finishes, including when watcher input is lost.
            if (FileOperationChanges.IsBatchActive || IsItemsViewEditing || IsNavigationPending ||
                _isBulkUpdatingItems || IsFileListArrowInputRecent) return;
            timer.Stop();
            await (_activeOperationChanges = ApplyFileOperationChangesAsync());
        };
        return timer;
    }

    private async Task ApplyFileOperationChangesAsync()
    {
        _applyingOperationChanges = true;
        var batchRevision = FileOperationChanges.BatchRevision;
        var parent = CurrentPath;
        var revision = _navigationUiRevision;
        var renameRevision = _itemsRenameRevision;
        var token = _navigationCancellationTokenSource?.Token ?? CancellationToken.None;
        var pasteAtStart = _pasteRowsRequest;
        var paths = _operationChanges.Where(path => string.Equals(Path.GetDirectoryName(path), Path.TrimEndingDirectorySeparator(parent), StringComparison.OrdinalIgnoreCase)).ToArray();
        _operationChanges.Clear();
        try
        {
            var updates = await Task.Run(async () =>
            {
                var changed = new Dictionary<string, FileSystemItem?>(StringComparer.OrdinalIgnoreCase);
                foreach (var path in paths)
                {
                    token.ThrowIfCancellationRequested();
                    try { changed[path] = ReadOperationEntry(path); }
                    catch (IOException) { /* Unreachable is not evidence of deletion. */ }
                    catch (UnauthorizedAccessException) { }
                }
                await LoadTagsForItemsAsync(changed.Values.OfType<FileSystemItem>().ToList(), token);
                return changed;
            }, token);
            if (_isClosed || token.IsCancellationRequested || revision != _navigationUiRevision || CurrentPath != parent) return;
            if (FileOperationChanges.IsBatchActive || IsItemsViewEditing || IsFileListArrowInputRecent ||
                renameRevision != _itemsRenameRevision)
            {
                _operationChanges.UnionWith(paths);
                return;
            }
            var merged = Items.GroupBy(item => item.FullPath, StringComparer.OrdinalIgnoreCase)
                .ToDictionary(group => group.Key, group => group.First(), StringComparer.OrdinalIgnoreCase);
            foreach (var (path, item) in updates)
                if (item == null) merged.Remove(path); else merged[path] = item;
            var result = merged.Values.ToList();
            // Sort using the current column/filter configuration and retain
            // existing row objects and selection when publishing the result.
            var sortRevision = _sortRevision;
            var comparison = CreateItemComparison();
            await Task.Run(() => result.Sort(comparison), token);
            if (_isClosed || token.IsCancellationRequested || revision != _navigationUiRevision || CurrentPath != parent) return;
            if (sortRevision != _sortRevision || FileOperationChanges.IsBatchActive ||
                batchRevision != FileOperationChanges.BatchRevision || IsItemsViewEditing || IsFileListArrowInputRecent ||
                renameRevision != _itemsRenameRevision)
            {
                _operationChanges.UnionWith(paths);
                return;
            }
            if (_atomicOperationChanges)
            {
                // One dispatcher turn: retain row identity/selection without
                // yielding between insertions and painting partial restoration.
                ReplaceItemsInPlace(result, token);
                _atomicOperationChanges = false;
            }
            else if (!await ApplyItemsSnapshotAsync(result, token, preserveView: true, renameRevision: renameRevision))
            {
                if (!_isClosed && !token.IsCancellationRequested && revision == _navigationUiRevision)
                    _operationChanges.UnionWith(paths);
                return;
            }
            if (_pasteRowsRequest is { } paste &&
                ReferenceEquals(paste, pasteAtStart) && !IsItemsViewEditing &&
                !token.IsCancellationRequested && revision == _navigationUiRevision)
            {
                paste.Remaining.ExceptWith(paths);
                if (paste.Remaining.Count == 0)
                {
                    _pasteRowsRequest = null;
                    paste.Published();
                }
            }
            foreach (var path in updates.Keys) _operationRetries.Remove(path);
            foreach (var path in paths.Except(updates.Keys, StringComparer.OrdinalIgnoreCase))
            {
                int attempts = _operationRetries.GetValueOrDefault(path) + 1;
                if (attempts <= 3) { _operationRetries[path] = attempts; _operationChanges.Add(path); }
                else { _operationRetries.Remove(path); ScheduleRefresh(); }
            }
        }
        catch (OperationCanceledException) { }
        catch (Exception error)
        {
            if (ReferenceEquals(_pasteRowsRequest, pasteAtStart)) _pasteRowsRequest = null;
            System.Diagnostics.Trace.TraceError("操作後の一覧反映に失敗: " + error);
        }
        finally
        {
            _applyingOperationChanges = false;
            // A watcher refresh can supersede this publication between slices.
            if (!_isClosed && _pasteRowsRequest is { } pending && ReferenceEquals(pending, pasteAtStart))
                _operationChanges.UnionWith(pending.Remaining);
            if (_operationChanges.Count == 0) _atomicOperationChanges = false;
            if (!_isClosed && _operationChanges.Count > 0) _operationChangesTimer?.Start();
        }
    }

    private static FileSystemItem? ReadOperationEntry(string path)
    {
        try
        {
            int error = FilePathProbe.ReadAttributes(path, out var attributes);
            if (error is 2 or 3) return null;
            if (error != 0) throw new IOException("項目の属性を確認できません: " + path, new System.ComponentModel.Win32Exception(error));
            if (attributes.HasFlag(FileAttributes.System)) return null;
            bool directory = attributes.HasFlag(FileAttributes.Directory);
            FileSystemInfo info = directory ? new DirectoryInfo(path) : new FileInfo(path);
            info.Refresh();
            if (!info.Exists)
            {
                if (FileSystemService.IsPathAbsent(path)) return null;
                throw new IOException("項目を確認できません。");
            }
            return new FileSystemItem { Name = info.Name, FullPath = path, Attributes = attributes,
                IsDirectory = directory, Extension = directory ? "" : info.Extension,
                Size = directory ? 0 : ((FileInfo)info).Length, LastModified = info.LastWriteTime, DateCreated = info.CreationTime };
        }
        catch (FileNotFoundException) { return null; }
        catch (DirectoryNotFoundException) { return null; }
    }
}

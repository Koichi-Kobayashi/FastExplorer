using System.Diagnostics;
using System.IO;
using System.Windows.Threading;
using FastExplorer.Models;
using FastExplorer.Services;

namespace FastExplorer.ViewModels.Pages;

public partial class ExplorerViewModel
{
    private static readonly StaWorkScheduler HomeWorker = new(2);
    private static readonly SemaphoreSlim NewItemWorker = new(1, 1);

    private static Task<T> RunNewItemWorkAsync<T>(Func<T> create)
        => BackgroundFileWork.RunAsync(async () =>
    {
        // 同名候補の検査と作成を、別タブからの作成要求とも直列に実行する。
        await NewItemWorker.WaitAsync().ConfigureAwait(false);
        try { return create(); }
        finally { NewItemWorker.Release(); }
    });
    private CancellationTokenSource? _sortWorkCancellation, _homeWorkCancellation;
    private int _sortRevision, _itemsUpdateRevision, _homeRevision;
    private int _navigationUiRevision;
    private Task? _activeNavigationTask;
    internal Task PendingSort { get; private set; } = Task.CompletedTask;
    internal Task PendingHomeWidgets { get; private set; } = Task.CompletedTask;
    internal Task PendingInitialTags { get; private set; } = Task.CompletedTask;
    internal Func<CancellationToken, IEnumerable<string>> WindowsRecentFilePaths { get; set; } = WindowsRecentFiles.EnumeratePaths;
    private bool _initialAppendFilterDirty;

    private async Task<IEnumerable<FileSystemItem>> LoadDirectoryItemsAsync(string path, CancellationToken ct, bool forceRefresh)
    {
        if (!forceRefresh && StartupDirectoryPrefetch.Shared.TryTake(path, out var prefetch))
        {
            StartupDirectoryPrefetch.Snapshot? snapshot;
            try { snapshot = await prefetch!.WaitAsync(ct); }
            catch (OperationCanceledException)
            {
                _ = prefetch!.ContinueWith(task => task.Result?.Dispose(), TaskScheduler.Default);
                throw;
            }
            var items = snapshot?.TakeItemsIfUnchanged();
            if (items != null) return items;
        }
        return await Task.Run(() => _fileSystemService.GetItems(path, throwOnError: true, ct), ct);
    }

    private async Task RefreshInitialTagsAsync(CancellationToken ct)
    {
        try
        {
            await RefreshTagsAsync(ct);
            // タグ待ちの間にタグ列が選ばれた場合は、取得結果で表示順を確定する。
            if (!_isClosed && !ct.IsCancellationRequested && _sortColumn == nameof(FileSystemItem.TagsText))
            {
                SortItems();
                await PendingSort;
            }
        }
        catch (OperationCanceledException) { }
        catch (Exception)
        {
            // 終了中のDispatcher等で失敗しても、公開済みの一覧は利用できる。
        }
    }

    private void InvalidateItemsFilter()
    {
        if (_isBulkUpdatingItems) _initialAppendFilterDirty = true;
        else ApplyFilter();
    }

    private async Task AppendInitialItemsAsync(IReadOnlyList<FileSystemItem> newItems, CancellationToken ct)
    {
        var dispatcher = _cachedDispatcher;
        if (dispatcher == null) return;
        int revision = _navigationUiRevision, index = 0;
        _initialAppendFilterDirty = false;
        _isBulkUpdatingItems = true;
        try
        {
            while (index < newItems.Count)
            {
                await UiInteractionGate.WaitAsync(ct);
                await dispatcher.InvokeAsync(() =>
                {
                    ct.ThrowIfCancellationRequested();
                    if (_isClosed || revision != _navigationUiRevision) throw new OperationCanceledException();
                    if (UiInteractionGate.IsActive) return;
                    // 少数は全表示形式でまとめ、中程度は仮想化された詳細表示だけをまとめる。
                    if (index == 0 && newItems.Count <= 8192 && (newItems.Count <= 64 || ViewMode == Models.ViewMode.Details) &&
                        string.IsNullOrWhiteSpace(SearchText) && FilteredItemsView is { } initialView &&
                        initialView.GroupDescriptions?.Count == 0 && initialView.SortDescriptions.Count == 0 &&
                        Items is FileSystemItemCollection { Count: 0 } initial)
                    {
                        // 初回の未表示の一覧だけを一度に公開する。
                        // CollectionViewへの数千回の通知と左右の描画待ちを避ける。
                        initial.Initialize(newItems);
                        index = newItems.Count;
                        ct.ThrowIfCancellationRequested();
                        if (_isClosed || revision != _navigationUiRevision) throw new OperationCanceledException();
                        StatusBarText = Items.Count + Helpers.LocalizationHelper.GetString("ItemsSuffix", "個の項目");
                        IsLoading = false;
                        return;
                    }
                    // 最初は少数で画面を描き、以後は同じ時間枠で多めに追加する。
                    // 全件を16件ずつ描き直すと、描画待ちが積み重なって表示完了が遅れる。
                    var timer = Stopwatch.StartNew();
                    int end = Math.Min(index + (index == 0 ? 16 : 256), newItems.Count);
                    do
                    {
                        ct.ThrowIfCancellationRequested();
                        if (_isClosed || revision != _navigationUiRevision) throw new OperationCanceledException();
                        Items.Add(newItems[index++]);
                    } while (index < end && timer.ElapsedMilliseconds < 4);
                    StatusBarText = Items.Count + Helpers.LocalizationHelper.GetString("ItemsSuffix", "個の項目");
                    if (index > 0) IsLoading = false;
                }, DispatcherPriority.Background);
            }
        }
        finally
        {
            await dispatcher.InvokeAsync(() =>
            {
                if (_isClosed || revision != _navigationUiRevision) return;
                _isBulkUpdatingItems = false;
                // Add時にCollectionView自身がフィルターするため、変更がなければ全行を作り直さない。
                if (_initialAppendFilterDirty) ApplyFilter();
                StatusBarText = Items.Count + Helpers.LocalizationHelper.GetString("ItemsSuffix", "個の項目");
                OnPropertyChanged(nameof(Items));
            }, DispatcherPriority.Background);
        }
    }

    private void CancelPendingUiWork()
    {
        _sortWorkCancellation?.Cancel(); _homeWorkCancellation?.Cancel();
        ++_sortRevision; ++_homeRevision; ++_itemsUpdateRevision;
        ++_navigationUiRevision;
    }

    private async Task SortItemsAsync()
    {
        if (_isClosed) return;
        _sortWorkCancellation?.Cancel(); _sortWorkCancellation?.Dispose();
        _sortWorkCancellation = new CancellationTokenSource();
        var ct = _sortWorkCancellation.Token;
        int revision = ++_sortRevision;
        var dispatcher = _cachedDispatcher;
        if (dispatcher == null) return;
        try
        {
            if (_isNavigating && _activeNavigationTask is { IsCompleted: false } loading)
                await loading.WaitAsync(ct);
            ct.ThrowIfCancellationRequested();
            if (dispatcher.CheckAccess()) await SortSnapshotAsync(ct, revision, dispatcher);
            else await dispatcher.InvokeAsync(() => SortSnapshotAsync(ct, revision, dispatcher)).Task.Unwrap();
        }
        catch (OperationCanceledException) { }
    }

    private async Task SortSnapshotAsync(CancellationToken ct, int revision, Dispatcher dispatcher)
    {
        ct.ThrowIfCancellationRequested();
        var path = CurrentPath;
        var source = Items;
        var original = source.ToArray();
        if (original.Length == 0) return;

        // 計算中は旧順序を表示し、確定した順序を一度の通知で反映する。
        bool Publish(Func<IReadOnlyList<FileSystemItem>> getSorted, Func<bool>? metadataIsCurrent = null)
        {
            if (_isClosed || ct.IsCancellationRequested || revision != _sortRevision || CurrentPath != path ||
                !ReferenceEquals(Items, source) || !source.SequenceEqual(original) || metadataIsCurrent?.Invoke() == false)
                return false;
            if (UiInteractionGate.IsActive) return true;
            if (IsItemsViewEditing)
            {
                ScheduleRefresh();
                return false;
            }
            var sorted = getSorted();
            if (original.SequenceEqual(sorted)) return false;
            if (source is not FileSystemItemCollection collection)
            {
                ReplaceItemsInPlace(sorted, ct);
                return false;
            }

            ItemsViewRefreshing?.Invoke(this, EventArgs.Empty);
            try
            {
                if (!ct.IsCancellationRequested && !_isClosed && revision == _sortRevision && ReferenceEquals(Items, source))
                    collection.ReplaceSnapshot(sorted, reordered: true);
            }
            finally { ItemsViewRefreshed?.Invoke(this, EventArgs.Empty); }
            return false;
        }

        async Task PublishAsync(Func<IReadOnlyList<FileSystemItem>> getSorted, Func<bool>? metadataIsCurrent = null)
        {
            while (await UiInteractionGate.TryWaitAsync(ct))
                if (!await dispatcher.InvokeAsync(() => Publish(getSorted, metadataIsCurrent), DispatcherPriority.Background))
                    return;
        }

        if (original.Length <= 128 && (_sortColumn != "Size" || original.All(i => i.IsDirectory || i.HasCachedSize)))
        {
            IReadOnlyList<FileSystemItem> SortSmall()
            {
                var small = original.ToList();
                SortItemList(small);
                return small;
            }
            if (IsItemsViewEditing || Publish(SortSmall)) await PublishAsync(SortSmall);
            return;
        }
        // 比較中にUIで名前やパスが変わっても、一回の並べ替えの規則・データを固定する。
        var entries = original.Select(item => (Original: item, SizeKnown: item.HasCachedSize, Metadata: new FileSystemItem
        {
            Name = item.Name, FullPath = item.FullPath, Extension = item.Extension,
            IsDirectory = item.IsDirectory, LastModified = item.LastModified, DeletedDate = item.DeletedDate,
            DateCreated = item.DateCreated,
            OriginalPath = item.OriginalPath, TagsText = item.TagsText,
            Size = item.HasCachedSize ? item.Size : 0
        })).ToArray();
        bool sizes = _sortColumn == "Size";
        var comparison = CreateItemComparison();
        await Task.Run(() =>
        {
            if (sizes)
                foreach (var entry in entries)
                {
                    ct.ThrowIfCancellationRequested();
                    if (entry.SizeKnown || entry.Metadata.IsDirectory) continue;
                    try { entry.Metadata.Size = new FileInfo(entry.Metadata.FullPath).Length; }
                    catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or ArgumentException) { entry.Metadata.Size = 0; }
                }
            ct.ThrowIfCancellationRequested();
            Array.Sort(entries, (x, y) => comparison(x.Metadata, y.Metadata));
        }, ct);
        await PublishAsync(() => entries.Select(e => e.Original).ToArray(), () => entries.All(e => e.Original.FullPath == e.Metadata.FullPath &&
                e.Original.Name == e.Metadata.Name && e.Original.Extension == e.Metadata.Extension &&
                e.Original.LastModified == e.Metadata.LastModified && e.Original.DeletedDate == e.Metadata.DeletedDate &&
                e.Original.DateCreated == e.Metadata.DateCreated &&
                e.Original.OriginalPath == e.Metadata.OriginalPath && e.Original.TagsText == e.Metadata.TagsText &&
                e.Original.IsDirectory == e.Metadata.IsDirectory));
    }

    private async Task PublishNavigationItemsAsync(IReadOnlyList<FileSystemItem> newItems, CancellationToken ct)
    {
        var dispatcher = _cachedDispatcher;
        if (dispatcher == null) return;
        int revision = _navigationUiRevision;
        bool published = false;
        while (!published)
        {
            await UiInteractionGate.WaitAsync(ct);
            published = await dispatcher.InvokeAsync(() =>
            {
                ct.ThrowIfCancellationRequested();
                if (_isClosed || revision != _navigationUiRevision) throw new OperationCanceledException();
                if (UiInteractionGate.IsActive) return false;
                // 別フォルダーへの移動では旧一覧の編集を終了してから切り替える。
                if (FilteredItemsView is System.ComponentModel.IEditableCollectionView editable)
                {
                    if (editable.IsAddingNew) editable.CancelNew();
                    if (editable.IsEditingItem)
                    {
                        if (editable.CanCancelEdit) editable.CancelEdit();
                        else editable.CommitEdit();
                    }
                }
                ct.ThrowIfCancellationRequested();
                if (_isClosed || revision != _navigationUiRevision) throw new OperationCanceledException();
                _initialAppendFilterDirty = false;
                _isBulkUpdatingItems = true;
                try { ((FileSystemItemCollection)Items).ReplaceSnapshot(newItems); }
                finally
                {
                    if (revision == _navigationUiRevision) _isBulkUpdatingItems = false;
                }
                ct.ThrowIfCancellationRequested();
                if (_isClosed || revision != _navigationUiRevision) throw new OperationCanceledException();
                if (_initialAppendFilterDirty)
                {
                    _initialAppendFilterDirty = false;
                    ApplyFilter();
                    // Refresh raises view notifications which can navigate again.
                    ct.ThrowIfCancellationRequested();
                    if (_isClosed || revision != _navigationUiRevision) throw new OperationCanceledException();
                }
                StatusBarText = Items.Count + Helpers.LocalizationHelper.GetString("ItemsSuffix", "個の項目");
                OnPropertyChanged(nameof(Items));
                return true;
            }, DispatcherPriority.Background);
        }
    }

    private Task<bool> ReplaceItemsInPlaceAsync(IReadOnlyList<FileSystemItem> newItems, CancellationToken ct)
        => ApplyItemsSnapshotAsync(newItems, ct, preserveView: false);

    private async Task<bool> ApplyItemsSnapshotAsync(IReadOnlyList<FileSystemItem> newItems, CancellationToken ct,
        bool preserveView, int? renameRevision = null)
    {
        var dispatcher = _cachedDispatcher;
        if (dispatcher == null) return false;
        int revision = 0, index = 0, removalIndex = -1;
        bool filterChanged = false;
        Dictionary<string, FileSystemItem> existing = null!;
        HashSet<FileSystemItem> membership = null!;
        HashSet<FileSystemItem> retainedItems = null!;
        bool started = await dispatcher.InvokeAsync(() =>
        {
            if (ct.IsCancellationRequested || _isClosed) return false;
            revision = ++_itemsUpdateRevision; _isBulkUpdatingItems = true;
            existing = Items.GroupBy(i => i.FullPath, StringComparer.OrdinalIgnoreCase).Where(g => g.Count() == 1)
                .ToDictionary(g => g.Key, g => g.First(), StringComparer.OrdinalIgnoreCase);
            foreach (var duplicate in newItems.GroupBy(i => i.FullPath, StringComparer.OrdinalIgnoreCase).Where(g => g.Count() > 1)) existing.Remove(duplicate.Key);
            membership = Items.ToHashSet();
            retainedItems = new HashSet<FileSystemItem>(newItems.Select(next =>
                existing.TryGetValue(next.FullPath, out var retained) && retained.IsDirectory == next.IsDirectory
                    ? retained : next), ReferenceEqualityComparer.Instance);
            removalIndex = Items.Count - 1;
            return true;
        }, DispatcherPriority.Background);
        if (!started) return false;
        bool done = false;
        try
        {
            while (!done)
            {
                if (!await UiInteractionGate.TryWaitAsync(ct)) return false;
                bool? result = await dispatcher.InvokeAsync<bool?>(() =>
                {
                    // Superseded watcher/operation snapshots are normal, not failures.
                    // Do not throw through Dispatcher and each awaiting Task for one cancellation.
                    if (ct.IsCancellationRequested || _isClosed || revision != _itemsUpdateRevision) return null;
                    if (UiInteractionGate.IsActive) return false;
                    if (IsItemsViewEditing || (preserveView && IsFileListArrowInputRecent) ||
                        (renameRevision.HasValue && renameRevision.Value != _itemsRenameRevision))
                    {
                        ScheduleRefresh();
                        return null;
                    }
                    var budget = Stopwatch.StartNew(); int count = 0;
                    // 並べ替えより先に消えた行を除去し、削除対象が末尾へ押し出されるのを防ぐ。
                    // 大量削除も通常の更新と同じ時間枠に収め、入力を処理できるようにする。
                    while (removalIndex >= 0 && count < 50 && budget.ElapsedMilliseconds < 8)
                    {
                        var item = Items[removalIndex];
                        if (!retainedItems.Contains(item))
                        {
                            membership.Remove(item); Items.RemoveAt(removalIndex);
                            ++count;
                        }
                        --removalIndex;
                    }
                    if (removalIndex >= 0) return false;
                    while (index < newItems.Count && count++ < 50 && budget.ElapsedMilliseconds < 8)
                    {
                        var next = newItems[index];
                        if (existing.TryGetValue(next.FullPath, out var retained) && retained.IsDirectory == next.IsDirectory)
                        {
                            if (!ReferenceEquals(retained, next))
                            {
                                if (preserveView) filterChanged |= RefreshRetainedItem(retained, next);
                                else retained.RefreshFrom(next);
                            }
                            next = retained;
                        }
                        if (index >= Items.Count || !ReferenceEquals(Items[index], next))
                        {
                            var oldIndex = membership.Contains(next) ? Items.IndexOf(next) : -1;
                            if (oldIndex >= 0) Items.Move(oldIndex, index);
                            else { Items.Insert(index, next); membership.Add(next); }
                        }
                        ++index;
                    }
                    while (index == newItems.Count && Items.Count > newItems.Count && count++ < 50 && budget.ElapsedMilliseconds < 8)
                    {
                        membership.Remove(Items[^1]); Items.RemoveAt(Items.Count - 1);
                    }
                    return index == newItems.Count && Items.Count == newItems.Count;
                }, DispatcherPriority.Background);
                if (!result.HasValue) return false;
                done = result.Value;
            }
            return true;
        }
        finally
        {
            await dispatcher.InvokeAsync(() =>
            {
                if (revision != _itemsUpdateRevision) return;
                _isBulkUpdatingItems = false;
                // A batch can stop because an edit/menu started between slices.
                // Its finally must not refresh the view it just agreed to hold:
                // a queued refresh can otherwise reset the grid during rename
                // reconciliation, after the editor has been removed.
                if (ct.IsCancellationRequested || _isClosed) return;
                if (!done || IsItemsViewEditing || (preserveView && IsFileListArrowInputRecent) ||
                    (renameRevision.HasValue && renameRevision.Value != _itemsRenameRevision))
                    ScheduleRefresh();
                else RefreshAfterItemsSnapshot(preserveView, filterChanged);
                OnPropertyChanged(nameof(Items));
                StatusBarText = Items.Count + Helpers.LocalizationHelper.GetString("ItemsSuffix", "個の項目");
            }, DispatcherPriority.Background);
        }
    }

    private void RequestHomeWidgetsRefresh()
    {
        if (!IsAutomaticRefreshEnabled) { _deferredHomeRefresh = true; return; }
        PendingHomeWidgets = RefreshHomeWidgetsAsync();
    }
    private async Task RefreshHomeWidgetsAsync()
    {
        _homeWorkCancellation?.Cancel(); _homeWorkCancellation?.Dispose();
        _homeWorkCancellation = new CancellationTokenSource();
        var ct = _homeWorkCancellation.Token; int revision = ++_homeRevision;
        bool quick = IsQuickAccessWidgetEnabled, recent = IsRecentFilesWidgetEnabled;
        if (!quick) { PinnedFolders.Clear(); RecentFoldersList.Clear(); }
        if (!recent) RecentFilesList.Clear();
        if (!quick && !recent) return;
        var favorites = (_favoriteService?.GetFavorites() ?? []).Select(f => new FavoriteItem { Id = f.Id, Name = f.Name, NameResourceKey = f.NameResourceKey, Path = f.Path }).ToArray();
        var usages = GetQuickAccessRecentFolderPathsSnapshot();
        var history = _recentFiles.ToArray();
        var windowsRecentFilePaths = WindowsRecentFilePaths;
        int maxCount = GetQuickAccessRecentFoldersMaxCount();
        // 各ウィジェットは取得できたものから表示する。遅いリンク・共有フォルダーが
        // 他のウィジェットの初回表示まで止めないよう、まとめて公開しない。
        async Task ReadAndPublishAsync<T>(Func<List<T>> read, System.Collections.ObjectModel.ObservableCollection<T> target)
        {
            try
            {
                var data = await HomeWorker.RunAsync(read, ct);
                await _cachedDispatcher!.InvokeAsync(() =>
                {
                    if (_isClosed || !IsHomePage || ct.IsCancellationRequested || revision != _homeRevision) return;
                    if (!IsAutomaticRefreshEnabled) { _deferredHomeRefresh = true; return; }
                    target.Clear(); foreach (var item in data) target.Add(item);
                }, DispatcherPriority.Background);
            }
            catch (OperationCanceledException) { }
            catch (Exception ex) { Trace.TraceError($"ホームの読み込みに失敗: {ex}"); }
        }
        await Task.WhenAll(
            quick ? ReadAndPublishAsync(() => ReadPinnedFolders(favorites, ct), PinnedFolders) : Task.CompletedTask,
            quick ? ReadAndPublishAsync(() => ReadRecentFolders(usages, maxCount, ct), RecentFoldersList) : Task.CompletedTask,
            recent ? ReadAndPublishAsync(() => ReadRecentFiles(history, windowsRecentFilePaths, ct), RecentFilesList) : Task.CompletedTask);
    }
}

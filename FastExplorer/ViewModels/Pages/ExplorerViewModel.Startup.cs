using System.IO;
using System.Windows.Threading;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;

namespace FastExplorer.ViewModels.Pages;

public partial class ExplorerViewModel
{
    private bool _restoringInitialPath;

    internal void RestoreInitialPath(string path)
    {
        // 復元時はパスだけを反映し、まだ開いていないフォルダーの監視を始めない。
        _restoringInitialPath = true;
        try
        {
            CurrentPath = path;
            IsHomePage = false;
        }
        finally { _restoringInitialPath = false; }
    }

    internal void StartWatchingInitialFolder() => UpdateFileSystemWatcher(CurrentPath);

    internal bool TryDisplayStartupItems(string path)
    {
        // 復元された空の詳細一覧だけに使う。表示形式や順序を変更済みのタブは
        // 通常のナビゲーションで読み込み、準備が遅い先読みもここでは待たない。
        if (_isClosed || !IsTabVisible || UiInteractionGate.IsActive || IsNavigationPending || !NavigationPathIdentity.Equals(CurrentPath, path) ||
            IsHomePage || IsTagView || IsRecycleBinView || IsDownloadsView ||
            ViewMode != ViewMode.Details || _sortColumn != "Name" || !_sortAscending ||
            !string.IsNullOrWhiteSpace(SearchText) || FilteredItemsView is not { } view ||
            view.GroupDescriptions?.Count != 0 || view.SortDescriptions.Count != 0 ||
            Items is not FileSystemItemCollection { Count: 0 } items || _cachedDispatcher is not { } dispatcher ||
            !dispatcher.CheckAccess()) return false;

        // ダウンロードは更新日時順に切り替えるため、通常の読み込みへ渡す。
        var downloads = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), "Downloads");
        if (NavigationPathIdentity.Equals(path, downloads)) return false;
        if (!StartupDirectoryPrefetch.Shared.TryTakeReady(path, 8192, out var prepared)) return false;

        CancelPendingUiWork();
        ++_tagRefreshGeneration;
        _navigationCancellationTokenSource?.Cancel();
        _navigationCancellationTokenSource?.Dispose();
        _navigationCancellationTokenSource = new CancellationTokenSource();
        var ct = _navigationCancellationTokenSource.Token;
        int revision = _navigationUiRevision;
        _isBulkUpdatingItems = true;
        try { items.Initialize(prepared!); }
        finally { if (revision == _navigationUiRevision) _isBulkUpdatingItems = false; }
        if (_isClosed || ct.IsCancellationRequested || revision != _navigationUiRevision) return false;

        _loadingIndicatorNonce++;
        IsLoading = false;
        StatusBarText = Items.Count + LocalizationHelper.GetString("ItemsSuffix", "個の項目");
        OnPropertyChanged(nameof(Items));
        // 初回レイアウトへ一覧を間に合わせ、タグの準備は描画後に始める。
        PendingInitialTags = dispatcher.InvokeAsync(async () =>
        {
            if (!_isClosed && !ct.IsCancellationRequested)
            {
                UpdateFileSystemWatcher(path);
                await RefreshInitialTagsAsync(ct);
            }
        }, DispatcherPriority.Background).Task.Unwrap();
        return true;
    }
}

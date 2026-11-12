using FastExplorer.Services;

namespace FastExplorer.ViewModels.Pages;

public partial class ExplorerViewModel
{
    // 単独で使うViewModelは従来通り更新する。タブの所有者が表示状態を管理する。
    internal bool IsTabVisible { get; private set; } = true;
    private bool _keepHiddenTabUpdated;
    internal bool IsAutomaticRefreshEnabled => IsTabVisible || _keepHiddenTabUpdated;
    private bool _deferredFolderRefresh, _deferredTagRefresh, _deferredHomeRefresh;

    internal void SetTabVisible(bool visible)
    {
        if (_isClosed || IsTabVisible == visible) return;
        bool wasEnabled = IsAutomaticRefreshEnabled;
        IsTabVisible = visible;
        _cloudStatus?.SetActive(visible);
        UpdateAutomaticRefreshState(wasEnabled);
    }

    internal void SetKeepHiddenTabUpdated(bool enabled)
    {
        if (_isClosed || _keepHiddenTabUpdated == enabled) return;
        bool wasEnabled = IsAutomaticRefreshEnabled;
        _keepHiddenTabUpdated = enabled;
        UpdateAutomaticRefreshState(wasEnabled);
    }

    private void UpdateAutomaticRefreshState(bool wasEnabled)
    {
        if (wasEnabled == IsAutomaticRefreshEnabled) return;
        if (!IsAutomaticRefreshEnabled)
        {
            if (_watcherPath != null && NetworkBrowserService.IsRemoteFileSystemPath(_watcherPath))
            {
                CleanupFileSystemWatcher();
                _deferredFolderRefresh = true;
            }
            if (_refreshPending) _deferredFolderRefresh = true;
            _refreshTimer?.Stop();
            _refreshPending = false;
            return;
        }

        if (_deferredFolderRefresh)
        {
            _deferredFolderRefresh = false;
            _deferredTagRefresh = false; // 一覧の再取得でタグも更新する。
            ScheduleRefresh();
        }
        else if (_deferredTagRefresh)
        {
            _deferredTagRefresh = false;
            _ = RefreshTagsAsync();
        }
        if (_deferredHomeRefresh)
        {
            _deferredHomeRefresh = false;
            if (IsHomePage) RequestHomeWidgetsRefresh();
        }
    }

    internal Task RequestAutomaticRefreshAsync()
    {
        if (_isClosed) return Task.CompletedTask;
        if (!IsAutomaticRefreshEnabled)
        {
            _deferredFolderRefresh = true;
            return Task.CompletedTask;
        }
        return Refresh(showProgressRing: false);
    }
}

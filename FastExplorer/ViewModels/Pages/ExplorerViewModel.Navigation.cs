using FastExplorer.Helpers;

namespace FastExplorer.ViewModels.Pages;

public partial class ExplorerViewModel
{
    internal Func<string, bool, Task<ExplorerViewModel>?>? NavigationRedirect { get; set; }
    internal int NavigationRequestVersion { get; private set; }
    internal bool IsNavigationPending => _activeNavigationTask is { IsCompleted: false };
    internal bool NavigationErrorReported { get; set; }
    public ExplorerViewModel? LastNavigationDestination { get; private set; }
    private int _redirectRevision;
    private bool _isNetworkSearchPending;
    public bool IsNetworkSearchPending
    {
        get => _isNetworkSearchPending;
        private set
        {
            if (SetProperty(ref _isNetworkSearchPending, value))
            {
                OnPropertyChanged(nameof(IsNavigationBusy));
                UpdateNavigationButtonsState();
            }
        }
    }
    public bool IsNavigationBusy => IsLoading || IsNetworkSearchPending;
    partial void OnIsLoadingChanged(bool value) => OnPropertyChanged(nameof(IsNavigationBusy));

    private async Task<bool> CompleteNavigationRequestAsync(Task<bool> task, int version)
    {
        try { return await task; }
        finally { if (version == NavigationRequestVersion) IsNetworkSearchPending = false; }
    }

    private bool CancelPendingNetworkSearch()
    {
        if (!IsNetworkSearchPending) return false;
        ++NavigationRequestVersion;
        _navigationCancellationTokenSource?.Cancel();
        CancelPendingUiWork();
        _loadingIndicatorNonce++;
        _pendingNetworkPath = null;
        _isNavigating = false;
        _isBulkUpdatingItems = false;
        IsLoading = false;
        IsNetworkSearchPending = false;
        return true;
    }

    private bool TryRedirectNavigation(string path, bool preserveHistory = false)
    {
        var task = NavigationRedirect?.Invoke(NavigationPathIdentity.Normalize(path), preserveHistory);
        if (task == null) return false;
        _activeNavigationTask = CompleteRedirectAsync(task);
        return true;
    }

    private async Task CompleteRedirectAsync(Task<ExplorerViewModel> task)
    {
        int revision = ++_redirectRevision;
        var destination = await task;
        if (revision == _redirectRevision) LastNavigationDestination = destination;
    }
}

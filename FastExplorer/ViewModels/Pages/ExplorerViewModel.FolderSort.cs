namespace FastExplorer.ViewModels.Pages;

public partial class ExplorerViewModel
{
    internal event EventHandler? FolderSortModeChanging;
    internal event EventHandler? FolderSortModeApplied;

    private async void OnFolderSortModeChanged(object? sender, EventArgs e)
    {
        if (_isClosed || _cachedDispatcher == null) return;
        if (!_cachedDispatcher.CheckAccess())
        {
            await _cachedDispatcher.InvokeAsync(() => OnFolderSortModeChanged(sender, e));
            return;
        }
        FolderSortModeChanging?.Invoke(this, EventArgs.Empty);
        // 同じ項目を並べ直すだけ。列・方向・ファイル列挙・アイコン取得は変更しない。
        SortItems();
        var pending = PendingSort;
        await pending;
        if (!_isClosed && ReferenceEquals(pending, PendingSort))
            FolderSortModeApplied?.Invoke(this, EventArgs.Empty);
    }
}

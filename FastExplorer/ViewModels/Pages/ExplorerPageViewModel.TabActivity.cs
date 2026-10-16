using FastExplorer.Models;

namespace FastExplorer.ViewModels.Pages;

public partial class ExplorerPageViewModel
{
    private readonly HashSet<ExplorerViewModel> _visibleTabModels = new();
    private readonly HashSet<ExplorerViewModel> _managedTabModels = new();

    private void TrackTabActivity()
    {
        foreach (var tabs in new[] { Tabs, LeftPaneTabs, RightPaneTabs })
            tabs.CollectionChanged += (_, e) =>
            {
                if (e.NewItems != null)
                    foreach (ExplorerTab tab in e.NewItems)
                        if (!_visibleTabModels.Contains(tab.ViewModel)) tab.ViewModel.SetTabVisible(false);
                UpdateTabActivity();
                UpdateBackgroundTabRefreshPolicy();
            };
        if (_windowSettingsService != null)
            _windowSettingsService.BackgroundTabRefreshChanged += (_, _) => UpdateBackgroundTabRefreshPolicy();
    }

    private void UpdateBackgroundTabRefreshPolicy()
    {
        var tabs = Tabs.Concat(LeftPaneTabs).Concat(RightPaneTabs).Distinct().ToArray();
        var models = tabs.Select(tab => tab.ViewModel).ToHashSet();
        var settings = _windowSettingsService?.GetSettings();
        var mode = settings?.BackgroundTabRefreshMode ?? BackgroundTabRefreshMode.WhenManyTabs;
        bool keepUpdated = mode == BackgroundTabRefreshMode.AlwaysUpdate ||
            mode == BackgroundTabRefreshMode.WhenManyTabs && tabs.Length < (settings?.BackgroundTabRefreshThreshold ?? 5);

        foreach (var model in _managedTabModels.Except(models)) model.SetKeepHiddenTabUpdated(false);
        foreach (var model in models) model.SetKeepHiddenTabUpdated(keepUpdated);
        _managedTabModels.Clear();
        _managedTabModels.UnionWith(models);
    }

    private void UpdateTabActivity()
    {
        var visible = new HashSet<ExplorerViewModel>();
        void Add(ExplorerTab? tab, IEnumerable<ExplorerTab> tabs)
        {
            if (tab != null && tabs.Contains(tab)) visible.Add(tab.ViewModel);
        }
        if (IsSplitPaneEnabled)
        {
            Add(SelectedLeftPaneTab, LeftPaneTabs);
            Add(SelectedRightPaneTab, RightPaneTabs);
        }
        else Add(SelectedTab, Tabs);

        foreach (var model in _visibleTabModels.Except(visible)) model.SetTabVisible(false);
        // 表示状態を書き換えるのは、今回と直前の表示対象だけにする。
        foreach (var model in visible) model.SetTabVisible(true);
        _visibleTabModels.Clear();
        _visibleTabModels.UnionWith(visible);
    }
}

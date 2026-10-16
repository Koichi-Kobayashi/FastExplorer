using FastExplorer.Models;

namespace FastExplorer.ViewModels.Pages;

public partial class ExplorerPageViewModel
{
    private readonly HashSet<ExplorerViewModel> _visibleTabModels = new();

    private void TrackTabActivity()
    {
        foreach (var tabs in new[] { Tabs, LeftPaneTabs, RightPaneTabs })
            tabs.CollectionChanged += (_, e) =>
            {
                if (e.NewItems != null)
                    foreach (ExplorerTab tab in e.NewItems)
                        if (!_visibleTabModels.Contains(tab.ViewModel)) tab.ViewModel.SetTabVisible(false);
                UpdateTabActivity();
            };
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
        // 切り替えのたびに全タブを走査せず、表示対象（最大2つ）だけを再開する。
        foreach (var model in visible) model.SetTabVisible(true);
        _visibleTabModels.Clear();
        _visibleTabModels.UnionWith(visible);
    }
}

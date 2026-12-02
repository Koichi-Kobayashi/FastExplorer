using System.Collections.ObjectModel;
using System.Collections.Specialized;
using FastExplorer.Models;

namespace FastExplorer.ViewModels.Pages;

public partial class ExplorerPageViewModel
{
    private readonly TabSelectionHistory _primaryTabHistory = new();
    private readonly TabSelectionHistory _rightTabHistory = new();
    private bool _changingTabHistoryLayout;
    private bool _navigatingTabHistory;
    private bool _closingTabs;

    private bool IsRightTabHistoryActive => IsSplitPaneEnabled && ActivePane == ActivePaneRight;
    private TabSelectionHistory ActiveTabHistory => IsRightTabHistoryActive ? _rightTabHistory : _primaryTabHistory;

    public bool CanGoBackInTabHistory => ActiveTabHistory.Peek(-1) != null;
    public bool CanGoForwardInTabHistory => ActiveTabHistory.Peek(1) != null;

    private void NotifyTabHistory()
    {
        OnPropertyChanged(nameof(CanGoBackInTabHistory));
        OnPropertyChanged(nameof(CanGoForwardInTabHistory));
    }

    private void RecordTabSelection(ExplorerTab? tab, ObservableCollection<ExplorerTab> tabs)
    {
        if (_isInitializing || _isRestoringTabs || _isTransferringPaneTabs ||
            _changingTabHistoryLayout || _navigatingTabHistory || _closingTabs) return;
        if (RecordTabSelectionCore(tab, tabs)) NotifyTabHistory();
    }

    private bool RecordTabSelectionCore(ExplorerTab? tab, ObservableCollection<ExplorerTab> tabs) =>
        tab != null && tabs.Contains(tab) &&
        (tabs == RightPaneTabs ? _rightTabHistory : _primaryTabHistory).Record(tab.Id);

    private void TabHistoryCollectionChanged(ObservableCollection<ExplorerTab> tabs, NotifyCollectionChangedEventArgs e)
    {
        if (_isRestoringTabs || _isTransferringPaneTabs || _changingTabHistoryLayout) return;
        var history = tabs == RightPaneTabs ? _rightTabHistory : _primaryTabHistory;
        if (e.Action == NotifyCollectionChangedAction.Reset)
            history.Clear();
        else if (e.Action is NotifyCollectionChangedAction.Remove or NotifyCollectionChangedAction.Replace)
            history.RemoveUnavailable(id => e.OldItems!.Cast<ExplorerTab>().Any(tab => tab.Id == id));
        else return;
        if (!_closingTabs) NotifyTabHistory();
    }

    private void SyncTabHistory(ObservableCollection<ExplorerTab> tabs, ExplorerTab? selected)
    {
        var history = tabs == RightPaneTabs ? _rightTabHistory : _primaryTabHistory;
        var ids = tabs.Select(tab => tab.Id).ToHashSet();
        history.RemoveUnavailable(id => !ids.Contains(id));
        RecordTabSelectionCore(selected, tabs);
    }

    private void SyncVisibleTabHistories()
    {
        if (IsSplitPaneEnabled)
        {
            SyncTabHistory(LeftPaneTabs, SelectedLeftPaneTab);
            SyncTabHistory(RightPaneTabs, SelectedRightPaneTab);
        }
        else
        {
            SyncTabHistory(Tabs, SelectedTab);
            _rightTabHistory.Clear();
        }
        NotifyTabHistory();
    }

    private void CloseTabsAndSyncHistory(ExplorerTab? tab, Action<ExplorerTab?> close)
    {
        if (tab == null || FindTabCollection(tab) is not { } tabs) return;
        _closingTabs = true;
        try { close(tab); }
        finally
        {
            _closingTabs = false;
            SyncTabHistory(tabs, tabs == RightPaneTabs ? SelectedRightPaneTab :
                tabs == LeftPaneTabs ? SelectedLeftPaneTab : SelectedTab);
            NotifyTabHistory();
        }
    }

    internal ExplorerTab? NavigateTabHistory(int direction)
    {
        var history = ActiveTabHistory;
        if (history.Peek(direction) is not { } id) return null;
        bool right = IsRightTabHistoryActive;
        var tabs = right ? RightPaneTabs : IsSplitPaneEnabled ? LeftPaneTabs : Tabs;
        if (tabs.FirstOrDefault(item => item.Id == id) is not { } tab) return null;

        _navigatingTabHistory = true;
        try
        {
            var groups = right ? RightPaneTabGroups : TabGroups;
            if (tab.GroupId is { } groupId && groups.FirstOrDefault(group => group.Id == groupId) is { } group)
                group.IsExpanded = true;
            if (right) SelectedRightPaneTab = tab;
            else if (IsSplitPaneEnabled) SelectedLeftPaneTab = tab;
            else SelectedTab = tab;
            history.Move(direction);
        }
        finally { _navigatingTabHistory = false; }
        NotifyTabHistory();
        return tab;
    }
}

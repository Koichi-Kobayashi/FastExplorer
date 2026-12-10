using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Windows;
using System.Windows.Threading;
using FastExplorer.Models;
using FastExplorer.Services;
using Wpf.Ui.Controls;

namespace FastExplorer.ViewModels.Pages;

public partial class ExplorerPageViewModel
{
    // Single and the left split pane exchange the same tabs; their group definitions travel with them.
    public ObservableCollection<TabGroup> TabGroups { get; } = new();
    public ObservableCollection<TabGroup> RightPaneTabGroups { get; } = new();

    private readonly HashSet<ExplorerTab> _groupTrackedTabs = new();
    private DispatcherOperation? _groupLockNormalization;

    private void TrackTabGroupMemberships()
    {
        foreach (var tabs in new[] { Tabs, LeftPaneTabs, RightPaneTabs })
            tabs.CollectionChanged += (_, _) =>
            {
                if (!_isRestoringTabs) SyncTabGroupMemberships();
            };
    }

    private void SyncTabGroupMemberships()
    {
        var current = Tabs.Concat(LeftPaneTabs).Concat(RightPaneTabs).ToHashSet();
        foreach (var tab in _groupTrackedTabs.Except(current).ToArray())
        {
            PropertyChangedEventManager.RemoveHandler(tab, GroupMembershipChanged, nameof(ExplorerTab.GroupId));
            _groupTrackedTabs.Remove(tab);
        }
        foreach (var tab in current.Except(_groupTrackedTabs))
        {
            PropertyChangedEventManager.AddHandler(tab, GroupMembershipChanged, nameof(ExplorerTab.GroupId));
            _groupTrackedTabs.Add(tab);
        }
    }

    private void GroupMembershipChanged(object? sender, PropertyChangedEventArgs e)
    {
        // Native membership transactions finish before enforcing the application's lock order.
        // This covers native menus as well as both header presentations without duplicating group logic.
        if (_groupLockNormalization?.Status == DispatcherOperationStatus.Pending) return;
        var dispatcher = Application.Current?.Dispatcher;
        if (dispatcher == null) return;
        _groupLockNormalization = dispatcher.BeginInvoke(DispatcherPriority.ContextIdle, new Action(() =>
        {
            _groupLockNormalization = null;
            foreach (var tabs in new[] { Tabs, LeftPaneTabs, RightPaneTabs }) NormalizeTabLocks(tabs);
        }));
    }

    private void RestoreTabGroups(WindowSettings settings)
    {
        RestoreGroups(IsSplitPaneEnabled ? settings.LeftPaneTabGroups : settings.TabGroups, TabGroups);
        RestoreGroups(settings.RightPaneTabGroups, RightPaneTabGroups);
    }

    private static void RestoreGroups(List<TabGroupSession>? saved, ObservableCollection<TabGroup> groups)
    {
        groups.Clear();
        foreach (var snapshot in saved ?? new())
            if (snapshot != null && !string.IsNullOrEmpty(snapshot.Id) && !groups.Any(g => g.Id == snapshot.Id))
                groups.Add(snapshot.Restore());
    }

    public void NormalizeTabLocks(ObservableCollection<ExplorerTab> tabs)
    {
        var selected = SelectedTab;
        var left = SelectedLeftPaneTab;
        var right = SelectedRightPaneTab;
        var initializing = _isInitializing;
        _isInitializing = true;
        try
        {
            TabOrderRules.NormalizeLocks(tabs);
            SelectedTab = selected;
            SelectedLeftPaneTab = left;
            SelectedRightPaneTab = right;
        }
        finally { _isInitializing = initializing; }
    }
}

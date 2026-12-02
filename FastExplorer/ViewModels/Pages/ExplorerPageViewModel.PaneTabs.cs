using System.Collections.ObjectModel;
using FastExplorer.Models;
using Wpf.Ui.Controls;

namespace FastExplorer.ViewModels.Pages;

public partial class ExplorerPageViewModel
{
    private bool _isTransferringPaneTabs;

    public bool CanMoveTabToPane(ExplorerTab? tab, bool right, string? groupId = null,
        bool explicitGroup = false, ExplorerTab? anchor = null, bool after = true) =>
        IsSplitPaneEnabled && tab != null &&
        (right ? LeftPaneTabs : RightPaneTabs).Contains(tab) &&
        !(right ? RightPaneTabs : LeftPaneTabs).Contains(tab) &&
        (anchor == null || (right ? RightPaneTabs : LeftPaneTabs).Contains(anchor)) &&
        !(tab.IsLocked && anchor?.IsLocked == false && after) &&
        (!explicitGroup || groupId == null || (right ? RightPaneTabGroups : TabGroups).Any(g => g.Id == groupId));

    /// <summary>Transfer the existing tab without closing its view model or rebuilding its state.</summary>
    public bool MoveTabToPane(ExplorerTab tab, bool right, string? groupId = null,
        bool explicitGroup = false, ExplorerTab? anchor = null, bool after = true)
    {
        if (!CanMoveTabToPane(tab, right, groupId, explicitGroup, anchor, after)) return false;
        var groups = right ? RightPaneTabGroups : TabGroups;
        var membership = explicitGroup ? groupId : groups.Any(g => g.Id == tab.GroupId) ? tab.GroupId : null;
        return TransferTabsToPane([tab], right, membership, anchor, after);
    }

    public bool CanMoveTabGroupToPane(TabGroup group, bool right, ExplorerTab? anchor = null) =>
        IsSplitPaneEnabled && (right ? TabGroups : RightPaneTabGroups).Contains(group) &&
        (right ? TabGroups : RightPaneTabGroups).Count(g => g.Id == group.Id) == 1 &&
        !string.IsNullOrEmpty(group.Id) && (right ? LeftPaneTabs : RightPaneTabs).Any(t => t.GroupId == group.Id) &&
        !(right ? RightPaneTabGroups : TabGroups).Contains(group) &&
        (anchor == null || (right ? RightPaneTabs : LeftPaneTabs).Contains(anchor));

    public bool MoveTabGroupToPane(TabGroup group, bool right, ExplorerTab? anchor = null, bool after = true)
    {
        if (!CanMoveTabGroupToPane(group, right, anchor)) return false;
        var members = (right ? LeftPaneTabs : RightPaneTabs).Where(t => t.GroupId == group.Id).ToArray();
        return TransferTabsToPane(members, right, group.Id, anchor, after, group);
    }

    private bool TransferTabsToPane(ExplorerTab[] moving, bool right, string? membership,
        ExplorerTab? anchor, bool after, TabGroup? movingGroup = null)
    {
        var selectedSource = right ? SelectedLeftPaneTab : SelectedRightPaneTab;
        var tab = selectedSource != null && moving.Contains(selectedSource) ? selectedSource : moving[0];
        var source = right ? LeftPaneTabs : RightPaneTabs;
        var destination = right ? RightPaneTabs : LeftPaneTabs;
        var groups = right ? RightPaneTabGroups : TabGroups;
        var sourceGroups = right ? TabGroups : RightPaneTabGroups;
        var sourceGroupSnapshot = sourceGroups.ToArray();
        var destinationGroupSnapshot = groups.ToArray();
        var definition = movingGroup;
        if (definition != null && (groups.Any(g => g.Id == definition.Id) || destination.Any(t => t.GroupId == definition.Id)))
        {
            definition = (TabGroup)definition.CloneCurrentValue();
            definition.Id = Guid.NewGuid().ToString();
            membership = definition.Id;
        }
        var group = movingGroup == null ? groups.FirstOrDefault(g => g.Id == membership) : null;
        var wasExpanded = group?.IsExpanded;
        var sourceSnapshot = source.ToArray();
        // 移動中はバインド先の選択とGroupIdが変わるため、閉じる場合と同じ選択先を先に決める。
        var remaining = sourceSnapshot.Except(moving).ToArray();
        var sourceFallback = selectedSource == null ? remaining.FirstOrDefault()
            : remaining.Contains(selectedSource) ? selectedSource
            : FindTabAfterRemoval(remaining,
                sourceSnapshot.TakeWhile(item => item != selectedSource).Count(item => !moving.Contains(item)),
                selectedSource.GroupId);
        var destinationSnapshot = destination.ToArray();
        var oldGroups = moving.Select(t => t.GroupId).ToArray();
        var left = SelectedLeftPaneTab;
        var rightSelection = SelectedRightPaneTab;
        var oldPane = ActivePane;
        var initializing = _isInitializing;
        var transferring = _isTransferringPaneTabs;
        _isInitializing = true;
        _isTransferringPaneTabs = true;
        try
        {
            int index = anchor == null ? destination.Count : destination.IndexOf(anchor) + (after ? 1 : 0);
            // A group remains one section; appending to it means after its last member.
            var members = destination.Where(t => t.GroupId == membership).ToArray();
            if (movingGroup == null && membership != null && members.Length > 0)
                index = Math.Clamp(index, destination.IndexOf(members[0]), destination.IndexOf(members[^1]) + 1);
            if (definition != null)
            {
                sourceGroups.Remove(movingGroup!);
                groups.Add(definition);
            }
            foreach (var item in moving)
            {
                source.Remove(item);
                item.GroupId = membership;
                destination.Insert(index++, item);
            }
            TabOrderRules.NormalizeLocks(destination);
            if (source.Count == 0) CreateHomeTabForPane(right);
            var fallback = sourceFallback ?? source.FirstOrDefault();
            // Collection bindings can select transient neighbors. Do not queue pane activation for those.
            if (right) { SelectedLeftPaneTab = fallback; SelectedRightPaneTab = tab; }
            else { SelectedRightPaneTab = fallback; SelectedLeftPaneTab = tab; }
            if (group != null) group.IsExpanded = true;
            ActivePane = right ? 2 : 0;
            if (TabSettingsService is { } service) SaveTabSession(service.GetSettings());
            return true;
        }
        catch (Exception exception)
        {
            System.Diagnostics.Trace.TraceError("Tab pane transfer failed: {0}", exception);
            foreach (var added in source.Except(sourceSnapshot).ToArray()) CleanupTab(added);
            for (int i = 0; i < moving.Length; i++) moving[i].GroupId = oldGroups[i];
            RestorePane(destination, destinationSnapshot);
            RestorePane(source, sourceSnapshot);
            if (movingGroup != null)
            {
                sourceGroups.Clear(); foreach (var item in sourceGroupSnapshot) sourceGroups.Add(item);
                groups.Clear(); foreach (var item in destinationGroupSnapshot) groups.Add(item);
            }
            if (group != null && wasExpanded.HasValue) group.IsExpanded = wasExpanded.Value;
            SelectedLeftPaneTab = left;
            SelectedRightPaneTab = rightSelection;
            ActivePane = oldPane;
            return false;
        }
        finally
        {
            _isInitializing = initializing;
            _isTransferringPaneTabs = transferring;
            if (!transferring)
            {
                SyncVisibleTabHistories();
                // 中間状態で非表示化・自動更新の停止再開・初回読み込みを繰り返さない。
                // 失敗して元へ戻した場合も、確定した左右の選択を一度ずつ反映する。
                UpdateTabActivity(initializeNewTabs: true);
                UpdateBackgroundTabRefreshPolicy();
                HandleTabSelectionChanged(SelectedLeftPaneTab);
                HandleTabSelectionChanged(SelectedRightPaneTab);
                UpdateViewModeSubscriptionAndNotify();
            }
        }
    }

    private static void RestorePane(ObservableCollection<ExplorerTab> tabs, ExplorerTab[] snapshot)
    {
        tabs.Clear();
        foreach (var tab in snapshot) tabs.Add(tab);
    }
}

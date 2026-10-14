using System.Collections.ObjectModel;
using FastExplorer.Models;

namespace FastExplorer.ViewModels.Pages;

public partial class ExplorerPageViewModel
{
    public bool CanMoveTabToPane(ExplorerTab? tab, bool right, string? groupId = null,
        bool explicitGroup = false, ExplorerTab? anchor = null) =>
        IsSplitPaneEnabled && tab != null &&
        (right ? LeftPaneTabs : RightPaneTabs).Contains(tab) &&
        !(right ? RightPaneTabs : LeftPaneTabs).Contains(tab) &&
        (anchor == null || (right ? RightPaneTabs : LeftPaneTabs).Contains(anchor)) &&
        !(tab.IsLocked && anchor?.IsLocked == false) &&
        (!explicitGroup || groupId == null || (right ? RightPaneTabGroups : TabGroups).Any(g => g.Id == groupId));

    /// <summary>Transfer the existing tab without closing its view model or rebuilding its state.</summary>
    public bool MoveTabToPane(ExplorerTab tab, bool right, string? groupId = null,
        bool explicitGroup = false, ExplorerTab? anchor = null, bool after = true)
    {
        if (!CanMoveTabToPane(tab, right, groupId, explicitGroup, anchor)) return false;
        var source = right ? LeftPaneTabs : RightPaneTabs;
        var destination = right ? RightPaneTabs : LeftPaneTabs;
        var groups = right ? RightPaneTabGroups : TabGroups;
        var membership = explicitGroup ? groupId : groups.Any(g => g.Id == tab.GroupId) ? tab.GroupId : null;
        var group = groups.FirstOrDefault(g => g.Id == membership);
        var wasExpanded = group?.IsExpanded;
        var sourceSnapshot = source.ToArray();
        var destinationSnapshot = destination.ToArray();
        var oldGroup = tab.GroupId;
        var left = SelectedLeftPaneTab;
        var rightSelection = SelectedRightPaneTab;
        var oldPane = ActivePane;
        var initializing = _isInitializing;
        _isInitializing = true;
        try
        {
            int index = anchor == null ? destination.Count : destination.IndexOf(anchor) + (after ? 1 : 0);
            // A group remains one section; appending to it means after its last member.
            var members = destination.Where(t => t.GroupId == membership).ToArray();
            if (membership != null && members.Length > 0)
                index = Math.Clamp(index, destination.IndexOf(members[0]), destination.IndexOf(members[^1]) + 1);
            source.Remove(tab);
            tab.GroupId = membership;
            destination.Insert(index, tab);
            TabOrderRules.NormalizeLocks(destination);
            if (source.Count == 0) CreateHomeTabForPane(right);
            var fallback = source.Contains(right ? left! : rightSelection!) ? (right ? left : rightSelection) : source.FirstOrDefault();
            // Collection bindings can select transient neighbors. Do not queue pane activation for those.
            if (right) { SelectedLeftPaneTab = fallback; SelectedRightPaneTab = tab; }
            else { SelectedRightPaneTab = fallback; SelectedLeftPaneTab = tab; }
            if (group != null) group.IsExpanded = true;
            HandleTabSelectionChanged(tab);
            UpdateViewModeSubscriptionAndNotify();
            ActivePane = right ? 2 : 0;
            if (TabSettingsService is { } service) SaveTabSession(service.GetSettings());
            return true;
        }
        catch
        {
            foreach (var added in source.Except(sourceSnapshot).ToArray()) CleanupTab(added);
            tab.GroupId = oldGroup;
            RestorePane(destination, destinationSnapshot);
            RestorePane(source, sourceSnapshot);
            if (group != null && wasExpanded.HasValue) group.IsExpanded = wasExpanded.Value;
            SelectedLeftPaneTab = left;
            SelectedRightPaneTab = rightSelection;
            ActivePane = oldPane;
            return false;
        }
        finally { _isInitializing = initializing; }
    }

    private static void RestorePane(ObservableCollection<ExplorerTab> tabs, ExplorerTab[] snapshot)
    {
        tabs.Clear();
        foreach (var tab in snapshot) tabs.Add(tab);
    }
}

using System.Collections.ObjectModel;
using FastExplorer.Helpers;
using FastExplorer.Models;

namespace FastExplorer.ViewModels.Pages;

public partial class ExplorerPageViewModel
{
    private readonly Dictionary<ExplorerTab, (string Path, Task<ExplorerViewModel> Task, int Version)> _lockedNavigations = new();
    private int _lockedNavigationVersion;

    private Task<ExplorerViewModel>? RedirectLockedNavigation(ExplorerTab source, string path, bool preserveHistory)
    {
        if (!source.IsLocked) return null;
        if (NavigationPathIdentity.Equals(source.CurrentPath, path))
            return preserveHistory ? Task.FromResult(source.ViewModel) : null;
        var tabs = Tabs.Contains(source) ? Tabs : LeftPaneTabs.Contains(source) ? LeftPaneTabs :
            RightPaneTabs.Contains(source) ? RightPaneTabs : null;
        if (tabs == null) return null;
        if (_lockedNavigations.TryGetValue(source, out var pending))
        {
            if (NavigationPathIdentity.Equals(pending.Path, path)) return pending.Task;
        }
        int version = ++_lockedNavigationVersion;
        var task = OpenLockedDestinationAsync(source, path, version);
        _lockedNavigations[source] = (path, task, version);
        return task;
    }

    private async Task<ExplorerViewModel> OpenLockedDestinationAsync(ExplorerTab source, string path, int version)
    {
        await Task.Yield(); // Reserve the in-flight request even for synchronous Home navigation.
        // Capture the source and pane before validation/loading yields to other input.
        var destination = CreateTabInternal(skipInitialNavigation: true);
        try
        {
            if (string.IsNullOrEmpty(path)) destination.ViewModel.NavigateToHome(addToHistory: false);
            else await destination.ViewModel.NavigateToDirectoryAsync(path, addToHistory: false);
            if (!NavigationPathIdentity.Equals(destination.ViewModel.CurrentPath, path))
            {
                if (_lockedNavigations.TryGetValue(source, out var failed) && failed.Version == version)
                    source.ViewModel.NavigationErrorReported = destination.ViewModel.NavigationErrorReported;
                return source.ViewModel;
            }
            if (!_lockedNavigations.TryGetValue(source, out var current) || current.Version != version)
                return source.ViewModel;
            // Single/Split may have changed while the folder was loading.
            var tabs = Tabs.Contains(source) ? Tabs : LeftPaneTabs.Contains(source) ? LeftPaneTabs :
                RightPaneTabs.Contains(source) ? RightPaneTabs : null;
            if (tabs == null) return source.ViewModel;
            var groups = tabs == RightPaneTabs ? RightPaneTabGroups : TabGroups;
            var group = groups.FirstOrDefault(g => g.Id == source.GroupId);
            destination.GroupId = group?.Id;
            if (group != null) group.IsExpanded = true;
            int index = tabs.IndexOf(source) + 1;
            while (index < tabs.Count && !TabOrderRules.CanInsert(tabs, destination, index)) index++;
            destination.IsItemsLoaded = true;
            tabs.Insert(index, destination);
            if (tabs == Tabs) SelectedTab = destination;
            else if (tabs == LeftPaneTabs) { SelectedLeftPaneTab = destination; ActivePane = 0; }
            else { SelectedRightPaneTab = destination; if (IsSplitPaneEnabled) ActivePane = 2; }
            return destination.ViewModel;
        }
        finally
        {
            if (_lockedNavigations.TryGetValue(source, out var pending) && pending.Version == version)
                _lockedNavigations.Remove(source);
            if (!Tabs.Contains(destination) && !LeftPaneTabs.Contains(destination) && !RightPaneTabs.Contains(destination))
            {
                CleanupTab(destination);
            }
        }
    }
}

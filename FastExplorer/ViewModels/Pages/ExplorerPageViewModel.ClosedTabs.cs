using System.Collections.ObjectModel;
using System.IO;
using CommunityToolkit.Mvvm.Input;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;

namespace FastExplorer.ViewModels.Pages;

public partial class ExplorerPageViewModel
{
    private readonly ObservableCollection<ClosedTabEntry> _closedTabs = new();
    private ReadOnlyObservableCollection<ClosedTabEntry>? _closedTabsView;
    public ReadOnlyObservableCollection<ClosedTabEntry> ClosedTabs => _closedTabsView ??= new(_closedTabs);
    private bool _restoringClosedTab;
    internal Func<string, Task> ClosedTabErrorNotifier { get; set; } = async message =>
    {
        var dialog = new Wpf.Ui.Controls.MessageBox
        {
            Title = LocalizationHelper.GetString("Error"), Content = message,
            CloseButtonText = LocalizationHelper.GetString("OK")
        };
        await dialog.ShowCenteredAsync();
    };

    private ClosedTabEntry CaptureClosedTab(ObservableCollection<ExplorerTab> tabs, ExplorerTab tab, int index)
    {
        var path = !string.IsNullOrEmpty(tab.CurrentPath) ? tab.CurrentPath : tab.ViewModel.CurrentPath;
        return new(path ?? "", tab.Title, tabs == RightPaneTabs, index,
            tab.GroupId, tab.IsLocked, tab.ViewModel.ViewMode);
    }

    private void RecordClosedTab(ClosedTabEntry entry)
    {
        _closedTabs.Insert(0, entry);
        if (_closedTabs.Count > 20) _closedTabs.RemoveAt(20);
        NotifyClosedTabCommands();
    }

    private void NotifyClosedTabCommands()
    {
        ReopenClosedTabCommand.NotifyCanExecuteChanged();
        RestoreClosedTabCommand.NotifyCanExecuteChanged();
        ClearClosedTabHistoryCommand.NotifyCanExecuteChanged();
    }

    private bool CanReopenClosedTab() => !_restoringClosedTab && _closedTabs.Count > 0;
    private bool CanRestoreClosedTab(ClosedTabEntry? entry) => !_restoringClosedTab && entry != null && _closedTabs.Contains(entry);
    private bool CanClearClosedTabHistory() => !_restoringClosedTab && _closedTabs.Count > 0;

    [RelayCommand(CanExecute = nameof(CanClearClosedTabHistory))]
    private void ClearClosedTabHistory()
    {
        if (_restoringClosedTab) return;
        _closedTabs.Clear();
        NotifyClosedTabCommands();
    }

    [RelayCommand(CanExecute = nameof(CanReopenClosedTab))]
    private Task ReopenClosedTab() => _closedTabs.Count == 0 ? Task.CompletedTask : RestoreClosedTab(_closedTabs[0]);

    [RelayCommand(CanExecute = nameof(CanRestoreClosedTab))]
    private async Task RestoreClosedTab(ClosedTabEntry? entry)
    {
        if (entry == null || !CanRestoreClosedTab(entry)) return;
        _restoringClosedTab = true;
        NotifyClosedTabCommands();
        ExplorerTab? tab = null;
        try
        {
            // Validate access as well as existence: the ordinary local listing intentionally
            // tolerates enumeration errors, which is insufficient for consuming a history entry.
            if (!string.IsNullOrWhiteSpace(entry!.Path) &&
                !NetworkBrowserService.IsNetworkContainer(entry.Path) &&
                !entry.Path.StartsWith("shell:", StringComparison.OrdinalIgnoreCase) &&
                !entry.Path.StartsWith("tag:", StringComparison.OrdinalIgnoreCase))
            {
                var path = Environment.ExpandEnvironmentVariables(entry.Path);
                await Task.Run(() =>
                {
                    using var enumerator = Directory.EnumerateFileSystemEntries(path).GetEnumerator();
                    enumerator.MoveNext();
                }).WaitAsync(NetworkBrowserService.EnumerationTimeout);
            }
            // Do not preset CurrentPath: navigation's success check must reflect actual loading.
            tab = CreateAndRestoreTab(null) ?? throw new InvalidOperationException();
            string? navigationError = null;
            var notifier = tab.ViewModel.NetworkErrorNotifier;
            tab.ViewModel.NetworkErrorNotifier = message => { navigationError = message; return Task.CompletedTask; };
            bool success;
            try { success = await tab.ViewModel.TryNavigateToPathAsync(entry.Path); }
            finally { tab.ViewModel.NetworkErrorNotifier = notifier; }
            if (!success || navigationError != null) throw new IOException(navigationError);
            tab.CurrentPath = entry.Path;
            tab.Title = entry.Title;
            tab.IsItemsLoaded = true;
            tab.ViewModel.ViewMode = entry.ViewMode;
            tab.IsLocked = entry.IsLocked;
            // Re-resolve after awaiting: the user may have switched panes or removed a group.
            var right = entry.WasRightPane && IsSplitPaneEnabled;
            var tabs = IsSplitPaneEnabled ? (right ? RightPaneTabs : LeftPaneTabs) : Tabs;
            var groups = right ? RightPaneTabGroups : TabGroups;
            var group = groups.FirstOrDefault(g => g.Id == entry.GroupId);
            tab.GroupId = group?.Id;
            int index = Math.Clamp(entry.OriginalIndex, 0, tabs.Count);
            if (group != null)
            {
                var members = tabs.Select((t, i) => (t, i)).Where(p => p.t.GroupId == group.Id).ToArray();
                if (members.Length > 0) index = Math.Clamp(index, members[0].i, members[^1].i + 1);
                group.IsExpanded = true;
            }
            index = Enumerable.Range(0, tabs.Count + 1).Where(i => TabOrderRules.CanInsert(tabs, tab, i))
                .OrderBy(i => Math.Abs(i - index)).First();
            tabs.Insert(index, tab);
            if (IsSplitPaneEnabled)
            {
                if (right) SelectedRightPaneTab = tab; else SelectedLeftPaneTab = tab;
                ActivePane = right ? ActivePaneRight : ActivePaneLeft;
            }
            else SelectedTab = tab;
            _closedTabs.Remove(entry);
            tab = null; // Ownership transferred to the open tab collection.
        }
        catch (Exception ex)
        {
            if (tab != null) CleanupTab(tab);
            await ClosedTabErrorNotifier(LocalizationHelper.GetString("ReopenClosedTabFailed") + "\n" + entry!.Path + "\n" + ex.Message);
        }
        finally
        {
            _restoringClosedTab = false;
            NotifyClosedTabCommands();
        }
    }
}

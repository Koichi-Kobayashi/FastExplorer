using System.Collections.ObjectModel;
using System.Diagnostics;
using FastExplorer.Models;
using FastExplorer.Services;

namespace FastExplorer.ViewModels.Pages;

public partial class ExplorerPageViewModel
{
    internal Action<ProcessStartInfo>? NewWindowLauncherOverride { get; set; }

    internal static ProcessStartInfo CreateSingleTabStartInfo(string executable, string? path)
    {
        var info = new ProcessStartInfo(executable) { UseShellExecute = true };
        info.ArgumentList.Add("--single-tab");
        if (!string.IsNullOrEmpty(path)) info.ArgumentList.Add(path);
        return info;
    }

    internal ExplorerTab ImportTransferredTab(TabTransfer transfer, ObservableCollection<ExplorerTab> tabs,
        ExplorerTab? anchor = null, bool after = true)
    {
        if (tabs != Tabs && tabs != LeftPaneTabs && tabs != RightPaneTabs)
            throw new ArgumentException("The destination must belong to this window.", nameof(tabs));
        var tab = CreateTabInternal(skipInitialNavigation: true);
        tab.ViewModel.ViewMode = transfer.ViewMode;
        tab.GroupId = anchor?.GroupId;
        var index = anchor == null ? tabs.Count : tabs.IndexOf(anchor) + (after ? 1 : 0);
        tabs.Insert(Math.Clamp(index, 0, tabs.Count), tab);
        TabOrderRules.NormalizeLocks(tabs);
        try
        {
            SelectTransferredTab(tabs, tab);
            NavigateTabToPath(tab, transfer.Path);
            UpdateTabTitle(tab);
        }
        catch { RemoveTransferredTab(tab); throw; }
        return tab;
    }

    internal void RemoveTransferredTab(ExplorerTab tab)
    {
        var tabs = FindTabCollection(tab);
        if (tabs == null) return;
        int index = tabs.IndexOf(tab);
        CleanupTab(tab);
        tabs.Remove(tab);
        if (tabs.Count == 0) tabs.Add(CreateTabInternal());
        SelectTransferredTab(tabs, tabs[Math.Min(index, tabs.Count - 1)]);
    }

    internal void CompleteTabTransfer(ExplorerTab tab)
    {
        if (tab.CanClose) RemoveTransferredTab(tab);
    }

    private void SelectTransferredTab(ObservableCollection<ExplorerTab> tabs, ExplorerTab tab)
    {
        if (tabs == Tabs) SelectedTab = tab;
        else if (tabs == RightPaneTabs) { SelectedRightPaneTab = tab; ActivePane = 2; }
        else { SelectedLeftPaneTab = tab; ActivePane = 0; }
    }
}

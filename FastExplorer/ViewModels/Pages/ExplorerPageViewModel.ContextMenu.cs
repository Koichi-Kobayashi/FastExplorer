using FastExplorer.Models;

namespace FastExplorer.ViewModels.Pages;

public partial class ExplorerPageViewModel
{
    public void OpenFolderInNewTab(string path, ExplorerTab? sourceTab)
    {
        if (!System.IO.Directory.Exists(path)) return;
        var tab = CreateTabInternal(path);
        if (tab.ViewModel.IsNavigationPending) tab.Title = GetTabTitleFromPath(path);
        AddOpenedFolderTab(tab, sourceTab != null && RightPaneTabs.Contains(sourceTab));
    }

    internal async Task<(bool Opened, bool ErrorReported)> TryOpenFavoriteInNewTabAsync(string path)
    {
        bool preferRight = IsSplitPaneEnabled && ActivePane == 2;
        var tab = CreateTabInternal(skipInitialNavigation: true);
        bool opened = false;
        try
        {
            if (!await tab.ViewModel.TryNavigateToPathAsync(path))
                return (false, tab.ViewModel.NavigationErrorReported);

            tab.IsItemsLoaded = true;
            AddOpenedFolderTab(tab, preferRight);
            opened = true;
            return (true, false);
        }
        finally
        {
            if (!opened) CleanupTab(tab);
        }
    }

    private void AddOpenedFolderTab(ExplorerTab tab, bool preferRight)
    {
        if (!IsSplitPaneEnabled) { Tabs.Add(tab); SelectedTab = tab; }
        else if (preferRight) { RightPaneTabs.Add(tab); SelectedRightPaneTab = tab; }
        else { LeftPaneTabs.Add(tab); SelectedLeftPaneTab = tab; }
        UpdateTabTitle(tab);
    }

    public void OpenFolderInNewWindow(string path)
    {
        if (!System.IO.Directory.Exists(path)) return;
        try
        {
            var executable = GetApplicationExecutablePath();
            if (!string.IsNullOrEmpty(executable)) StartNewProcess(executable, BuildPathArgument(path));
        }
        catch (System.ComponentModel.Win32Exception) { }
    }
}

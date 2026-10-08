using FastExplorer.Models;

namespace FastExplorer.ViewModels.Pages;

public partial class ExplorerPageViewModel
{
    public void OpenFolderInNewTab(string path, ExplorerTab? sourceTab)
    {
        if (!System.IO.Directory.Exists(path)) return;
        var tab = CreateTabInternal(path);
        if (!IsSplitPaneEnabled) { Tabs.Add(tab); SelectedTab = tab; }
        else if (sourceTab != null && RightPaneTabs.Contains(sourceTab)) { RightPaneTabs.Add(tab); SelectedRightPaneTab = tab; }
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

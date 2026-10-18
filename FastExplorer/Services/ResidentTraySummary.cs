using FastExplorer.Helpers;
using FastExplorer.ViewModels.Pages;

namespace FastExplorer.Services;

internal sealed record ResidentTraySummary(string Title, string Path, int TabCount, bool IsSplitPane)
{
    internal static ResidentTraySummary From(ExplorerPageViewModel page)
    {
        var tab = page.IsSplitPaneEnabled
            ? page.ActivePane == 2 ? page.SelectedRightPaneTab : page.SelectedLeftPaneTab
            : page.SelectedTab;
        var path = !string.IsNullOrEmpty(tab?.CurrentPath) ? tab.CurrentPath : tab?.ViewModel?.CurrentPath ?? "";
        string home = LocalizationHelper.GetString("Home", "Home");
        return new(string.IsNullOrWhiteSpace(tab?.Title) ? home : tab.Title,
            string.IsNullOrEmpty(path) ? home : path,
            page.IsSplitPaneEnabled ? page.LeftPaneTabs.Count + page.RightPaneTabs.Count : page.Tabs.Count,
            page.IsSplitPaneEnabled);
    }
}

using System.IO;
using System.Windows;
using System.Windows.Controls;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;

internal static partial class Program
{
    private static void CheckVirtualFolderMenus(string root, WindowSettingsService service)
    {
        var owner = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
        var initial = Tab("Menus", service);
        owner.Tabs.Add(initial); owner.SelectedTab = initial;
        initial.ViewModel.IsHomePage = false;
        var page = new ExplorerPage(owner);
        SetField(page, "_cachedWindowSettingsService", service);
        var window = new Window { Content = page, Width = 1200, Height = 600, Left = -10000, Top = -10000, ShowActivated = false, ShowInTaskbar = false };
        try
        {
            window.Show(); Pump();
            foreach (bool split in new[] { false, true })
            {
                if (split) { owner.ToggleSplitPaneCommand.Execute(null); Pump(); }
                var tabs = split ? new[] { owner.SelectedLeftPaneTab!, owner.SelectedRightPaneTab! } : new[] { initial };
                foreach (var placement in new[] { TabDisplayMode.Top, TabDisplayMode.Side })
                foreach (var mode in new[] { ViewMode.Details, ViewMode.List })
                {
                    owner.ChangeTabDisplayModeCommand.Execute(placement);
                    foreach (var tab in tabs) { tab.ViewModel.IsHomePage = false; tab.ViewModel.ViewMode = mode; }
                    Pump();
                    foreach (var tab in tabs)
                    foreach (string path in new[] { "shell:RecycleBinFolder", NetworkBrowserService.RootPath, @"\\MockServer" })
                    {
                        tab.ViewModel.CurrentPath = path;
                        tab.ViewModel.IsRecycleBinView = path == "shell:RecycleBinFolder";
                        var control = Descendants<ItemsControl>(page).Single(c => c.IsVisible && ReferenceEquals(c.DataContext, tab) && c is DataGrid or ListView);
                        Invoke(page, "ShowFolderContextMenu", path, window, new Point(-9900, -9900), tab, (control as ListView)!, (control as DataGrid)!);
                        Pump();
                        var menu = PresentationSource.CurrentSources.Cast<PresentationSource>()
                            .Where(s => s.RootVisual != null).SelectMany(s => Descendants<ContextMenu>(s.RootVisual!))
                            .Single(m => m.IsOpen && ReferenceEquals(m.PlacementTarget, control));
                        Assert(menu.Items.Count == 1 && menu.Items[0] is MenuItem item &&
                            item.Header?.ToString() == LocalizationHelper.GetString("Refresh", "最新の情報に更新"),
                            $"{split}/{placement}/{mode}/{path}: virtual background only offers refresh (no New/Paste/Delete)");
                        menu.IsOpen = false;
                        WaitForTags(() => !(bool)GetField(page, "_isShowingContextMenu")!);
                        Assert(!(bool)GetField(page, "_isShowingContextMenu")!, "Virtual menu resets context state on close");
                    }
                }
            }
            Assert(!NetworkBrowserService.IsNetworkContainer(@"\\MockServer\share") &&
                !NetworkBrowserService.IsNetworkContainer(@"\\MockServer\share\folder"), "Real UNC shares retain normal filesystem menus");
            var scratch = Path.Combine(root, "recycle-create-guard"); Directory.CreateDirectory(scratch);
            var model = initial.ViewModel;
            model.CurrentPath = scratch; model.IsHomePage = false; model.IsRecycleBinView = true;
            Await(model.CreateNewFolderCommand.ExecuteAsync(null));
            Await(model.CreateNewFileCommand.ExecuteAsync(null));
            var folder = model.CreateNewFolderAsync(); Await(folder);
            var file = model.CreateNewTextFileAsync(); Await(file);
            var shortcut = model.CreateNewShortcutAsync(); Await(shortcut);
            Assert(folder.Result == null && file.Result == null && shortcut.Result == null && !Directory.EnumerateFileSystemEntries(scratch).Any(),
                "Recycle view rejects all creation entry points without writing files or opening dialogs");
        }
        finally { window.Close(); Pump(); }
    }
}

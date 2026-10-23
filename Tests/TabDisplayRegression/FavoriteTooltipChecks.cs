using System.IO;
using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Controls;
using FastExplorer.Controls;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.ViewModels.Windows;
using FastExplorer.Views.Pages;

internal static partial class Program
{
    private static void CheckFavoriteTooltip(Application app, string root, string theme)
    {
        var settings = FakeService(Path.Combine(root, "favorite-settings-" + theme + ".json"));
        var favorites = (FavoriteService)RuntimeHelpers.GetUninitializedObject(typeof(FavoriteService));
        SetField(favorites, "_favoritesFilePath", Path.Combine(root, "favorites-" + theme + ".json"));
        SetField(favorites, "_favorites", new List<FavoriteItem>());
        var vm = new ExplorerPageViewModel(new FileSystemService(), favorites, settings);
        // A navigation view is not hosted here; avoid resolving a real user window.
        SetField(vm, "_cachedMainWindowViewModel", RuntimeHelpers.GetUninitializedObject(typeof(MainWindowViewModel)));
        var first = Tab("Favorite target", settings); vm.Tabs.Add(first); vm.SelectedTab = first;
        var page = new ExplorerPage(vm);
        SetField(page, "_cachedWindowSettingsService", settings);
        var window = new Window { Content = page, Width = 1200, Height = 650, Left = -10000, Top = -10000,
            ShowActivated = false, ShowInTaskbar = false };
        try
        {
            window.Show(); Pump();
            foreach (bool split in new[] { false, true })
            {
                if (vm.IsSplitPaneEnabled != split) vm.ToggleSplitPaneCommand.Execute(null);
                foreach (var mode in new[] { TabDisplayMode.Top, TabDisplayMode.Side })
                {
                    vm.ChangeTabDisplayModeCommand.Execute(mode); Pump();
                    foreach (var strip in Descendants<SideTabStrip>(page).Where(s => s.Owner.IsVisible).ToArray())
                    {
                        var tab = (ExplorerTab)strip.Owner.SelectedItem;
                        var current = Path.Combine(root, theme + "-current-" + strip.Owner.Name);
                        Directory.CreateDirectory(current);
                        tab.ViewModel.CurrentPath = current; tab.CurrentPath = current; tab.ViewModel.IsHomePage = false;
                        var toolbar = ((Grid)strip.Parent).Children.OfType<Border>().Single(b => Grid.GetRow(b) == 1);
                        var button = Descendants<Button>(toolbar).Single(b => b.Name.StartsWith("AddToFavoritesButton"));
                        var file = new FileSystemItem { FullPath = Path.Combine(current, "selected.txt"), Name = "selected.txt" };
                        var folder = new FileSystemItem { FullPath = Path.Combine(current, "selected folder"), Name = "selected folder", IsDirectory = true };
                        foreach (var selection in new[] { Array.Empty<FileSystemItem>(), new[] { file }, new[] { folder },
                            new[] { file, new FileSystemItem { Name = "second.txt", FullPath = Path.Combine(current, "second.txt") } }, new[] { file, folder } })
                        {
                            tab.ViewModel.SelectedItems.Clear();
                            foreach (var item in selection) tab.ViewModel.SelectedItems.Add(item);
                            tab.ViewModel.SelectedItem = selection.FirstOrDefault();
                            vm.ActivePane = strip.IsRightPane ? 0 : 2;
                            Assert(ReferenceEquals(button.CommandParameter, tab), "Favorite button targets its own tab even when the opposite pane is active");
                            Assert(Equals(button.ToolTip, LocalizationHelper.GetString("AddCurrentFolderToFavorites")), "Favorite tooltip identifies the current folder in both themes and presentations");
                            ClickButtonWithDiagnostics(button, true); Pump();
                            Assert(favorites.GetFavorites().Count(f => f.Path == current) == 1 &&
                                !favorites.GetFavorites().Any(f => selection.Any(i => i.FullPath == f.Path)),
                                "Favorite registration matches tooltip for empty/file/folder/multiple/mixed selection without duplicates");
                        }
                        favorites.RemoveFavoriteByPath(current);
                        Assert(!favorites.GetFavorites().Any(f => f.Path == current), "Favorite removal remains available");
                    }
                }
            }
        }
        finally { window.Close(); }
    }
}

using System.IO;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;

internal static partial class Program
{
    private static void CheckMouseHistoryNavigation(Application app, string root, string theme)
    {
        var service = FakeService(Path.Combine(root, "mouse-history-" + theme + ".json"));
        var owner = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
        var folder = Path.Combine(root, "mouse-folder-" + theme);
        Directory.CreateDirectory(folder);
        var tab = (ExplorerTab)typeof(ExplorerPageViewModel).GetMethod("CreateTabInternal", BindingFlags.Instance | BindingFlags.NonPublic)!
            .Invoke(owner, new object?[] { null, true })!;
        Models.Add(tab.ViewModel); owner.Tabs.Add(tab); tab.IsItemsLoaded = true;
        tab.ViewModel.NavigateToHome(addToHistory: false); owner.SelectedTab = tab;
        var page = new ExplorerPage(owner);
        SetField(page, "_cachedWindowSettingsService", service);
        var window = new Window { Content = page, Width = 1200, Height = 600, Left = -10000, Top = -10000, ShowInTaskbar = false };
        try
        {
            window.Show(); Pump();
            void Select(ExplorerTab value)
            {
                if (!owner.IsSplitPaneEnabled) owner.SelectedTab = value;
                else if (owner.LeftPaneTabs.Contains(value)) { owner.SelectedLeftPaneTab = value; owner.ActivePane = 0; }
                else { owner.SelectedRightPaneTab = value; owner.ActivePane = 2; }
                Pump();
            }
            FrameworkElement Home(ExplorerTab value) => Descendants<ScrollViewer>(page).Single(s =>
                s.Name.EndsWith("HomePageScrollViewer") && s.IsVisible && ReferenceEquals(s.DataContext, value));
            FrameworkElement List(ExplorerTab value) => Descendants<FrameworkElement>(page).Single(e =>
                e.IsVisible && (e is DataGrid && value.ViewModel.ViewMode == ViewMode.Details || e is ListView && value.ViewModel.ViewMode == ViewMode.List) &&
                ReferenceEquals(e.DataContext, value));
            void Press(FrameworkElement source, MouseButton button)
            {
                var e = new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, button) { RoutedEvent = Mouse.PreviewMouseDownEvent };
                source.RaiseEvent(e);
                Assert(e.Handled, "Mouse history is consumed by the page exactly once");
                // Real preview/bubble events share Handled; a second delivery must do nothing.
                Invoke(page, "UserControl_PreviewMouseDown", page, e);
            }
            void Check(ExplorerTab source)
            {
                Select(source);
                var opposite = !owner.IsSplitPaneEnabled ? null : source == owner.SelectedLeftPaneTab ? owner.SelectedRightPaneTab : owner.SelectedLeftPaneTab;
                var oppositePath = opposite?.CurrentPath;
                foreach (var mode in new[] { ViewMode.Details, ViewMode.List })
                {
                    source.ViewModel.ViewMode = mode;
                    Await(source.ViewModel.NavigateToDirectoryAsync(folder));
                    source.ViewModel.NavigateToHome(); Pump();
                    Assert(source.ViewModel.CanGoBack, "Home retains its folder history");
                    if (owner.IsSplitPaneEnabled) owner.ActivePane = owner.LeftPaneTabs.Contains(source) ? 2 : 0;
                    Press(Home(source), MouseButton.XButton1);
                    WaitForTags(() => source.CurrentPath == folder && !source.ViewModel.IsLoading); Pump();
                    Assert(source.ViewModel.CanGoForward && opposite?.CurrentPath == oppositePath, "Mouse Back from Home uses its own pane");
                    Press(List(source), MouseButton.XButton2); Pump();
                    Assert(source.ViewModel.IsHomePage && source.CurrentPath == "" && !source.ViewModel.CanGoForward, "Mouse Forward from a list returns to Home once");
                    Press(Home(source), MouseButton.XButton2); Pump();
                    Assert(source.CurrentPath == "", "Mouse Forward without history leaves Home intact");
                    // Navigate back to Home through history, then forward while still on Home.
                    Press(Home(source), MouseButton.XButton1);
                    WaitForTags(() => source.CurrentPath == folder && !source.ViewModel.IsLoading); Pump();
                    Press(List(source), MouseButton.XButton1); Pump();
                    Assert(source.ViewModel.IsHomePage && source.ViewModel.CanGoForward, "Back history can reach Home");
                    Press(Home(source), MouseButton.XButton2);
                    WaitForTags(() => source.CurrentPath == folder && !source.ViewModel.IsLoading); Pump();
                    Assert(opposite?.CurrentPath == oppositePath, "Mouse Forward on Home does not move the other pane");
                    source.ViewModel.NavigateToHome(); Pump();
                }
            }
            Press(Home(tab), MouseButton.XButton1);
            Assert(tab.ViewModel.IsHomePage && !tab.ViewModel.CanGoBack, "Empty Home history does not create a navigation");
            Check(tab);
            owner.ToggleSplitPaneCommand.Execute(null); Pump();
            var right = owner.SelectedRightPaneTab!; right.IsItemsLoaded = true;
            right.ViewModel.NavigateToHome(addToHistory: false); Pump();
            Check(tab); Check(right);
        }
        finally { window.Close(); }
    }
}

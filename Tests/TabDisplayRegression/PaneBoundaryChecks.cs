using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;

internal static partial class Program
{
    private static void CheckPaneBoundaryClicks(WindowSettingsService service, string theme)
    {
        var vm = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
        var left = Tab("Left", service);
        vm.Tabs.Add(left); vm.SelectedTab = left;
        vm.ToggleSplitPaneCommand.Execute(null);
        var tabs = new[] { vm.SelectedLeftPaneTab!, vm.SelectedRightPaneTab! };
        foreach (var tab in tabs)
        {
            tab.ViewModel.IsHomePage = false;
            tab.ViewModel.ViewMode = ViewMode.Details;
            tab.ViewModel.Items.Clear();
            foreach (var i in Enumerable.Range(0, 80))
                tab.ViewModel.Items.Add(new FileSystemItem { Name = $"item-{i:000}.txt", FullPath = $"C:\\{tab.Title}\\item-{i:000}.txt" });
        }
        var page = new ExplorerPage(vm);
        SetField(page, "_cachedWindowSettingsService", service);
        vm.IsRowSelectionFirstColumnOnly = true;
        var window = new Window { Content = page, Width = 1200, Height = 600, Left = -10000, Top = -10000, ShowActivated = false, ShowInTaskbar = false };
        try
        {
            window.Show(); Pump();
            vm.IsRowSelectionFirstColumnOnly = true; Pump();
            foreach (var mode in new[] { TabDisplayMode.Top, TabDisplayMode.Side })
            {
                vm.ChangeTabDisplayModeCommand.Execute(mode); Pump();
                CheckToolbarAppearance(page, 2);
                var grids = tabs.Select(tab => Descendants<DataGrid>(page).Single(g => g.IsVisible && ReferenceEquals(g.DataContext, tab))).ToArray();
                foreach (int target in new[] { 0, 1 })
                foreach (var key in new[] { Key.End, Key.Home })
                {
                    var grid = grids[target];
                    var other = grids[1 - target];
                    grid.SelectedItems.Clear();
                    grid.ScrollIntoView(grid.Items[0]); grid.UpdateLayout(); Pump();
                    var row = (DataGridRow)grid.ItemContainerGenerator.ContainerFromItem(grid.Items[0]);
                    var cell = Descendants<DataGridCell>(row).First(c => c.Column.DisplayIndex > 0);
                    other.SelectedItem = other.Items[10]; other.Focus(); Keyboard.Focus(other); Pump();
                    Assert(other.IsKeyboardFocusWithin, "Start with keyboard focus in the opposite pane");
                    var click = new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Left)
                        { RoutedEvent = Mouse.PreviewMouseDownEvent };
                    typeof(MouseButtonEventArgs).GetProperty(nameof(MouseButtonEventArgs.ClickCount))!.SetValue(click, 1);
                    cell.RaiseEvent(click); Pump();
                    grid.ReleaseMouseCapture();
                    Assert(grid.IsKeyboardFocusWithin && vm.ActivePane == target * 2,
                        $"{theme}/{mode}/{target}: non-name click must transfer keyboard focus to its own pane (focus={Keyboard.FocusedElement}, active={vm.ActivePane}, handled={click.Handled})");
                    Assert(click.Handled, "The regression must exercise a click consumed before the list's normal MouseDown handler");
                    var navigate = typeof(FastExplorer.App).Assembly.GetType("FastExplorer.Helpers.FileListBoundaryNavigation")!
                        .GetMethod("HandleFocusedList", System.Reflection.BindingFlags.Static | System.Reflection.BindingFlags.NonPublic)!;
                    Assert((bool)navigate.Invoke(null, [page, key, ModifierKeys.Control])!, "Ctrl+Home/End must be handled after the click");
                    Assert(ReferenceEquals(grid.SelectedItem, key == Key.Home ? grid.Items[0] : grid.Items[^1]) && grid.IsKeyboardFocusWithin,
                        "Boundary navigation must select and focus an item in the clicked pane");
                    Assert(ReferenceEquals(other.SelectedItem, other.Items[10]), "Boundary navigation must preserve the opposite pane selection");
                }
            }
            vm.ToggleSplitPaneCommand.Execute(null);
            Pump();
            CheckToolbarAppearance(page, 1);
        }
        finally { window.Close(); Pump(); }
    }

    private static void CheckToolbarAppearance(ExplorerPage page, int paneCount)
    {
        var toolbars = Descendants<Grid>(page).Where(grid =>
            grid.IsVisible && grid.Name is "ToolbarGrid" or "ToolbarGridNormal").ToArray();
        Assert(toolbars.Length == paneCount, "Each visible pane has one toolbar");
        foreach (var toolbar in toolbars)
        {
            var buttons = toolbar.Children.OfType<Wpf.Ui.Controls.Button>().ToArray();
            Assert(buttons.Length == 9, "The toolbar still presents all nine icon buttons");
            Keyboard.ClearFocus();
            Pump();
            foreach (var button in buttons)
            {
                var surface = (Border)button.Template.FindName("ContentBorder", button);
                Assert(surface.Background is SolidColorBrush { Color.A: 0 } &&
                    surface.BorderBrush is SolidColorBrush { Color.A: 0 },
                    $"Idle and disabled toolbar buttons have no visible frame ({button.Name})");
            }

            var refresh = buttons.Single(button => button.Name.StartsWith("RefreshButton", StringComparison.Ordinal));
            var refreshSurface = (Border)refresh.Template.FindName("ContentBorder", refresh);
            var highlight = refresh.FindResource("SubtleFillColorSecondaryBrush");
            var point = refresh.TranslatePoint(new Point(2, refresh.ActualHeight / 2), page);
            Assert(HitsControl(page.InputHitTest(point) as DependencyObject, refresh), "The flat toolbar button remains clickable outside its icon");
            SetTabHover(refresh, true);
            Assert(Equals(refreshSurface.Background, highlight), "Hover highlights a toolbar button");
            SetTabHover(refresh, false);
            Keyboard.Focus(refresh);
            Pump();
            Assert(refresh.IsKeyboardFocused && Equals(refreshSurface.Background, highlight), "Keyboard focus highlights a toolbar button");

            var search = toolbar.Children.OfType<Border>().Single();
            Assert(search.BorderThickness == new Thickness(1) && search.BorderBrush != null, "The search field keeps its outline");
        }
    }
}

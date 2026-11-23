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
        page.Resources["AccentFillColorSecondaryBrush"] = new SolidColorBrush(theme == "Dark" ? Colors.Black : Colors.LightBlue);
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
                var breadcrumbs = tabs.Select(tab => Descendants<Border>(page).Single(border =>
                    border.IsVisible && border.Name == "BreadcrumbBorder" && ReferenceEquals(border.DataContext, tab))).ToArray();
                vm.ActivePane = -1;
                Pump();
                CheckActiveBreadcrumb(breadcrumbs, 0);
                CheckFileRowAppearance(page, vm, grids[0]);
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
                    CheckActiveBreadcrumb(breadcrumbs, target);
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
            var singleBreadcrumb = Descendants<Border>(page).Single(border => border.IsVisible && border.Name == "BreadcrumbBorderNormal");
            Assert(Equals(singleBreadcrumb.BorderBrush, singleBreadcrumb.FindResource("ControlStrokeColorDefaultBrush")),
                "Single-pane mode uses its regular breadcrumb rule");
            CheckFileRowAppearance(page, vm, Descendants<DataGrid>(page).Single(grid => grid.IsVisible));
        }
        finally { window.Close(); Pump(); }
        CheckAdaptiveDateWidth(page);
    }

    private static void CheckActiveBreadcrumb(Border[] breadcrumbs, int active)
    {
        Assert(breadcrumbs[active].BorderThickness == new Thickness(0, 0, 0, 1) &&
            Equals(breadcrumbs[active].BorderBrush, breadcrumbs[active].FindResource("TextFillColorTertiaryBrush")),
            "The active pane emphasizes the existing breadcrumb rule");
        var inactive = breadcrumbs[1 - active];
        Assert(Equals(inactive.BorderBrush, inactive.FindResource("ControlStrokeColorDefaultBrush")),
            "The inactive pane keeps the regular breadcrumb rule");
    }

    private static void CheckAdaptiveDateWidth(ExplorerPage page)
    {
        var previous = FastExplorer.Helpers.DateFormatHelper.CurrentDateFormat;
        FastExplorer.Helpers.DateFormatHelper.CurrentDateFormat = DateFormatType.Universal;
        var item = new FileSystemItem { LastModified = new DateTime(2026, 1, 2, 3, 4, 5) };
        var cell = (FastExplorer.Controls.AdaptiveDateCell)((DataTemplate)page.FindResource("ModifiedDateCellTemplate")).LoadContent();
        cell.DataContext = item;
        var grid = new Grid();
        grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(80) });
        grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(200) });
        Grid.SetColumn(cell, 1);
        grid.Children.Add(cell);
        var scroll = new ScrollViewer
        {
            Width = 180,
            Content = grid,
            HorizontalScrollBarVisibility = ScrollBarVisibility.Auto,
            VerticalScrollBarVisibility = ScrollBarVisibility.Disabled
        };
        var window = new Window { Content = scroll, Width = 420, Height = 120, Left = -10000, Top = -10000, ShowInTaskbar = false };
        try
        {
            window.Show();
            Pump();
            string ShownDate() => cell.Children.OfType<TextBlock>().Single(text => text.IsVisible).Text;
            Assert(ShownDate() == "2026-01-02" && Equals(cell.ToolTip, "2026-01-02 03:04:05"),
                "A date clipped by the pane shows the full calendar date and exposes the timestamp");
            scroll.ScrollToHorizontalOffset(80);
            Pump();
            Assert(ShownDate() == "2026-01-02 03:04:05", "Scrolling the date into view restores the configured date format");
            scroll.Width = 340;
            grid.ColumnDefinitions[1].Width = new GridLength(95);
            Pump();
            Assert(ShownDate() == "2026-01-02", "A narrow date column shows the date even in a wide viewport");
            item.LastModified = item.LastModified.AddDays(1);
            Pump();
            Assert(ShownDate() == "2026-01-03" && Equals(cell.ToolTip, "2026-01-03 03:04:05"),
                "Date and timestamp update together when the file changes");
        }
        finally
        {
            window.Close();
            FastExplorer.Helpers.DateFormatHelper.CurrentDateFormat = previous;
            Pump();
        }
    }

    private static void CheckFileRowAppearance(ExplorerPage page, ExplorerPageViewModel vm, DataGrid grid)
    {
        grid.SelectedItems.Clear();
        grid.ScrollIntoView(grid.Items[0]);
        Pump();
        var row = (DataGridRow)grid.ItemContainerGenerator.ContainerFromIndex(0);
        var hoverBrush = page.FindResource("SubtleFillColorTertiaryBrush");
        var selectionBrush = page.FindResource("AccentFillColorSecondaryBrush");
        SetTabHover(row, true);
        Assert(Equals(row.Background, hoverBrush), "An unselected file row uses the faint hover color");
        vm.IsRowSelectionFirstColumnOnly = false;
        grid.SelectedItem = row.Item;
        Pump();
        Assert(Equals(row.Background, selectionBrush), "Whole-row selection takes precedence over hover");

        vm.IsRowSelectionFirstColumnOnly = true;
        Pump();
        var nameCell = Descendants<DataGridCell>(row).Single(cell => cell.Column.DisplayIndex == 0);
        Assert(Equals(nameCell.Background, selectionBrush) && Equals(row.Background, Brushes.Transparent),
            "Name-only selection retains its emphasis without a hover fill across the row");
        SetTabHover(row, false);
        grid.SelectedItems.Clear();

        var tab = (ExplorerTab)grid.DataContext;
        tab.ViewModel.ViewMode = ViewMode.List;
        Pump();
        var list = Descendants<ListView>(page).Single(view => view.IsVisible && ReferenceEquals(view.DataContext, tab));
        var item = (ListViewItem)list.ItemContainerGenerator.ContainerFromIndex(0);
        var border = (Border)item.Template.FindName("Border", item);
        SetTabHover(item, true);
        Assert(Equals(border.Background, hoverBrush), "List view uses the same faint hover color");
        item.IsSelected = true;
        Pump();
        Assert(Equals(border.Background, selectionBrush), "List selection takes precedence over hover");
        SetTabHover(item, false);
        item.IsSelected = false;
        tab.ViewModel.ViewMode = ViewMode.Details;
        Pump();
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
            var textBox = Descendants<TextBox>(search).Single();
            var clear = Descendants<Button>(search).Single(button => button.Name.StartsWith("ClearSearchButton", StringComparison.Ordinal));
            var hint = (TextBlock)textBox.Template.FindName("SearchHint", textBox);
            var model = ((ExplorerTab)textBox.DataContext).ViewModel;
            Assert(hint.IsVisible && !hint.IsHitTestVisible && textBox.Text == "" && model.SearchText == "" && !clear.IsVisible,
                "The empty search field shows a non-interactive hint without setting the query");
            Assert(hint.Text == FastExplorer.Helpers.LocalizationHelper.GetString("FileListFilter") &&
                hint.Text == System.Windows.Automation.AutomationProperties.GetName(textBox),
                "The visible search hint and accessible name match the localized label");
            textBox.SetCurrentValue(TextBox.TextProperty, "item-000");
            Pump();
            Assert(!hint.IsVisible && model.SearchText == "item-000", "Entering a query hides the hint and preserves the search binding");
            var clearSurface = (Border)clear.Template.FindName("ContentBorder", clear);
            Assert(clear.IsVisible && clearSurface.Background is SolidColorBrush { Color.A: 0 } &&
                clearSurface.BorderBrush is SolidColorBrush { Color.A: 0 }, "The visible clear button has no frame at rest");
            Assert(Equals(System.Windows.Automation.AutomationProperties.GetName(clear), clear.ToolTip),
                "The icon-only clear button has a localized accessible name");
            var clearPoint = clear.TranslatePoint(new Point(2, clear.ActualHeight / 2), page);
            Assert(HitsControl(page.InputHitTest(clearPoint) as DependencyObject, clear), "The clear button responds outside the icon");
            SetTabHover(clear, true);
            Assert(Equals(clearSurface.Background, highlight), "Hover highlights the clear button");
            SetTabHover(clear, false);
            Keyboard.Focus(clear);
            Pump();
            Assert(clear.IsKeyboardFocused && Equals(clearSurface.Background, highlight), "Keyboard focus highlights the clear button");
            ClickButtonWithDiagnostics(clear);
            Pump();
            Assert(hint.IsVisible && textBox.Text == "" && !clear.IsVisible, "Clearing search restores the hint and hides the clear button");
        }
    }
}

using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;

internal static partial class Program
{
    private static void CheckHeaderContextMenus(WindowSettingsService service, string theme, bool gridLinesOnly = false)
    {
        var vm = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
        var tab = Tab("Headers", service);
        tab.CurrentPath = ""; tab.ViewModel.CurrentPath = "";
        tab.ViewModel.IsHomePage = false; tab.ViewModel.ViewMode = ViewMode.Details;
        vm.Tabs.Add(tab); vm.SelectedTab = tab;
        var page = new ExplorerPage(vm);
        SetField(page, "_cachedWindowSettingsService", service);
        var window = new Window { Content = page, Width = 1200, Height = 600, Left = -10000, Top = -10000, ShowActivated = false, ShowInTaskbar = false };
        try
        {
            window.Show(); Pump();
            foreach (var split in new[] { false, true })
            {
                if (vm.IsSplitPaneEnabled != split) vm.ToggleSplitPaneCommand.Execute(null);
                if (vm.SelectedRightPaneTab is { } right)
                {
                    right.CurrentPath = ""; right.ViewModel.CurrentPath = "";
                    right.ViewModel.IsHomePage = false; right.ViewModel.ViewMode = ViewMode.Details;
                }
                foreach (var mode in new[] { TabDisplayMode.Top, TabDisplayMode.Side })
                {
                    vm.ChangeTabDisplayModeCommand.Execute(mode); Pump();
                    foreach (var active in new[] { vm.SelectedTab, vm.SelectedLeftPaneTab, vm.SelectedRightPaneTab }.OfType<ExplorerTab>())
                    {
                        active.ViewModel.IsHomePage = false;
                        active.ViewModel.ViewMode = ViewMode.Details;
                    }
                    Pump(); window.UpdateLayout();
                    var grids = Descendants<DataGrid>(page).Where(grid => grid.IsVisible && grid.DataContext is ExplorerTab).ToArray();
                    var watch = System.Diagnostics.Stopwatch.StartNew();
                    while (grids.Length != (split ? 2 : 1) && watch.Elapsed < TimeSpan.FromSeconds(10))
                    {
                        Pump(); System.Threading.Thread.Sleep(10);
                        grids = Descendants<DataGrid>(page).Where(grid => grid.IsVisible && grid.DataContext is ExplorerTab).ToArray();
                    }
                    Assert(grids.Length == (split ? 2 : 1), $"Header test covers each visible pane: {theme}/{mode}/split={split}, grids={grids.Length}");
                    foreach (var grid in grids)
                    {
                        var model = ((ExplorerTab)grid.DataContext).ViewModel;
                        model.Items.Clear();
                        var file = new FileSystemItem { Name = "Header fixture", FullPath = "C:\\header-context-fixture.txt" };
                        model.Items.Add(file); model.SelectedItem = file; Pump();
                        var selected = model.SelectedItem;
                        var headers = Descendants<DataGridColumnHeader>(grid).ToArray();
                        Assert(headers.Length > 0, "Actual detail headers exist");
                        CheckFlatHeaderSurfaces(headers, theme);
                        CheckHeaderGridLines(service, grid, headers.First(header => header.Column != null), $"{theme}/{mode}/{split}");
                        if (gridLinesOnly) continue;
                        var sources = headers.Cast<DependencyObject>()
                            .Concat(headers.SelectMany(header => Descendants<DependencyObject>(header)))
                            .Concat(Descendants<DataGridColumnHeadersPresenter>(grid)).ToArray();
                        foreach (var source in sources)
                        {
                            foreach (var handler in new[] { "ListViewOrDataGrid_PreviewMouseRightButtonDown", "ListView_MouseRightButtonUp" })
                            {
                                SetField(page, "_clickedOnEmptyColumnArea", true);
                                SetField(page, "_previewMouseRightButtonDownHandled", true);
                                var e = new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Right)
                                {
                                    RoutedEvent = handler.Contains("Down") ? UIElement.PreviewMouseRightButtonDownEvent : UIElement.MouseRightButtonUpEvent,
                                    Source = source
                                };
                                Invoke(page, handler, grid, e);
                                Assert(e.Handled, $"{theme}/{mode}/{split}: header click is suppressed for {source.GetType().Name}");
                                Assert(!(bool)GetField(page, "_clickedOnEmptyColumnArea")! && !(bool)GetField(page, "_previewMouseRightButtonDownHandled")!, "Header clears stale empty-area flags");
                                Assert(model.SelectedItem == selected, "Header does not clear the selected file");
                                if (handler == "ListView_MouseRightButtonUp")
                                {
                                    var menu = DetailsMenu(grid);
                                    Assert(menu != null && menu.Items.OfType<MenuItem>().Count(item => item.IsCheckable) == 8, "Header opens the column menu instead of file actions");
                                    menu!.IsOpen = false;
                                }
                            }
                        }
                        var bodyEvent = new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Right) { RoutedEvent = UIElement.PreviewMouseRightButtonDownEvent, Source = grid };
                        Invoke(page, "ListViewOrDataGrid_PreviewMouseRightButtonDown", grid, bodyEvent);
                        Assert(!bodyEvent.Handled && (bool)GetField(page, "_clickedOnEmptyColumnArea")!, "Body empty-area menu remains available");
                        var row = new DataGridRow();
                        var rowEvent = new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Right) { RoutedEvent = UIElement.PreviewMouseRightButtonDownEvent, Source = row };
                        SetField(page, "_clickedOnEmptyColumnArea", false);
                        Invoke(page, "ListViewOrDataGrid_PreviewMouseRightButtonDown", grid, rowEvent);
                        Assert(!rowEvent.Handled && !(bool)GetField(page, "_clickedOnEmptyColumnArea")!, "File row continues to its row handler");
                    }
                }
            }
        }
        finally { window.Close(); }
    }

    private static void CheckHeaderGridLines(WindowSettingsService service, DataGrid grid, DataGridColumnHeader header, string layout)
    {
        var border = (Border)header.Template.FindName("HeaderBorder", header);
        var separator = (Border)header.Template.FindName("ColumnSeparator", header);
        var settings = service.GetSettings();
        var originalLines = (settings.ShowHorizontalGridLines, settings.ShowVerticalGridLines);
        try
        {
            foreach (var (horizontal, vertical, expected) in new[]
            {
                (false, false, DataGridGridLinesVisibility.None),
                (false, true, DataGridGridLinesVisibility.Vertical),
                (true, false, DataGridGridLinesVisibility.Horizontal),
                (true, true, DataGridGridLinesVisibility.All)
            })
            {
                service.SetGridLines(horizontal, vertical);
                Pump();
                Assert(grid.GridLinesVisibility == expected, $"{layout}: detail grid reacts immediately to {expected}");
                Assert(separator.Opacity == (vertical ? 1 : 0) && separator.Visibility == header.SeparatorVisibility,
                    $"{layout}/{expected}: header separators follow the vertical grid lines setting");
                Assert(border.BorderThickness == new Thickness(0, 0, 0, 1),
                    $"{layout}/{expected}: the bottom border is independent of vertical separators");
            }
        }
        finally
        {
            service.SetGridLines(originalLines.ShowHorizontalGridLines, originalLines.ShowVerticalGridLines);
            Pump();
        }
    }

    private static void CheckFlatHeaderSurfaces(IEnumerable<DataGridColumnHeader> headers, string theme)
    {
        foreach (var header in headers)
        {
            var surface = header.Template.FindName("HeaderSurface", header) as Grid;
            var border = header.Template.FindName("HeaderBorder", header) as Border;
            Assert(surface?.Background is SolidColorBrush && border?.Background is SolidColorBrush &&
                border.BorderThickness == new Thickness(0, 0, 0, 1),
                $"{theme}: column headers and filler use flat theme brushes with a bottom rule");
            if (header.Column == null) continue;
            var grip = (Thumb)header.Template.FindName("PART_RightHeaderGripper", header);
            Assert(grip.Width == 8, $"{theme}: column header retains its resize grip width");
        }
    }

    private static void CheckAuxiliaryGridHeaders(string root, string theme)
    {
        var owner = new Window { Content = new Grid(), Left = -10000, Top = -10000, ShowInTaskbar = false };
        Window? files = null;
        Window? properties = null;
        try
        {
            owner.Show();
            var tags = new FastExplorer.Views.Pages.SettingsPage.TagsSettingsPage();
            files = new FastExplorer.Views.Windows.TaggedFilesListDialog(database: new TagDatabaseService(
                System.IO.Path.Combine(root, "flat-header-fixture.db")));
            var path = System.IO.Path.Combine(root, "flat-header-properties.txt");
            System.IO.File.WriteAllText(path, "fixture");
            var propertiesTask = FastExplorer.Views.Windows.PropertiesDialog.CreateAsync(path);
            Await(propertiesTask);
            properties = propertiesTask.Result;
            // Lay out the grids without loading the tag database or showing dialogs.
            foreach (var grid in new[]
            {
                (DataGrid)tags.FindName("TagsDataGrid"),
                (DataGrid)files.FindName("TaggedPathsDataGrid"),
                (DataGrid)properties.FindName("PermissionsDataGrid")
            })
            {
                grid.Measure(new Size(800, 400));
                grid.Arrange(new Rect(0, 0, 800, 400));
                grid.UpdateLayout();
                var headers = Descendants<DataGridColumnHeader>(grid).ToArray();
                Assert(headers.Count(header => header.Column != null) == grid.Columns.Count,
                    $"{theme}: {grid.Name} realizes all of its actual column headers");
                CheckFlatHeaderSurfaces(headers, theme);
            }
        }
        finally
        {
            properties?.Close();
            files?.Close();
            owner.Close();
        }
    }
}

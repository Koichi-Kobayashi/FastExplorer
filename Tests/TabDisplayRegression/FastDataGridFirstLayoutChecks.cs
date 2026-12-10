using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using FastExplorer.Controls;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;

internal static partial class Program
{
    private static void CheckSideTabInitialPresentation(ExplorerPage page, WindowSettingsService service)
    {
        var settings = service.GetSettings();
        var previousLeft = settings.LeftSideTabWidth;
        var previousRight = settings.RightSideTabWidth;
        settings.LeftSideTabWidth = 232;
        settings.RightSideTabWidth = 266;
        try
        {
            var left = new SideTabStrip { DataContext = page, Owner = new TabControl { Name = "LeftPaneTabControl" } };
            Assert(left.Visibility == Visibility.Collapsed, "The default Top mode collapses the side strip before Loaded.");
            left.Mode = TabDisplayMode.Side;
            var right = new SideTabStrip { Mode = TabDisplayMode.Side, DataContext = page,
                Owner = new TabControl { Name = "RightPaneTabControl" } };
            Assert(left.Visibility == Visibility.Visible && right.Visibility == Visibility.Visible &&
                left.Width == 232 && right.Width == 266, "Both Side strips have their saved widths before Loaded.");
        }
        finally
        {
            settings.LeftSideTabWidth = previousLeft;
            settings.RightSideTabWidth = previousRight;
        }
    }

    private static void CheckFastGridFirstLayout(Application app, WindowSettingsService service, string root)
    {
        const int rowCount = 1000;
        var paths = new[] { Path.Combine(root, "first-layout-left"), Path.Combine(root, "first-layout-right") };
        foreach (var folder in paths)
        {
            Directory.CreateDirectory(folder);
            for (int i = 0; i < rowCount; i++) File.WriteAllText(Path.Combine(folder, $"file-{i:0000}.txt"), "fixture");
        }

        CheckLayout(app, service, "Light");
        ConfigurePageResources(app);
        bool fastGridEnabled = FastDetailsLayoutBinding.IsEnabled;
        ExplorerPage? observedPage = null;
        var firstLoaded = new Dictionary<DataGrid, (bool Visible, int Rows, int Items, bool DetailsEnabled)>();
        EventManager.RegisterClassHandler(typeof(DataGrid), FrameworkElement.LoadedEvent, new RoutedEventHandler((sender, _) =>
        {
            if (observedPage is null || sender is not DataGrid grid ||
                grid.Name is not ("FileDataGrid" or "SplitFileDataGrid") ||
                !ReferenceEquals(Window.GetWindow(grid)?.Content, observedPage)) return;
            firstLoaded.TryAdd(grid, (grid.IsVisible, Descendants<DataGridRow>(grid).Count(), grid.Items.Count, FastExplorer.Helpers.DetailsColumnBehavior.GetEnabled(grid)));
        }));
        var firstSamples = new List<double>();
        var secondSamples = new List<double>();
        var startupCounts = new List<(int Expected, bool Trial, int Grids, int Visible, int Rows, int Items, int DetailsEnabled)>();
        for (int attempt = 0; attempt < 5; attempt++)
        {
            foreach (bool split in new[] { false, true })
                Measure(split, grouped: false, split ? secondSamples : firstSamples, record: attempt > 0);
        }
        Measure(split: true, grouped: true, [], record: false);
        Console.WriteLine($"FIRST LAYOUT mode={(fastGridEnabled ? "trial" : "standard")} rows-per-pane={rowCount} " +
            $"single-median={Median(firstSamples):F2} ms split-median={Median(secondSamples):F2} ms");
        foreach (var startup in startupCounts)
        {
            Assert(startup.Grids == (startup.Trial ? 0 : startup.Expected), "Only panes that need a WPF fallback may load one.");
            Assert(startup.Trial
                ? startup.Visible == 0 && startup.Rows == 0 && startup.Items == 0 && startup.DetailsEnabled == 0
                : startup.Visible == startup.Expected && startup.Rows >= startup.Expected && startup.DetailsEnabled == startup.Expected,
                $"Startup WPF grid layout must match the displayed details surface. Observed {startup}.");
        }

        void Measure(bool split, bool grouped, List<double> samples, bool record)
        {
            var fs = new FileSystemService();
            var vm = new ExplorerPageViewModel(fs, windowSettingsService: service) { IsSplitPaneEnabled = split };
            var tabs = new List<ExplorerTab>();
            for (int pane = 0; pane < (split ? 2 : 1); pane++)
            {
                var tab = Tab("Startup " + pane, service);
                var model = tab.ViewModel;
                SetField(model, "_cloudStatus", new CloudStatusSession(
                    () => Task.FromResult<IReadOnlyList<(string, string)>>([])));
                model.CurrentPath = tab.CurrentPath = paths[pane];
                model.IsHomePage = false;
                model.ViewMode = ViewMode.Details;
                ((FileSystemItemCollection)model.Items).Initialize((IReadOnlyList<FileSystemItem>)fs.GetItems(paths[pane], throwOnError: true));
                if (grouped) model.SetGroupBy("Name");
                tabs.Add(tab);
            }

            if (split)
            {
                vm.LeftPaneTabs.Add(tabs[0]); vm.SelectedLeftPaneTab = tabs[0];
                vm.RightPaneTabs.Add(tabs[1]); vm.SelectedRightPaneTab = tabs[1];
            }
            else
            {
                vm.Tabs.Add(tabs[0]); vm.SelectedTab = tabs[0];
            }

            var page = new ExplorerPage(vm);
            if (!split && !grouped && !record) CheckSideTabInitialPresentation(page, service);
            SetField(page, "_cachedWindowSettingsService", service);
            typeof(ExplorerPage).GetProperty("FastDetailsShellOverlayCache", BindingFlags.Instance | BindingFlags.NonPublic)
                ?.SetValue(page, new ShellOverlayCache(_ => default, (_, _) => null));
            var window = new Window { Content = page, Width = 1400, Height = 650, Left = -10000, Top = -10000,
                ShowActivated = false, ShowInTaskbar = false };
            observedPage = page;
            firstLoaded.Clear();
            bool expectFastGrid = fastGridEnabled;
#if FASTDATAGRID_DETAILS
            bool fastGridMeasuredBeforeLoaded = false;
            page.Loaded += (_, _) => fastGridMeasuredBeforeLoaded = Descendants<FastDataGrid.FastDataGrid>(page)
                .Count(grid => grid.ActualHeight > 0 && grid.RowCount == rowCount &&
                    !grid.GetVisibleCellBounds(0, 0).IsEmpty) == tabs.Count;
#endif
            long start = Stopwatch.GetTimestamp();
            double firstLayout = -1;
            page.LayoutUpdated += ObserveLayout;
            try
            {
                window.Show();
                SettleColumns(() => firstLayout >= 0, "The initial list is laid out in every pane.");
#if FASTDATAGRID_DETAILS
                if (expectFastGrid)
                    Assert(fastGridMeasuredBeforeLoaded, "The first page layout includes the file rows before Loaded.");
#endif
                if (record) samples.Add(firstLayout);
                Assert(!Descendants<ListView>(page).Any(list => list.Name == "FileListView"),
                    "Details startup leaves the alternate list unconstructed.");
                Assert(!Descendants<Border>(page).Any(border => border.Name == "PreviewPaneBorder"),
                    "Startup leaves closed preview panes unconstructed.");
                var relevant = firstLoaded.Where(entry => entry.Key.Name == (split ? "SplitFileDataGrid" : "FileDataGrid") &&
                    entry.Key.DataContext is ExplorerTab tab && tabs.Contains(tab)).Select(entry => entry.Value).ToArray();
                startupCounts.Add((tabs.Count, expectFastGrid, relevant.Length, relevant.Count(entry => entry.Visible),
                    relevant.Sum(entry => entry.Rows), relevant.Sum(entry => entry.Items), relevant.Count(entry => entry.DetailsEnabled)));
                if (expectFastGrid && !record)
                {
                    Assert(!Descendants<DataGrid>(page).Any(grid => grid.Name is "FileDataGrid" or "SplitFileDataGrid"),
                        "FastDataGrid startup does not construct the standard grid.");
                    var model = tabs[0].ViewModel;
#if FASTDATAGRID_DETAILS
                    var grid = Descendants<FastDataGrid.FastDataGrid>(page).Single(element => element.IsVisible &&
                        ReferenceEquals(element.DataContext, tabs[0]));
                    model.SetGroupBy(grouped ? "None" : "Name");
                    SettleColumns(() => grid.ItemsSource is FastDataGrid.IFastDataGridGroupedItems groups &&
                        (groups.GroupHeaders.Count != 0) == !grouped && grid.IsVisible,
                        "Switching groups keeps FastDataGrid in the same pane.");
#endif
                }
                if (!record && !grouped)
                {
                    var selected = tabs[^1];
                    selected.ViewModel.ViewMode = ViewMode.List;
                    ListView? list = null;
                    SettleColumns(() =>
                    {
                        list = Descendants<ListView>(page).SingleOrDefault(view => view.Name == "FileListView");
                        return list is { IsVisible: true } && list.Items.Count == rowCount;
                    }, "Changing the view mode creates the alternate list.");
                    Assert(ReferenceEquals(list?.DataContext, selected), "Only the chosen pane creates its alternate list.");
                    selected.ViewModel.ViewMode = ViewMode.Details;
                    SettleColumns(() => !list!.IsVisible, "Changing back to Details hides the alternate list.");
                    selected.ViewModel.ViewMode = ViewMode.List;
                    SettleColumns(() => list!.IsVisible, "Returning to List reuses the realized list.");

                    selected.ViewModel.TogglePreviewPaneCommand.Execute(null);
                    Border? preview = null;
                    SettleColumns(() =>
                    {
                        preview = Descendants<Border>(page).SingleOrDefault(border => border.Name == "PreviewPaneBorder");
                        return preview is { IsVisible: true };
                    }, "Opening preview constructs the requested pane.");
                    Assert(ReferenceEquals(preview?.DataContext, selected), "Preview belongs to the chosen pane.");
                    selected.ViewModel.TogglePreviewPaneCommand.Execute(null);
                    SettleColumns(() => !preview!.IsVisible, "Closing preview hides the realized pane.");
                }
                if (!record || grouped)
                    Console.WriteLine($"LAYOUT split={split} grouped={grouped} first={firstLayout:F2} ms " +
                        $"standard-loaded={relevant.Length} standard-visible={relevant.Count(entry => entry.Visible)} " +
                        $"standard-rows={relevant.Sum(entry => entry.Rows)}");
            }
            finally
            {
                page.LayoutUpdated -= ObserveLayout;
                observedPage = null;
                window.Close();
                foreach (var tab in tabs) tab.ViewModel.CleanupTabResources();
                Pump();
            }

            void ObserveLayout(object? sender, EventArgs e)
            {
                if (firstLayout >= 0) return;
                var visibleViews = Descendants<FrameworkElement>(page).Where(element =>
                    element.IsVisible && element.ActualHeight > 0 && element.DataContext is ExplorerTab tab && tabs.Contains(tab));
                var ready = expectFastGrid
                    ? visibleViews.Count(element => AutomationProperties.GetAutomationId(element) == "FastDataGridTrial" &&
                        Equals(element.GetType().GetProperty("RowCount")?.GetValue(element), rowCount))
                    : visibleViews.OfType<DataGrid>().Count(grid =>
                        Descendants<DataGridRow>(grid).Any());
                if (ready == tabs.Count) firstLayout = Stopwatch.GetElapsedTime(start).TotalMilliseconds;
            }
        }

        static double Median(List<double> samples) => samples.Order().Skip((samples.Count - 1) / 2).Take(2).Average();
    }
}

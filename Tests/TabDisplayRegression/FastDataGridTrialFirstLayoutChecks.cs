using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;

internal static partial class Program
{
    private static void CheckTrialFirstLayout(Application app, WindowSettingsService service, string root)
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
        bool trialEnabled = Environment.GetEnvironmentVariable("FASTEXPLORER_FASTDATAGRID") == "1";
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
        Console.WriteLine($"FIRST LAYOUT mode={(trialEnabled ? "trial" : "standard")} rows-per-pane={rowCount} " +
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
            SetField(page, "_cachedWindowSettingsService", service);
            typeof(ExplorerPage).GetProperty("TrialShellOverlayCache", BindingFlags.Instance | BindingFlags.NonPublic)
                ?.SetValue(page, new ShellOverlayCache(_ => default, (_, _) => null));
            var window = new Window { Content = page, Width = 1400, Height = 650, Left = -10000, Top = -10000,
                ShowActivated = false, ShowInTaskbar = false };
            observedPage = page;
            firstLoaded.Clear();
            bool expectTrial = trialEnabled && !grouped;
            long start = Stopwatch.GetTimestamp();
            double firstLayout = -1;
            page.LayoutUpdated += ObserveLayout;
            try
            {
                window.Show();
                SettleColumns(() => firstLayout >= 0, "The initial list is laid out in every pane.");
                if (record) samples.Add(firstLayout);
                var relevant = firstLoaded.Where(entry => entry.Key.Name == (split ? "SplitFileDataGrid" : "FileDataGrid") &&
                    entry.Key.DataContext is ExplorerTab tab && tabs.Contains(tab)).Select(entry => entry.Value).ToArray();
                startupCounts.Add((tabs.Count, expectTrial, relevant.Length, relevant.Count(entry => entry.Visible),
                    relevant.Sum(entry => entry.Rows), relevant.Sum(entry => entry.Items), relevant.Count(entry => entry.DetailsEnabled)));
                if (expectTrial && !record)
                {
                    Assert(!Descendants<DataGrid>(page).Any(grid => grid.Name is "FileDataGrid" or "SplitFileDataGrid"),
                        "FastDataGrid startup does not construct the standard grid.");
                    var model = tabs[0].ViewModel;
                    model.SetGroupBy("Name");
                    SettleColumns(() => Descendants<DataGrid>(page).Count(grid => grid.IsVisible && ReferenceEquals(grid.DataContext, tabs[0])) == 1,
                        "Enabling groups realizes the standard grid in the affected pane.");
                    model.SetGroupBy("None");
                    SettleColumns(() => Descendants<FrameworkElement>(page).Any(element => element.IsVisible &&
                        ReferenceEquals(element.DataContext, tabs[0]) && AutomationProperties.GetAutomationId(element) == "FastDataGridTrial"),
                        "Disabling groups restores FastDataGrid in the same pane.");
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
                var ready = expectTrial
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

using System.Diagnostics;
using System.IO;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Media;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;

internal static partial class Program
{
    private sealed class RightPaneTimingModel(WindowSettingsService settings)
        : ExplorerViewModel(new FileSystemService(), windowSettingsService: settings)
    {
        internal int TagDelay;
        internal long TagFinished;

        protected override async Task LoadTagsForItemsAsync(List<FileSystemItem> items, CancellationToken ct)
        {
            if (TagDelay != 0) await Task.Delay(TagDelay, ct);
            await base.LoadTagsForItemsAsync(items, ct);
            Interlocked.Exchange(ref TagFinished, Stopwatch.GetTimestamp());
        }
    }

    // 任意のフォルダーを読む計測用。タグDBと移動元はテスト専用ディレクトリに置く。
    private static void CheckRightPaneNavigation(Application app, WindowSettingsService service, string root, string target)
    {
        if (Environment.GetEnvironmentVariable("FASTEXPLORER_FASTDATAGRID") != "1")
            throw new InvalidOperationException("Right-pane measurement requires the FastDataGrid trial.");

        var source = Directory.CreateDirectory(Path.Combine(root, "navigation-source")).FullName;
        File.WriteAllText(Path.Combine(source, "source.txt"), "fixture");
        var leftSource = Directory.CreateDirectory(Path.Combine(root, "left-source")).FullName;
        File.WriteAllText(Path.Combine(leftSource, "left.txt"), "fixture");
        var expected = new FileSystemService().GetItems(target, throwOnError: true).ToArray();
        Assert(expected.Length > 0 && expected.Any(item => !item.IsHidden), "The requested folder has visible items.");
        var database = new TagDatabaseService(Path.Combine(root, "navigation-tags.db"));
        Await(database.EnsureAsync());

        CheckLayout(app, service, "Light");
        ConfigurePageResources(app);
        var vm = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service) { IsSplitPaneEnabled = true };
        var left = Tab("Left", service);
        left.ViewModel.TagDatabase = database;
        var model = new RightPaneTimingModel(service) { TagDatabase = database };
        var right = new ExplorerTab { Title = "Right", ViewModel = model, IsItemsLoaded = true };
        vm.LeftPaneTabs.Add(left);
        vm.SelectedLeftPaneTab = left;
        vm.RightPaneTabs.Add(right);
        vm.SelectedRightPaneTab = right;
        vm.ActivePane = 2;
        var page = new ExplorerPage(vm);
        SetField(page, "_cachedWindowSettingsService", service);
        var window = new Window { Content = page, Width = 1400, Height = 650, Left = -10000, Top = -10000,
            ShowActivated = false, ShowInTaskbar = false };
        try
        {
            window.Show();
            Await(left.ViewModel.TryNavigateToPathAsync(leftSource));
            Await(left.ViewModel.PendingInitialTags);
            _ = Measure(0);
            foreach (int delay in new[] { 0, 750 })
            {
                var samples = Enumerable.Range(0, 5).Select(_ => Measure(delay)).ToArray();
                Console.WriteLine($"RIGHT NAVIGATION items={expected.Length} injected-tag-delay={delay} ms: " +
                    $"first-render={Median(samples.Select(sample => sample.Rows)):F2} ms, " +
                    $"command-ready={Median(samples.Select(sample => sample.Command)):F2} ms, " +
                    $"tag-finished={Median(samples.Select(sample => sample.Tags)):F2} ms");
            }
        }
        finally
        {
            window.Close();
            model.CleanupTabResources();
            left.ViewModel.CleanupTabResources();
        }

        (double Rows, double Command, double Tags) Measure(int delay)
        {
            model.TagDelay = 0;
            Await(model.TryNavigateToPathAsync(source));
            Await(model.PendingInitialTags);
            Pump();
            model.TagDelay = delay;
            Interlocked.Exchange(ref model.TagFinished, 0);
            long start = Stopwatch.GetTimestamp();
            double rowsMs = -1;
            CompositionTarget.Rendering += Render;
            try
            {
                var navigation = model.TryNavigateToPathAsync(target);
                double commandMs = -1;
                var completion = navigation.ContinueWith(_ =>
                    commandMs = Stopwatch.GetElapsedTime(start).TotalMilliseconds, CancellationToken.None,
                    TaskContinuationOptions.ExecuteSynchronously, TaskScheduler.Default);
                Await(navigation);
                Await(completion);
                Assert(navigation.Result, "The selected right pane can open the requested folder.");
                SettleColumns(() => rowsMs >= 0, "The right pane renders rows from the requested folder.");
                Await(model.PendingInitialTags);
                long tags = Interlocked.Read(ref model.TagFinished);
                Assert(tags != 0 && left.ViewModel.CurrentPath == leftSource, "Tag loading finishes and the left pane keeps its folder.");
                return (rowsMs, commandMs, Stopwatch.GetElapsedTime(start, tags).TotalMilliseconds);
            }
            finally { CompositionTarget.Rendering -= Render; }

            void Render(object? sender, EventArgs e)
            {
                if (rowsMs >= 0 || !string.Equals(model.CurrentPath, target, StringComparison.OrdinalIgnoreCase)) return;
                var trial = Descendants<FrameworkElement>(page).FirstOrDefault(element =>
                    element.IsVisible && element.ActualHeight > 0 && ReferenceEquals(element.DataContext, right) &&
                    AutomationProperties.GetAutomationId(element) == "FastDataGridTrial");
                if (trial?.GetType().GetProperty("ItemsSource")?.GetValue(trial) is IReadOnlyList<FileSystemItem> rows &&
                    rows.Count > 0 && string.Equals(Path.GetDirectoryName(rows[0].FullPath), target, StringComparison.OrdinalIgnoreCase))
                    rowsMs = Stopwatch.GetElapsedTime(start).TotalMilliseconds;
            }
        }

        static double Median(IEnumerable<double> values) => values.Order().ElementAt(2);
    }
}

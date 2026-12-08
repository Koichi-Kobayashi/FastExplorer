using System.Diagnostics;
using System.IO;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Media;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;
using FastExplorer.Views.Pages.SettingsPage;
using ToggleSwitch = Wpf.Ui.Controls.ToggleSwitch;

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
        CheckSwipeSetting();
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
            window.Width = 780;
            window.UpdateLayout();
            CheckSwipeOverlay();
            window.Width = 1400;
            window.UpdateLayout();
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

        void CheckSwipeSetting()
        {
            var settingsFile = Path.Combine(root, "swipe-settings.json");
            File.WriteAllText(settingsFile, "{}");
            var swipeSettings = new WindowSettingsService(settingsFile);
            var settingsPage = new GeneralSettingsPage(new SettingsViewModel(swipeSettings));
            var toggle = (ToggleSwitch)settingsPage.FindName("TouchpadHistorySwipeToggle");

            Assert(toggle.IsChecked == false, "An existing settings file without a swipe setting leaves it off.");
            toggle.SetCurrentValue(ToggleSwitch.IsCheckedProperty, true);
            Pump();
            Assert(swipeSettings.GetSettings().IsTouchpadHistorySwipeEnabled &&
                new WindowSettingsService(settingsFile).GetSettings().IsTouchpadHistorySwipeEnabled,
                "The Settings toggle enables swipes and saves the preference.");
            toggle.SetCurrentValue(ToggleSwitch.IsCheckedProperty, false);
            Pump();
            Assert(!swipeSettings.GetSettings().IsTouchpadHistorySwipeEnabled &&
                !new WindowSettingsService(settingsFile).GetSettings().IsTouchpadHistorySwipeEnabled,
                "The Settings toggle disables swipes and saves the preference.");
        }

        void CheckSwipeOverlay()
        {
            var grid = Descendants<FrameworkElement>(page).Single(element =>
                element.IsVisible && ReferenceEquals(element.DataContext, right) &&
                AutomationProperties.GetAutomationId(element) == "FastDataGridTrial");
            var scroll = Descendants<ScrollViewer>(grid).First();
            Assert(scroll.ScrollableWidth > 0, "The right file list can scroll horizontally.");
            scroll.ScrollToRightEnd();
            SettleColumns(() => scroll.HorizontalOffset > 0, "The file list has room to scroll left.");
            var center = new Point(grid.ActualWidth / 2, grid.ActualHeight / 2);
            var point = grid.PointToScreen(center);
            var indicator = (FrameworkElement)page.FindName("HistorySwipeIndicator");
            var backTarget = page.GetTouchpadHistoryTarget(point) ??
                throw new InvalidOperationException("The right detail grid should accept history swipes.");
            Assert(ReferenceEquals(backTarget.Surface, grid) && backTarget.Pane == 2, "The swipe targets the right detail grid.");
            Assert(!page.CanNavigateTouchpadHistory(backTarget, back: false),
                "Forward is unavailable when the history stack is empty.");
            Assert(page.CanNavigateTouchpadHistory(backTarget, back: true),
                "Back is available even when the file list can scroll left.");
            page.ShowTouchpadHistorySwipe(backTarget, back: true, progress: 0.5);
            window.UpdateLayout();
            var indicatorCenter = new Point(indicator.ActualWidth / 2, indicator.ActualHeight / 2);
            double readyInset = Math.Min(166, center.X);
            var previewPosition = indicator.TranslatePoint(indicatorCenter, grid);
            Assert(indicator.IsVisible && previewPosition.X > 0 && previewPosition.X < readyInset,
                "The Back arrow is already moving into the list before the swipe is ready.");
            page.ShowTouchpadHistorySwipe(backTarget, back: true, progress: 1);
            window.UpdateLayout();
            var backPosition = indicator.TranslatePoint(indicatorCenter, grid);
            Assert(indicator.IsVisible && Math.Abs(backPosition.X - readyInset) < 1 &&
                Math.Abs(backPosition.Y - center.Y) < 1, "The Back arrow reaches its inset from the left edge of the right file list.");
            page.HideTouchpadHistorySwipe();

            page.CompleteTouchpadHistorySwipe(backTarget, back: true);
            SettleColumns(() => string.Equals(model.CurrentPath, source, StringComparison.OrdinalIgnoreCase),
                "Releasing the Back swipe opens the previous folder in the right pane.");
            scroll.ScrollToLeftEnd();
            SettleColumns(() => scroll.ScrollableWidth > 0 && scroll.HorizontalOffset == 0,
                "The file list has room to scroll right.");
            var forwardTarget = page.GetTouchpadHistoryTarget(point) ??
                throw new InvalidOperationException("Returning to the previous folder should allow Forward.");
            Assert(page.CanNavigateTouchpadHistory(forwardTarget, back: false),
                "Forward is available after going back even when the list can scroll right.");
            page.ShowTouchpadHistorySwipe(forwardTarget, back: false, progress: 1);
            window.UpdateLayout();
            var forwardPosition = indicator.TranslatePoint(indicatorCenter, grid);
            Assert(indicator.IsVisible && Math.Abs(grid.ActualWidth - forwardPosition.X - readyInset) < 1 &&
                Math.Abs(forwardPosition.Y - center.Y) < 1, "The Forward arrow reaches the matching inset from the right edge.");
            page.HideTouchpadHistorySwipe();
            page.CompleteTouchpadHistorySwipe(forwardTarget, back: false);
            SettleColumns(() => string.Equals(model.CurrentPath, target, StringComparison.OrdinalIgnoreCase),
                "Releasing the Forward swipe opens the forward history entry in the right pane.");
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

using System.Collections;
using System.Diagnostics;
using System.IO;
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
    private static void CheckFastGridCloudStatus(WindowSettingsService service, string root)
    {
        var cloudFolder = Directory.CreateDirectory(Path.Combine(root, "cloud-status-trial")).FullName;
        var normalFolder = Directory.CreateDirectory(Path.Combine(root, "local-status-trial")).FullName;
        const int rows = 200;
        for (int i = 0; i < rows; i++) File.WriteAllText(Path.Combine(cloudFolder, $"cloud-{i:000}.txt"), "fixture");

        var state = (int)CloudItemState.OnlineOnly;
        using var firstBatch = new ManualResetEventSlim();
        using var afterScroll = new ManualResetEventSlim();
        var cache = new CloudStatusCache(path =>
        {
            if (Path.GetFileName(path) == "cloud-001.txt") firstBatch.Wait(TimeSpan.FromSeconds(5));
            if (Path.GetFileName(path) == "cloud-046.txt") afterScroll.Wait(TimeSpan.FromSeconds(5));
            return CloudStatusResult.FromShell(path, 0, 19, (uint)Volatile.Read(ref state));
        });
        var discovery = new TaskCompletionSource<IReadOnlyList<(string, string)>>(TaskCreationOptions.RunContinuationsAsynchronously);
        var session = new CloudStatusSession(() => discovery.Task, cache);
        var vm = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
        var tab = Tab("Trial OneDrive status", service);
        SetField(tab.ViewModel, "_cloudStatus", session);
        vm.Tabs.Add(tab);
        vm.SelectedTab = tab;
        tab.ViewModel.ViewMode = ViewMode.Details;
        var page = new ExplorerPage(vm);
        SetField(page, "_cachedWindowSettingsService", service);
        var window = new Window { Content = page, Width = 1100, Height = 625, ShowInTaskbar = false, ShowActivated = false };
        var originalSettings = service.GetDetailsColumns();

        try
        {
            window.Show();
            Await(tab.ViewModel.TryNavigateToPathAsync(cloudFolder));
            Pump();
            var trial = Trial();
            var bounds = trial.GetType().GetMethod("GetVisibleCellBounds")!.Invoke(trial, [0, 0]);
            Assert(session.IsResolvingEligibility && trial.IsVisible && bounds is Rect { IsEmpty: false } &&
                Equals(trial.GetType().GetProperty("RowCount")!.GetValue(trial), rows) && StatusColumn(trial) is null && Badges().Length == 0,
                "Files are laid out while OneDrive discovery is pending, with no provisional status column or badges.");
            discovery.SetResult([("Fixture", cloudFolder)]);
            Until(() => Badges().Any(badge => badge.IsPresentationReady) &&
                Badges().Any(badge => badge.Item?.Name == "cloud-001.txt" && !badge.IsPresentationReady),
                "The first badge becomes ready while a second visible row is still loading.");
            Assert(Badges().All(badge => badge.Opacity == 0) && trial.IsVisible,
                "The first ready badge waits for the group without hiding the list.");
            firstBatch.Set();
            Until(() => Badges() is { Length: > 0 } views && views.All(view => view.Opacity == 1 &&
                view.DisplayedStatus?.State == CloudItemState.OnlineOnly),
                "The trial displays the available Shell status for all visible rows.");
            var columns = (IList)trial.GetType().GetProperty("Columns")!.GetValue(trial)!;
            var status = StatusColumn(trial)!;
            Assert(ReferenceEquals(trial, Trial()), "Resolving OneDrive eligibility keeps the existing file list.");
            Assert(columns.IndexOf(status) == 1 && !(bool)status.GetType().GetProperty("CanUserSort")!.GetValue(status)!,
                "OneDrive has a dedicated, non-sortable status column beside Name.");

            var firstBadges = Badges();
            var scrolling = (ScrollViewer)((Decorator)trial).Child;
            Assert(firstBadges.Length <= Math.Ceiling(scrolling.ViewportHeight / tab.ViewModel.ListViewItemHeight) + 1 &&
                cache.Statistics.Queries < rows &&
                firstBadges.All(badge => badge.Parent is Canvas { IsHitTestVisible: false }),
                "Only visible rows query status and the badges do not intercept list input.");
            var firstItem = firstBadges.First().Item;
            trial.GetType().GetMethod("ScrollToOffsets")!.Invoke(trial, [0d, 45d * tab.ViewModel.ListViewItemHeight]);
            Until(() => Badges().Any(badge => badge.Item?.Name == "cloud-045.txt" && badge.Opacity == 1) &&
                Badges().Any(badge => badge.Item?.Name == "cloud-046.txt" && !badge.IsPresentationReady && badge.Opacity == 0),
                "The deadline publishes ready badges even when another visible item is still loading.");
            afterScroll.Set();
            Until(() => Badges() is { Length: > 0 } views && views.All(view => view.Item != firstItem && view.Opacity == 1 &&
                view.DisplayedStatus?.State == CloudItemState.OnlineOnly),
                "Scrolling releases offscreen badges and loads the newly visible rows.");

            Volatile.Write(ref state, (int)CloudItemState.AlwaysAvailable);
            long generation = session.Generation;
            session.Refresh(force: false);
            Until(() => Badges() is { Length: > 0 } views && views.All(view =>
                view.DisplayedStatus is { State: CloudItemState.AlwaysAvailable } found && found.Generation > generation),
                "Refreshing the active OneDrive folder updates the visible badges to the latest session.");

            service.SetDetailsColumns(originalSettings.Select(setting => setting.Id == "CloudStatus"
                ? setting with { IsVisible = false } : setting));
            Pump();
            Assert(StatusColumn(Trial()) is null && Badges().Length == 0, "The existing status column hide setting removes the trial column.");
            service.SetDetailsColumns(originalSettings.Select(setting => setting.Id == "CloudStatus"
                ? setting with { IsVisible = true, Width = 87 } : setting));
            Until(() => StatusColumn(Trial()) is { } restored &&
                Equals(restored.GetType().GetProperty("Width")!.GetValue(restored), 87d) && Badges().Length > 0,
                "Showing the status column uses the saved width.");

            var sawPendingAfterDiscovery = false;
            session.PropertyChanged += (_, _) => sawPendingAfterDiscovery |= session.IsResolvingEligibility;
            Await(tab.ViewModel.TryNavigateToPathAsync(normalFolder));
            Pump();
            Assert(Trial().IsVisible && StatusColumn(Trial()) is null && Badges().Length == 0,
                "Ordinary folders show immediately without status controls once roots are known.");
            Await(tab.ViewModel.TryNavigateToPathAsync(cloudFolder));
            Pump();
            Assert(!sawPendingAfterDiscovery && Trial().IsVisible && StatusColumn(Trial()) is not null,
                "Navigating with resolved roots changes the column without a provisional layout.");
        }
        finally
        {
            firstBatch.Set();
            afterScroll.Set();
            window.Close();
            tab.ViewModel.CleanupTabResources();
            service.SetDetailsColumns(originalSettings);
        }

        FrameworkElement Trial() => Descendants<FrameworkElement>(page).Single(element =>
            AutomationProperties.GetAutomationId(element) == "FastDataGridTrial");
        CloudStatusImage[] Badges() => Descendants<CloudStatusImage>(page).Where(badge => badge.IsVisible).ToArray();

        static object? StatusColumn(FrameworkElement trial) =>
            ((IEnumerable)trial.GetType().GetProperty("Columns")!.GetValue(trial)!).Cast<object>()
                .SingleOrDefault(column => Equals(column.GetType().GetProperty("AutomationId")!.GetValue(column), "CloudStatus"));

        static void Until(Func<bool> condition, string message)
        {
            var elapsed = Stopwatch.StartNew();
            bool complete;
            while (!(complete = condition()) && elapsed.Elapsed < TimeSpan.FromSeconds(8))
            {
                Pump();
                Thread.Sleep(5);
            }
            Assert(complete, message);
        }
    }
}

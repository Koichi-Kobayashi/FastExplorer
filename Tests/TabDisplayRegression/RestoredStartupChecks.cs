using System.Collections.Specialized;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Markup;
using System.Windows.Threading;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;

internal static partial class Program
{
    private static void CheckSplitReopen(string root)
    {
        string leftFolder = Directory.CreateDirectory(Path.Combine(root, "split-left")).FullName;
        string rightFolder = Directory.CreateDirectory(Path.Combine(root, "split-right")).FullName;
        string hiddenFolder = Directory.CreateDirectory(Path.Combine(root, "split-hidden")).FullName;
        string leftFile = Path.Combine(leftFolder, "left.txt");
        string rightFile = Path.Combine(rightFolder, "right.txt");
        File.WriteAllText(leftFile, "left");
        File.WriteAllText(rightFile, "right");

        var settingsPath = Path.Combine(root, "split-reopen.json");
        var service = new WindowSettingsService(settingsPath);
        var settings = service.GetSettings();
        settings.IsSplitPaneEnabled = true;
        settings.LeftPaneTabPaths = [leftFolder];
        settings.RightPaneTabPaths = [hiddenFolder, rightFolder];
        settings.SelectedRightPaneTabIndex = 1;
        service.SaveSettings(settings);

        var initial = Restore(service);
        SettleColumns(() => initial.SelectedRightPaneTab is { IsItemsLoaded: true } tab &&
            tab.ViewModel.Items.Any(item => item.FullPath == rightFile), "The selected right folder loads in the original session.");
        initial.ToggleSplitPaneCommand.Execute(null);
        initial.SaveTabSession(settings);
        service.SaveSettings(settings);

        var reopened = Restore(new WindowSettingsService(settingsPath));
        Assert(!reopened.IsSplitPaneEnabled && reopened.SelectedRightPaneTab is { CurrentPath: var path } &&
            path == rightFolder, "Single-pane startup preserves the selected right tab.");
        var right = reopened.SelectedRightPaneTab!;
        SettleColumns(() => reopened.SelectedTab is { IsItemsLoaded: true } tab &&
            tab.ViewModel.Items.Any(item => item.FullPath == leftFile), "Single-pane startup loads the left folder.");
        Assert(!right.IsItemsLoaded && right.ViewModel.Items.Count == 0, "The hidden right folder stays unloaded during startup.");

        reopened.ToggleSplitPaneCommand.Execute(null);
        Assert(reopened.IsSplitPaneEnabled && ReferenceEquals(reopened.SelectedRightPaneTab, right),
            "Returning to split mode keeps the restored right tab selected.");
        SettleColumns(() => right.IsItemsLoaded && right.ViewModel.Items.Any(item => item.FullPath == rightFile),
            "Returning to split mode loads the selected right folder without reselecting its tab.");
        Assert(reopened.SelectedLeftPaneTab?.ViewModel.Items.Any(item => item.FullPath == leftFile) == true &&
            !reopened.RightPaneTabs[0].IsItemsLoaded, "Reopening split preserves the left list and leaves the unselected right tab unloaded.");

        ExplorerPageViewModel Restore(WindowSettingsService session)
        {
            var owner = new ExplorerPageViewModel(new FileSystemService((_, _) => { }), windowSettingsService: session);
            foreach (var tabs in new[] { owner.Tabs, owner.LeftPaneTabs, owner.RightPaneTabs })
                tabs.CollectionChanged += TrackModels;
            Await(owner.OnNavigatedToAsync());
            foreach (var tabs in new[] { owner.Tabs, owner.LeftPaneTabs, owner.RightPaneTabs })
                tabs.CollectionChanged -= TrackModels;
            return owner;
        }

        void TrackModels(object? sender, NotifyCollectionChangedEventArgs e)
        {
            if (e.NewItems == null) return;
            foreach (ExplorerTab tab in e.NewItems)
            {
                Models.Add(tab.ViewModel);
                tab.ViewModel.TagDatabase = new TagDatabaseService(Path.Combine(root, "split-tags.sqlite"), 1);
            }
        }
    }

    private static void CheckRestoredStartup(Application app, WindowSettingsService service, string root)
    {
        const BindingFlags hidden = BindingFlags.Instance | BindingFlags.NonPublic;
        app.Resources.MergedDictionaries.Add((ResourceDictionary)XamlReader.Parse(
            "<ui:ThemesDictionary xmlns:ui=\"clr-namespace:Wpf.Ui.Markup;assembly=Wpf.Ui\" Theme=\"Light\" />"));
        app.Resources.MergedDictionaries.Add((ResourceDictionary)XamlReader.Parse(
            "<ui:ControlsDictionary xmlns:ui=\"clr-namespace:Wpf.Ui.Markup;assembly=Wpf.Ui\" />"));
        ConfigurePageResources(app);
        var watcher = typeof(ExplorerViewModel).GetField("_fileSystemWatcher", hidden)!;
        bool IsWatching(ExplorerTab tab) =>
            watcher.GetValue(tab.ViewModel) is FileSystemWatcher { EnableRaisingEvents: true };
        var prefetchType = typeof(FileSystemService).Assembly.GetType("FastExplorer.Services.StartupDirectoryPrefetch")!;
        var prefetch = prefetchType.GetProperty("Shared", BindingFlags.Static | BindingFlags.NonPublic)!.GetValue(null)!;
        foreach (var (count, split, prefetchReady, prefetchAfterSelection) in new[]
        {
            (10, false, true, false), (10, true, true, false), (3000, false, true, false), (3000, true, true, false),
            (3000, true, false, false), (10, true, false, true)
        })
        {
            string left = Path.Combine(root, "restore-left-" + count), right = Path.Combine(root, "restore-right-" + count), dormant = Path.Combine(root, "restore-hidden");
            foreach (string path in new[] { left, right, dormant }) Directory.CreateDirectory(path);
            foreach (string path in new[] { left, right })
                for (int i = 0; i < count; i++) File.WriteAllText(Path.Combine(path, $"file-{i:0000}.txt"), "data");
            var settings = service.GetSettings();
            settings.IsSplitPaneEnabled = split; settings.TabDisplayMode = TabDisplayMode.Side;
            settings.BackgroundTabRefreshMode = BackgroundTabRefreshMode.WhenManyTabs;
            settings.BackgroundTabRefreshThreshold = 5;
            settings.TabPaths = [dormant, left]; settings.SelectedTabIndex = 1;
            settings.LeftPaneTabPaths = split ? [dormant, left] : []; settings.SelectedLeftPaneTabIndex = 1;
            settings.RightPaneTabPaths = split ? [right] : []; settings.SelectedRightPaneTabIndex = 0;
            void PreparePrefetch()
            {
                prefetchType.GetMethod("Prepare", hidden)!.Invoke(prefetch, [settings, null, false]);
                var pending = (System.Collections.IDictionary)prefetchType.GetField("_pending", hidden)!.GetValue(prefetch)!;
                Task.WhenAll(pending.Values.Cast<Task>()).GetAwaiter().GetResult();
            }
            if (prefetchReady) PreparePrefetch();
            bool manyTabs = !prefetchReady && !prefetchAfterSelection;
            if (manyTabs)
            {
                // 先読みを使えない場合も、保存済みタブの復元と通常の列挙で表示する。
                settings.LeftPaneTabPaths.AddRange(Enumerable.Repeat(dormant, 100));
            }
            var watch = Stopwatch.StartNew();
            var owner = new ExplorerPageViewModel(new FileSystemService((_, _) => { }), windowSettingsService: service);
            void Isolate(object? sender, NotifyCollectionChangedEventArgs e)
            {
                if (e.NewItems == null) return;
                foreach (ExplorerTab tab in e.NewItems)
                {
                    Models.Add(tab.ViewModel);
                    typeof(ExplorerViewModel).GetProperty("TagDatabase", hidden)!.SetValue(tab.ViewModel,
                        Activator.CreateInstance(typeof(TagDatabaseService), hidden, null, [Path.Combine(root, "unused-tag-db.sqlite"), 1], null));
                }
            }
            owner.Tabs.CollectionChanged += Isolate; owner.LeftPaneTabs.CollectionChanged += Isolate; owner.RightPaneTabs.CollectionChanged += Isolate;
            var page = new FastExplorer.Views.Pages.ExplorerPage(owner);
            SetField(page, "_cachedWindowSettingsService", service);
            long firstLeft = -1, firstRight = -1, shown;
            page.LayoutUpdated += (_, _) => {
                foreach (var grid in Descendants<DataGrid>(page).Where(grid => grid.IsVisible))
                {
                    if (grid.ItemContainerGenerator.ContainerFromIndex(0) is not DataGridRow { Item: FileSystemItem item }) continue;
                    if (item.FullPath.StartsWith(left, StringComparison.OrdinalIgnoreCase) && firstLeft < 0) firstLeft = watch.ElapsedMilliseconds;
                    if (item.FullPath.StartsWith(right, StringComparison.OrdinalIgnoreCase) && firstRight < 0) firstRight = watch.ElapsedMilliseconds;
                }
            };
            var window = new Window { Content = page, Width = 1200, Height = 600, Left = -10000, Top = -10000, ShowActivated = false, ShowInTaskbar = false };
            try
            {
                var initialization = owner.OnNavigatedToAsync();
                var initialTabs = split ? new[] { owner.SelectedLeftPaneTab, owner.SelectedRightPaneTab } : new[] { owner.SelectedTab };
                Assert(owner.Tabs.Concat(owner.LeftPaneTabs).Concat(owner.RightPaneTabs).All(tab => !IsWatching(tab)),
                    "Restoring saved paths must not open folder watchers before the first layout.");
                if (prefetchReady)
                    Assert(initialization.IsCompleted && initialTabs.All(tab => tab is { IsItemsLoaded: true } && tab.ViewModel.Items.Count == count),
                        "Ready restored tabs must contain their complete lists before the first window layout.");
                DispatcherOperation<bool>? loadedWithPrefetch = null;
                if (prefetchAfterSelection)
                {
                    Assert(initialTabs.All(tab => tab is { IsItemsLoaded: false }), "The selected lists must still be empty before prefetch completes.");
                    PreparePrefetch();
                    loadedWithPrefetch = page.Dispatcher.InvokeAsync(() => initialTabs.All(tab => tab is { IsItemsLoaded: true } &&
                        tab.ViewModel.Items.Count == count && !IsWatching(tab)), DispatcherPriority.Loaded);
                }
                window.Show(); shown = watch.ElapsedMilliseconds;
                StartupPumpUntil(() => initialization.IsCompleted && firstLeft >= 0 && (!split || firstRight >= 0) &&
                    (loadedWithPrefetch == null || loadedWithPrefetch.Task.IsCompleted));
                initialization.GetAwaiter().GetResult();
                var visible = split ? new[] { owner.SelectedLeftPaneTab!, owner.SelectedRightPaneTab! } : new[] { owner.SelectedTab! };
                StartupPumpUntil(() => visible.All(tab => tab.IsItemsLoaded && tab.ViewModel.Items.Count == count));
                Assert(visible[0].CurrentPath == left && (!split || visible[1].CurrentPath == right), "Restoration must keep selected paths in both panes.");
                Assert(visible.All(tab => tab.ViewModel.Items.Count == count), "Restoration must publish every selected folder item.");
                if (loadedWithPrefetch != null)
                    Assert(loadedWithPrefetch.Task.GetAwaiter().GetResult(), "Prefetch completed after selection must publish both lists before the normal navigation or watcher setup.");
                Assert(visible.All(tab => tab.ViewModel.Items.Select(item => item.Name)
                    .SequenceEqual(Enumerable.Range(0, count).Select(i => $"file-{i:0000}.txt"))), "Restoration must publish files in name order.");
                var hiddenTabs = owner.Tabs.Concat(owner.LeftPaneTabs).Concat(owner.RightPaneTabs)
                    .Where(tab => tab.CurrentPath == dormant).ToArray();
                Assert(hiddenTabs.Length == (manyTabs ? 101 : 1) &&
                    hiddenTabs.All(tab => !tab.IsItemsLoaded && tab.ViewModel.Items.Count == 0 && !IsWatching(tab)),
                    "Never-opened tabs must have no folder listing or watcher even after both panes are ready.");
                Assert(Descendants<DataGrid>(page).All(grid => grid.DataContext is not ExplorerTab tab || !hiddenTabs.Contains(tab)),
                    "The page must not construct grids for never-opened tabs.");
                var canRefresh = typeof(ExplorerViewModel).GetProperty("IsAutomaticRefreshEnabled", hidden)!;
                Assert(hiddenTabs.All(tab => (bool)canRefresh.GetValue(tab.ViewModel)! != manyTabs),
                    "Restored hidden tabs must use the refresh policy for the final tab count.");
                Assert(Descendants<DataGridRow>(page).Count() < 200, "Restored pages must realize only visible rows.");
                Assert(!Descendants<ScrollViewer>(page).Any(viewer => viewer.Name.EndsWith("HomePageScrollViewer", StringComparison.Ordinal)),
                    "Restoring folder tabs must leave the unused Home views unconstructed.");
                var metadata = Task.WhenAll(visible.Select(tab => (Task)typeof(ExplorerViewModel).GetProperty("PendingInitialTags", hidden)!.GetValue(tab.ViewModel)!));
                StartupPumpUntil(() => metadata.IsCompleted); metadata.GetAwaiter().GetResult();
                StartupPumpUntil(() => visible.All(IsWatching));
                var scenario = prefetchReady ? "prefetched" : prefetchAfterSelection ? "prefetched after selection" : "no prefetch, 103 tabs";
                Console.WriteLine($"RESTORED {(split ? "Split" : "Single")} {count} ({scenario}): page-to-left {firstLeft} ms; page-to-right {firstRight} ms; Show returned {shown} ms; left after Show {Math.Max(0, firstLeft - shown)} ms; total {watch.ElapsedMilliseconds} ms.");
                if (manyTabs)
                {
                    File.WriteAllText(Path.Combine(dormant, "first-open.txt"), "data");
                    var firstOpened = hiddenTabs[0];
                    owner.SelectedLeftPaneTab = firstOpened;
                    StartupPumpUntil(() => firstOpened.IsItemsLoaded && IsWatching(firstOpened));
                    Assert(firstOpened.ViewModel.Items.Single().Name == "first-open.txt" && hiddenTabs.Skip(1).All(tab => !IsWatching(tab)),
                        "Only the newly selected tab should load and watch its folder.");
                }
            }
            finally { window.Close(); prefetchType.GetMethod("Clear", hidden)!.Invoke(prefetch, null); }
        }
    }
}

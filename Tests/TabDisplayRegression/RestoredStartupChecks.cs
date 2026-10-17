using System.Collections.Specialized;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Markup;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;

internal static partial class Program
{
    private static void CheckRestoredStartup(Application app, WindowSettingsService service, string root)
    {
        const BindingFlags hidden = BindingFlags.Instance | BindingFlags.NonPublic;
        app.Resources.MergedDictionaries.Add((ResourceDictionary)XamlReader.Parse(
            "<ui:ThemesDictionary xmlns:ui=\"clr-namespace:Wpf.Ui.Markup;assembly=Wpf.Ui\" Theme=\"Light\" />"));
        app.Resources.MergedDictionaries.Add((ResourceDictionary)XamlReader.Parse(
            "<ui:ControlsDictionary xmlns:ui=\"clr-namespace:Wpf.Ui.Markup;assembly=Wpf.Ui\" />"));
        ConfigurePageResources(app);
        var prefetchType = typeof(FileSystemService).Assembly.GetType("FastExplorer.Services.StartupDirectoryPrefetch")!;
        var prefetch = prefetchType.GetProperty("Shared", BindingFlags.Static | BindingFlags.NonPublic)!.GetValue(null)!;
        foreach (int count in new[] { 10, 3000 })
        foreach (bool split in new[] { false, true })
        {
            string left = Path.Combine(root, "restore-left-" + count), right = Path.Combine(root, "restore-right-" + count), dormant = Path.Combine(root, "restore-hidden");
            foreach (string path in new[] { left, right, dormant }) Directory.CreateDirectory(path);
            foreach (string path in new[] { left, right })
                for (int i = 0; i < count; i++) File.WriteAllText(Path.Combine(path, $"file-{i:0000}.txt"), "data");
            var settings = service.GetSettings();
            settings.IsSplitPaneEnabled = split; settings.TabDisplayMode = TabDisplayMode.Side;
            settings.TabPaths = [dormant, left]; settings.SelectedTabIndex = 1;
            settings.LeftPaneTabPaths = split ? [dormant, left] : []; settings.SelectedLeftPaneTabIndex = 1;
            settings.RightPaneTabPaths = split ? [right] : []; settings.SelectedRightPaneTabIndex = 0;
            prefetchType.GetMethod("Prepare", hidden)!.Invoke(prefetch, [settings, null, false]);
            // 実際の起動と同じくページ作成前に開始し、この比較では準備済みの条件を固定する。
            var pending = (System.Collections.IDictionary)prefetchType.GetField("_pending", hidden)!.GetValue(prefetch)!;
            Task.WhenAll(pending.Values.Cast<Task>()).GetAwaiter().GetResult();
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
                Assert(initialization.IsCompleted && initialTabs.All(tab => tab is { IsItemsLoaded: true } && tab.ViewModel.Items.Count == count),
                    "Ready restored tabs must contain their complete lists before the first window layout.");
                window.Show(); shown = watch.ElapsedMilliseconds;
                StartupPumpUntil(() => initialization.IsCompleted && firstLeft >= 0 && (!split || firstRight >= 0));
                initialization.GetAwaiter().GetResult();
                var visible = split ? new[] { owner.SelectedLeftPaneTab!, owner.SelectedRightPaneTab! } : new[] { owner.SelectedTab! };
                StartupPumpUntil(() => visible.All(tab => tab.IsItemsLoaded && tab.ViewModel.Items.Count == count));
                Assert(visible[0].CurrentPath == left && (!split || visible[1].CurrentPath == right), "Restoration must keep selected paths in both panes.");
                Assert(visible.All(tab => tab.ViewModel.Items.Count == count), "Restoration must publish every selected folder item.");
                Assert(owner.Tabs.Concat(owner.LeftPaneTabs).Concat(owner.RightPaneTabs).Where(tab => tab.CurrentPath == dormant).All(tab => !tab.IsItemsLoaded && tab.ViewModel.Items.Count == 0), "Restoration must leave the hidden tab unloaded.");
                Assert(Descendants<DataGridRow>(page).Count() < 200, "Restored pages must realize only visible rows.");
                var metadata = Task.WhenAll(visible.Select(tab => (Task)typeof(ExplorerViewModel).GetProperty("PendingInitialTags", hidden)!.GetValue(tab.ViewModel)!));
                StartupPumpUntil(() => metadata.IsCompleted); metadata.GetAwaiter().GetResult();
                Console.WriteLine($"RESTORED {(split ? "Split" : "Single")} {count}: page-to-left {firstLeft} ms; page-to-right {firstRight} ms; Show returned {shown} ms; left after Show {Math.Max(0, firstLeft - shown)} ms; total {watch.ElapsedMilliseconds} ms.");
            }
            finally { window.Close(); prefetchType.GetMethod("Clear", hidden)!.Invoke(prefetch, null); }
        }
    }
}

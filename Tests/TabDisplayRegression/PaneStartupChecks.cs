using System.Collections.Specialized;
using System.Diagnostics;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Markup;
using System.Windows.Threading;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;

internal static partial class Program
{
    private sealed class PaneStartupModel(WindowSettingsService settings)
        : ExplorerViewModel(new FileSystemService((_, _) => { }), windowSettingsService: settings)
    {
        public int MetadataLoads;
        protected override Task LoadTagsForItemsAsync(List<FileSystemItem> items, CancellationToken ct)
        {
            Interlocked.Increment(ref MetadataLoads);
            return Task.CompletedTask;
        }
    }

    private static void StartupPumpUntil(Func<bool> completed)
    {
        var limit = Stopwatch.StartNew();
        while (!completed())
        {
            if (limit.Elapsed.TotalSeconds > 90) throw new TimeoutException("Actual page startup did not finish.");
            var frame = new DispatcherFrame();
            Dispatcher.CurrentDispatcher.BeginInvoke(DispatcherPriority.Background, new Action(() => frame.Continue = false));
            Dispatcher.PushFrame(frame); Thread.Sleep(1);
        }
    }

    private static void CheckActualPaneStartup(Application app, WindowSettingsService service, string root, int[] counts)
    {
        app.Resources.MergedDictionaries.Add((ResourceDictionary)XamlReader.Parse(
            "<ui:ThemesDictionary xmlns:ui=\"clr-namespace:Wpf.Ui.Markup;assembly=Wpf.Ui\" Theme=\"Light\" />"));
        app.Resources.MergedDictionaries.Add((ResourceDictionary)XamlReader.Parse(
            "<ui:ControlsDictionary xmlns:ui=\"clr-namespace:Wpf.Ui.Markup;assembly=Wpf.Ui\" />"));
        ConfigurePageResources(app);
        foreach (int count in counts)
            CheckActualPaneStartupCount(app, service, root, count);
    }

    private static void CheckActualPaneStartupCount(Application app, WindowSettingsService service, string root, int count)
    {
        string leftPath = Path.Combine(root, "left-" + count), rightPath = Path.Combine(root, "right-" + count);
        Directory.CreateDirectory(leftPath); Directory.CreateDirectory(rightPath);
        for (int i = 0; i < count; i++)
        {
            File.WriteAllText(Path.Combine(leftPath, $"left-{i:00000}.txt"), "data");
            File.WriteAllText(Path.Combine(rightPath, $"right-{i:00000}.txt"), "data");
        }

        foreach (bool split in new[] { false, true })
        {
            var pageModel = new ExplorerPageViewModel(new FileSystemService((_, _) => { }), windowSettingsService: service)
                { IsSplitPaneEnabled = split, TabDisplayMode = TabDisplayMode.Side };
            var leftModel = new PaneStartupModel(service) { IsHomePage = false, CurrentPath = leftPath };
            var rightModel = new PaneStartupModel(service) { IsHomePage = false, CurrentPath = rightPath };
            Models.Add(leftModel); Models.Add(rightModel);
            var left = new ExplorerTab { Title = "left", CurrentPath = leftPath, ViewModel = leftModel, IsItemsLoaded = true };
            var right = new ExplorerTab { Title = "right", CurrentPath = rightPath, ViewModel = rightModel, IsItemsLoaded = true };
            if (split) { pageModel.LeftPaneTabs.Add(left); pageModel.RightPaneTabs.Add(right); pageModel.SelectedLeftPaneTab = left; pageModel.SelectedRightPaneTab = right; pageModel.ActivePane = 0; }
            else { pageModel.Tabs.Add(left); pageModel.SelectedTab = left; }

            var preparation = Stopwatch.StartNew();
            var prefetchType = typeof(FileSystemService).Assembly.GetType("FastExplorer.Services.StartupDirectoryPrefetch")!;
            var prefetchFlags = System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic;
            var prefetch = prefetchType.GetProperty("Shared", System.Reflection.BindingFlags.Static | System.Reflection.BindingFlags.NonPublic)!.GetValue(null)!;
            prefetchType.GetMethod("Prepare", prefetchFlags)!.Invoke(prefetch, [new WindowSettings {
                IsSplitPaneEnabled = split, TabPaths = [leftPath], LeftPaneTabPaths = [leftPath], RightPaneTabPaths = [rightPath]
            }, null, false]);
            var page = new FastExplorer.Views.Pages.ExplorerPage(pageModel);
            SetField(page, "_cachedWindowSettingsService", service);
            var window = new Window { Content = page, Width = 1200, Height = 600, Left = -10000, Top = -10000, ShowActivated = false, ShowInTaskbar = false };
            try
            {
                window.Show(); Pump();
                foreach (var strip in Descendants<FastExplorer.Controls.SideTabStrip>(page)) strip.SettingsService = service;
                var grids = Descendants<DataGrid>(page).Where(g => g.IsVisible).ToArray();
                Assert(grids.Length == (split ? 2 : 1), "Actual page must show its selected detail grids.");
                int inputs = 0, resets = 0; long firstLeft = -1, firstRight = -1, maxInputGap = 0, previousInput = 0;
                FileSystemItem? selectedLeft = null, selectedRight = null;
                var watch = Stopwatch.StartNew();
                foreach (var grid in grids)
                {
                    grid.LayoutUpdated += (_, _) => {
                        if (grid.ItemContainerGenerator.ContainerFromIndex(0) is not DataGridRow row) return;
                        if (row.Item is FileSystemItem item && item.FullPath.StartsWith(leftPath, StringComparison.OrdinalIgnoreCase) && firstLeft < 0) { firstLeft = watch.ElapsedMilliseconds; selectedLeft = item; grid.SelectedItem = item; }
                        if (row.Item is FileSystemItem other && other.FullPath.StartsWith(rightPath, StringComparison.OrdinalIgnoreCase) && firstRight < 0) { firstRight = watch.ElapsedMilliseconds; selectedRight = other; grid.SelectedItem = other; }
                    };
                }
                ((INotifyCollectionChanged)leftModel.FilteredItemsView!).CollectionChanged += (_, e) => { if (selectedLeft != null && e.Action == NotifyCollectionChangedAction.Reset) resets++; };
                ((INotifyCollectionChanged)rightModel.FilteredItemsView!).CollectionChanged += (_, e) => { if (selectedRight != null && e.Action == NotifyCollectionChangedAction.Reset) resets++; };
                app.Dispatcher.BeginInvoke(DispatcherPriority.Input, new Action(() => ++inputs));
                var timer = new DispatcherTimer(DispatcherPriority.Input) { Interval = TimeSpan.FromMilliseconds(5) };
                timer.Tick += (_, _) => { long now = watch.ElapsedMilliseconds; maxInputGap = Math.Max(maxInputGap, now - previousInput); previousInput = now; ++inputs; }; timer.Start();
                var navigation = Task.WhenAll(split
                    ? new[] { leftModel.NavigateToDirectoryAsync(leftPath), rightModel.NavigateToDirectoryAsync(rightPath) }
                    : new[] { leftModel.NavigateToDirectoryAsync(leftPath) });
                try { StartupPumpUntil(() => navigation.IsCompleted); navigation.GetAwaiter().GetResult(); page.UpdateLayout(); }
                finally { timer.Stop(); }
                var tagProperty = typeof(ExplorerViewModel).GetProperty("PendingInitialTags", System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic)!;
                var tags = Task.WhenAll((Task)tagProperty.GetValue(leftModel)!, (Task)tagProperty.GetValue(rightModel)!);
                StartupPumpUntil(() => tags.IsCompleted); tags.GetAwaiter().GetResult();
                Assert(leftModel.Items.Count == count && (!split || rightModel.Items.Count == count), "Each visible pane must load all of its own files.");
                Assert(!(bool)prefetchType.GetMethod("TryTake", prefetchFlags)!.Invoke(prefetch, new object?[] { leftPath, null })! &&
                    (!split || !(bool)prefetchType.GetMethod("TryTake", prefetchFlags)!.Invoke(prefetch, new object?[] { rightPath, null })!), "Both actual panes must consume their startup prefetch.");
                Assert(leftModel.MetadataLoads == 1 && (!split || rightModel.MetadataLoads == 1), "Each pane must load metadata once.");
                Assert(inputs > 0 && firstLeft >= 0 && (!split || firstRight >= 0), "Both actual panes must display rows while input continues.");
                Assert(resets == 0 && selectedLeft != null && grids.Any(g => ReferenceEquals(g.SelectedItem, selectedLeft)) && (!split || selectedRight != null && grids.Any(g => ReferenceEquals(g.SelectedItem, selectedRight))), "Initial selection must survive the remaining append.");
                int realized = grids.Sum(g => Descendants<DataGridRow>(g).Count());
                Assert(realized < 200, "Actual page must realize only visible rows in both panes.");
                Console.WriteLine($"ACTUAL {(split ? "Split" : "Single")} {count} per pane: setup {preparation.ElapsedMilliseconds - watch.ElapsedMilliseconds} ms; complete {watch.ElapsedMilliseconds} ms; first left {firstLeft} ms; first right {firstRight} ms; input ticks {inputs}; maximum input gap {maxInputGap} ms; realized rows {realized}.");
            }
            finally { window.Close(); prefetchType.GetMethod("Clear", prefetchFlags)!.Invoke(prefetch, null); }
        }
    }
}

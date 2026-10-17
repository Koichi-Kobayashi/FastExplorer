using System.Collections;
using System.IO;
using System.Reflection;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;

internal static partial class Program
{
    private static readonly Type PrefetchType = typeof(FileSystemService).Assembly.GetType("FastExplorer.Services.StartupDirectoryPrefetch")!;
    private static object NewPrefetch() => Activator.CreateInstance(PrefetchType, true)!;
    private static object? PrefetchCall(object prefetch, string method, params object?[] args)
        => PrefetchType.GetMethod(method, Private)!.Invoke(prefetch, args);
    private static Task? Take(object prefetch, string path)
    {
        object?[] args = [path, null];
        return (bool)PrefetchType.GetMethod("TryTake", Private)!.Invoke(prefetch, args)! ? (Task)args[1]! : null;
    }
    private static IReadOnlyList<FileSystemItem>? ReadSnapshot(Task task)
    {
        Run(task);
        object? snapshot = task.GetType().GetProperty("Result")!.GetValue(task);
        return snapshot == null ? null : (IReadOnlyList<FileSystemItem>?)snapshot.GetType().GetMethod("TakeItemsIfUnchanged", Private)!.Invoke(snapshot, null);
    }
    private static void WaitForPrefetch(object prefetch)
    {
        var pending = (IDictionary)PrefetchType.GetField("_pending", Private)!.GetValue(prefetch)!;
        foreach (Task task in pending.Values) Run(task);
    }

    private static void CheckPrefetch(Action<string, Action> audit, WindowSettingsService settings)
    {
        string left = Path.Combine(Root, "prefetch-left"), right = Path.Combine(Root, "prefetch-right"), hidden = Path.Combine(Root, "prefetch-hidden");
        foreach (var path in new[] { left, right, hidden }) { Directory.CreateDirectory(path); File.WriteAllText(Path.Combine(path, "one.txt"), "one"); }
        var prefetch = NewPrefetch();
        var config = new WindowSettings { TabPaths = [hidden, left], SelectedTabIndex = 1 };
        try
        {
            audit("startup prefetch reads selected tab only and hands it off once", () => {
                PrefetchCall(prefetch, "Prepare", config, null, false);
                WaitForPrefetch(prefetch);
                Assert(Take(prefetch, hidden) == null, "Hidden tabs must not be enumerated at startup.");
                var load = Take(prefetch, left + Path.DirectorySeparatorChar);
                Assert(load != null && load.IsCompleted && ReadSnapshot(load)?.Single().Name == "one.txt", "Startup enumeration must finish independently of UI creation and normalize trailing separators.");
                Assert(Take(prefetch, left) == null, "A subsequent refresh must read the filesystem again.");
            });
            audit("split startup prefetches both visible panes and deduplicates paths", () => {
                config.IsSplitPaneEnabled = true; config.LeftPaneTabPaths = [hidden, left]; config.SelectedLeftPaneTabIndex = 1;
                config.RightPaneTabPaths = [right, hidden]; config.SelectedRightPaneTabIndex = 0;
                PrefetchCall(prefetch, "Prepare", config, null, false);
                Assert(ReadSnapshot(Take(prefetch, left)!)?.Count == 1 && ReadSnapshot(Take(prefetch, right)!)?.Count == 1 && Take(prefetch, hidden) == null, "Only the two visible panes may be prefetched.");
                config.RightPaneTabPaths = [left];
                PrefetchCall(prefetch, "Prepare", config, null, false);
                Assert(ReadSnapshot(Take(prefetch, left)!)?.Count == 1 && Take(prefetch, left) == null, "Identical pane paths must share only the initial read, not mutable displayed objects.");
            });
            audit("startup argument overrides restoration and single-tab home does not prefetch", () => {
                PrefetchCall(prefetch, "Prepare", config, right, true);
                Assert(ReadSnapshot(Take(prefetch, right)!)?.Count == 1 && Take(prefetch, left) == null, "An explicit startup folder must take precedence.");
                PrefetchCall(prefetch, "Prepare", config, null, true);
                Assert(Take(prefetch, left) == null && Take(prefetch, right) == null, "A new single-tab Home window must not read restored folders.");
                foreach (string special in new[] { "shell:NetworkPlacesFolder", "tag:home", @"\\server\share", "relative" })
                {
                    PrefetchCall(prefetch, "Prepare", config, special, false);
                    Assert(Take(prefetch, special) == null, "Network, shell, tag and relative paths must use their ordinary loading route.");
                }
            });
            audit("changed prefetched folder is read again before display", () => {
                PrefetchCall(prefetch, "Prepare", config, left, false); WaitForPrefetch(prefetch);
                var load = Take(prefetch, left)!; Run(load);
                object snapshot = load.GetType().GetProperty("Result")!.GetValue(load)!;
                File.AppendAllText(Path.Combine(left, "one.txt"), "changed");
                var changed = snapshot.GetType().GetField("_changed", Private)!;
                var until = System.Diagnostics.Stopwatch.StartNew();
                while ((int)changed.GetValue(snapshot)! == 0 && until.Elapsed.TotalSeconds < 5) Thread.Sleep(10);
                Assert(ReadSnapshot(load) == null, "Changes between prefetch and display must invalidate the snapshot, including file size changes.");
            });
            audit("failed prefetch falls back and clear discards unused results", () => {
                string missing = Path.Combine(Root, "does-not-exist");
                PrefetchCall(prefetch, "Prepare", config, missing, false);
                Assert(ReadSnapshot(Take(prefetch, missing)!) == null, "A failed prefetch must allow normal validation and error handling.");
                PrefetchCall(prefetch, "Prepare", config, left, false); WaitForPrefetch(prefetch);
                PrefetchCall(prefetch, "Clear");
                Assert(Take(prefetch, left) == null, "Unused startup results and watchers must be released.");
            });
            audit("navigation consumes a prepared list and publishes tags afterward", () => {
                var shared = PrefetchType.GetProperty("Shared", BindingFlags.Static | BindingFlags.NonPublic)!.GetValue(null)!;
                var vm = new ProbeModel(settings, System.Windows.Threading.Dispatcher.CurrentDispatcher);
                try
                {
                    PrefetchCall(shared, "Prepare", config, right, false); WaitForPrefetch(shared);
                    Run(vm.NavigateToDirectoryAsync(right));
                    Run(InitialTags(vm));
                    Assert(vm.Items.Count == 1 && vm.Items[0].TagsText == "Home" && Take(shared, right) == null, "The real navigation must consume the prepared folder and eventually populate its tags.");
                }
                finally { PrefetchCall(shared, "Clear"); typeof(ExplorerViewModel).GetMethod("CleanupTabResources", Private)!.Invoke(vm, null); }
            });
        }
        finally { PrefetchCall(prefetch, "Clear"); }
    }
}

using System.Collections;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Windows.Threading;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;

internal static partial class Program
{
    private static bool DisplayReady(ExplorerViewModel model, string path)
        => (bool)typeof(ExplorerViewModel).GetMethod("TryDisplayStartupItems", Private)!.Invoke(model, [path])!;
    private static void CheckReadyStartup(Action<string, Action> audit, WindowSettingsService settings)
    {
        var shared = PrefetchType.GetProperty("Shared", BindingFlags.Static | BindingFlags.NonPublic)!.GetValue(null)!;
        string path = Path.Combine(Root, "ready-startup"); Directory.CreateDirectory(path);
        File.WriteAllText(Path.Combine(path, "ready.txt"), "data");
        var config = new WindowSettings { TabPaths = [path] };
        ProbeModel Model() => new(settings, Dispatcher.CurrentDispatcher) { CurrentPath = path, IsHomePage = false };
        void Prepare() { PrefetchCall(shared, "Prepare", config, null, false); WaitForPrefetch(shared); }
        void Cleanup(ExplorerViewModel model) => typeof(ExplorerViewModel).GetMethod("CleanupTabResources", Private)!.Invoke(model, null);
        try
        {
            audit("ready startup publishes before layout without waiting for tags", () => {
                var vm = Model();
                try
                {
                    Prepare();
                    Assert(DisplayReady(vm, path) && vm.Items.Single().Name == "ready.txt", "Ready startup data must be published synchronously before the first layout.");
                    Assert(vm.LoadCount == 0 && !vm.IsLoading && vm.NavigateToPathCommand.CanExecute(path), "Initial tags must not delay layout or disable navigation.");
                    var row = vm.Items.Single(); vm.SelectedItem = row; vm.SelectedItems.Add(row);
                    Run(InitialTags(vm));
                    Assert(row.TagsText == "Home" && vm.SelectedItem == row && vm.Items.Single() == row, "Deferred startup tags must preserve the displayed row and selection.");
                    Assert(!DisplayReady(vm, path) && Take(shared, path) == null, "Startup publication must be used once and never replace a populated list.");
                }
                finally { Cleanup(vm); }
            });
            audit("hidden tabs and window movement keep the ready result for later", () => {
                var vm = Model();
                var gate = typeof(FileSystemService).Assembly.GetType("FastExplorer.Services.UiInteractionGate")!;
                try
                {
                    Prepare();
                    typeof(ExplorerViewModel).GetMethod("SetTabVisible", Private)!.Invoke(vm, [false]);
                    Assert(!DisplayReady(vm, path) && vm.Items.Count == 0, "Hidden tabs must remain unloaded even if data is ready.");
                    typeof(ExplorerViewModel).GetMethod("SetTabVisible", Private)!.Invoke(vm, [true]);
                    gate.GetMethod("SetActive", BindingFlags.Static | BindingFlags.NonPublic)!.Invoke(null, [true]);
                    Assert(!DisplayReady(vm, path) && vm.Items.Count == 0, "Window movement must still defer startup row publication.");
                    gate.GetMethod("SetActive", BindingFlags.Static | BindingFlags.NonPublic)!.Invoke(null, [false]);
                    Assert(DisplayReady(vm, path), "A skipped fast publication must leave the result available for the selected tab.");
                    Run(InitialTags(vm));
                }
                finally { gate.GetMethod("SetActive", BindingFlags.Static | BindingFlags.NonPublic)!.Invoke(null, [false]); Cleanup(vm); }
            });
            audit("custom view settings use the ordinary navigation route", () => {
                foreach (string variation in new[] { "search", "group", "view", "sort" })
                {
                    var vm = Model();
                    try
                    {
                        Prepare();
                        if (variation == "search") vm.SearchText = "ready";
                        if (variation == "group") vm.SetGroupBy("Name");
                        if (variation == "view") vm.ViewMode = ViewMode.List;
                        if (variation == "sort") typeof(ExplorerViewModel).GetField("_sortAscending", Private)!.SetValue(vm, false);
                        Assert(!DisplayReady(vm, path) && vm.Items.Count == 0, "A customized " + variation + " must retain its normal sorting/filtering/loading path.");
                        Assert(ReadSnapshot(Take(shared, path)!)?.Count == 1, "Skipping a customized view must not discard the prefetch.");
                    }
                    finally { Cleanup(vm); }
                }
            });
            audit("incomplete and large prefetch never blocks startup publication", () => {
                var vm = Model();
                try
                {
                    Prepare();
                    var pending = (IDictionary)PrefetchType.GetField("_pending", Private)!.GetValue(shared)!;
                    var original = (Task)pending[path]!;
                    var snapshotType = PrefetchType.GetNestedType("Snapshot", BindingFlags.NonPublic)!;
                    var completion = Activator.CreateInstance(typeof(TaskCompletionSource<>).MakeGenericType(snapshotType))!;
                    pending[path] = completion.GetType().GetProperty("Task")!.GetValue(completion)!;
                    try
                    {
                        var timer = Stopwatch.StartNew();
                        Assert(!DisplayReady(vm, path) && timer.ElapsedMilliseconds < 500, "A pending prefetch must return immediately instead of waiting on the UI thread.");
                    }
                    finally { completion.GetType().GetMethod("SetResult")!.Invoke(completion, [null]); pending[path] = original; }
                    var snapshot = original.GetType().GetProperty("Result")!.GetValue(original)!;
                    var items = Enumerable.Range(0, 8193).Select(i => new FileSystemItem { Name = i.ToString(), FullPath = Path.Combine(path, i.ToString()) }).ToArray();
                    snapshotType.GetProperty("Items", Private)!.SetValue(snapshot, items);
                    Assert(!DisplayReady(vm, path) && vm.Items.Count == 0, "More than 8,192 rows must use incremental publication.");
                    Assert(ReadSnapshot(Take(shared, path)!)?.Count == 8193, "The normal loader must still receive the large prepared list.");
                }
                finally { Cleanup(vm); }
            });
            audit("renamed or deleted startup folder invalidates ready publication", () => {
                foreach (bool rename in new[] { true, false })
                {
                    string changing = Path.Combine(Root, rename ? "ready-renamed" : "ready-deleted"); Directory.CreateDirectory(changing);
                    var vm = new ProbeModel(settings, Dispatcher.CurrentDispatcher) { CurrentPath = changing, IsHomePage = false };
                    try
                    {
                        PrefetchCall(shared, "Prepare", config, changing, false); WaitForPrefetch(shared);
                        var pending = (IDictionary)PrefetchType.GetField("_pending", Private)!.GetValue(shared)!;
                        var task = (Task)pending[changing]!; var snapshot = task.GetType().GetProperty("Result")!.GetValue(task)!;
                        if (rename) Directory.Move(changing, changing + "-moved"); else Directory.Delete(changing);
                        var changed = snapshot.GetType().GetField("_changed", Private)!;
                        var limit = Stopwatch.StartNew();
                        while ((int)changed.GetValue(snapshot)! == 0 && limit.Elapsed.TotalSeconds < 5) Thread.Sleep(10);
                        Assert(!DisplayReady(vm, changing) && vm.Items.Count == 0, "The removed startup folder must be revalidated by normal navigation.");
                    }
                    finally { Cleanup(vm); }
                }
            });
            audit("reentrant navigation wins over synchronous startup publication", () => {
                string other = Path.Combine(Root, "ready-newer"); Directory.CreateDirectory(other); File.WriteAllText(Path.Combine(other, "new.txt"), "new");
                var vm = Model(); Task? latest = null;
                try
                {
                    Prepare();
                    vm.Items.CollectionChanged += (_, _) => { latest ??= vm.NavigateToDirectoryAsync(other); };
                    Assert(!DisplayReady(vm, path), "An initial collection observer must be able to supersede startup publication.");
                    Assert(latest != null, "The observer must have started a newer navigation.");
                    Run(latest!); Run(InitialTags(vm));
                    Assert(vm.CurrentPath == other && vm.Items.Single().Name == "new.txt", "Only the newer destination may remain displayed.");
                }
                finally { Cleanup(vm); }
            });
        }
        finally { PrefetchCall(shared, "Clear"); }
    }
}

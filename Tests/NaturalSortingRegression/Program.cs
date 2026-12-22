using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Threading;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;

internal static partial class Program
{
    private const BindingFlags Private = BindingFlags.Instance | BindingFlags.NonPublic;
    private static int checks;
    [DllImport("shlwapi.dll", CharSet = CharSet.Unicode, ExactSpelling = true)]
    private static extern int StrCmpLogicalW(string a, string b);
    private static int Expected(string a, string b) { int n = StrCmpLogicalW(a, b); return n != 0 ? n : string.CompareOrdinal(a, b); }
    private static void Assert(bool ok, string message) { checks++; if (!ok) throw new Exception(message); }
    private static void Wait(Task task)
    {
        var clock = Stopwatch.StartNew();
        while (!task.IsCompleted) { if (clock.Elapsed.TotalSeconds > 60) throw new TimeoutException(); Pump(); }
        task.GetAwaiter().GetResult();
    }
    private static void Pump() { var frame = new DispatcherFrame(); Dispatcher.CurrentDispatcher.BeginInvoke(DispatcherPriority.ContextIdle, new Action(() => frame.Continue = false)); Dispatcher.PushFrame(frame); Thread.Sleep(1); }
    private static void Until(Func<bool> done) { var clock = Stopwatch.StartNew(); while (!done()) { if (clock.Elapsed.TotalSeconds > 20) throw new TimeoutException("Watcher refresh"); Pump(); } }
    [STAThread]
    private static void Main()
    {
        var app = new Application { ShutdownMode = ShutdownMode.OnExplicitShutdown };
        SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
        string root = Path.GetFullPath(Path.Combine("logs", "natural-sort-" + Guid.NewGuid().ToString("N")));
        Directory.CreateDirectory(root);
        CheckDirectoryOrder(root);
        CheckSearch(root);
        CheckFolderSortModes(root);
        CheckRenameSort(root);
        var settings = new WindowSettingsService(Path.Combine(root, "settings.json"), new WindowSettings { IsNetworkPlacesWidgetEnabled = false, IsQuickAccessWidgetEnabled = false, IsRecentFilesWidgetEnabled = false });
        var vm = new ExplorerViewModel(new FileSystemService((_, _) => { }), windowSettingsService: settings);
        var other = new ExplorerViewModel(new FileSystemService((_, _) => { }), windowSettingsService: settings);
        CheckTypedSort(vm, settings, root);
        string[][] cases = [ ["file1", "file2", "file9", "file10", "file11", "file20", "file100"],
            ["file1.txt", "file01.txt", "file001.txt", "file2.txt", "file10.txt"],
            ["file1-2.txt", "file1-10.txt", "file2-1.txt", "file10-1.txt"],
            ["alpha", "beta", "資料2.txt", "資料10.txt", "file２.txt", "file2.txt", "FILE2.txt", "file2.csv", new string('a', 230) + "10.txt", new string('a',230) + "2.txt", "n" + new string('9',100), "n1" + new string('0',100)] ];
        foreach (var names in cases)
        foreach (string method in new[] { "SortItemList", "SortItemListParallel" })
        foreach (bool ascending in new[] { true, false }) {
            typeof(ExplorerViewModel).GetField("_sortAscending", Private)!.SetValue(vm, ascending);
            var rows = names.Reverse().Select(n => new FileSystemItem { Name = n, FullPath = @"Z:\unreachable\" + n }).ToList();
            var expected = names.OrderBy(n => n, Comparer<string>.Create((a,b) => ascending ? Expected(a,b) : Expected(b,a))).ToArray();
            typeof(ExplorerViewModel).GetMethod(method, Private)!.Invoke(vm, [rows]);
            Assert(rows.Select(r => r.Name).SequenceEqual(expected), method + "/" + ascending);
            if (ascending) Console.WriteLine("Windows logical order: " + string.Join(", ", rows.Select(r => r.Name)));
            rows.Reverse(); typeof(ExplorerViewModel).GetMethod(method, Private)!.Invoke(vm, [rows]);
            Assert(rows.Select(r => r.Name).SequenceEqual(expected), "Repeatable ties");
        }
        foreach (var mode in Enum.GetValues<ViewMode>()) {
            vm.ViewMode = mode; vm.Items.Clear();
            foreach (string n in cases[0].Reverse()) vm.Items.Add(new FileSystemItem { Name = n, FullPath = @"C:\fixture\" + n, Size = 1 });
            var folder = new FileSystemItem { Name = "zzFolder10", IsDirectory = true }; vm.Items.Add(folder);
            var selected = vm.Items[2]; vm.SelectedItem = selected;
            var grid = new DataGrid { ItemsSource = vm.FilteredItemsView, CanUserAddRows = false }; grid.SelectedItem = selected;
            foreach (var column in new[] { "Name", "Size", "Name", "LastModified", "Name" })
            foreach (bool ascending in new[] { true, false }) {
                vm.SortByColumn(column); Wait(vm.PendingSort); vm.SortByColumn(ascending ? "Ascending" : "Descending"); Wait(vm.PendingSort);
                Assert(vm.Items[0] == folder, "Folder priority " + mode);
                Assert(vm.Items.Skip(1).Select(r => r.Name).SequenceEqual(ascending ? cases[0] : cases[0].Reverse()), "Natural primary/tie order " + mode);
                Assert(vm.SelectedItem == selected && grid.SelectedItems.Contains(selected), "Selection retained");
                Assert(vm.FilteredItemsView!.SortDescriptions.Count == 0 && (vm.FilteredItemsView as ListCollectionView)?.CustomSort == null, "No competing WPF sorting");
                Assert(other.SortColumn == "Name" && other.SortAscending, "Independent VM");
            }
        }
        var watch = Stopwatch.StartNew();
        var large = Enumerable.Range(1, 100000).Reverse().Select(i => new FileSystemItem { Name = "file" + i }).ToList();
        typeof(ExplorerViewModel).GetField("_sortAscending", Private)!.SetValue(vm, true);
        typeof(ExplorerViewModel).GetMethod("SortItemListParallel", Private)!.Invoke(vm, [large]);
        Assert(large.Select(r => r.Name).SequenceEqual(Enumerable.Range(1,100000).Select(i => "file" + i)), "100k sorting");
        Console.WriteLine("100,000 names: " + watch.ElapsedMilliseconds + " ms");
        vm.Items.Clear();
        foreach (var row in large.Take(10000).Reverse()) vm.Items.Add(row);
        bool dispatched = false;
        Dispatcher.CurrentDispatcher.BeginInvoke(DispatcherPriority.Input, new Action(() => dispatched = true));
        vm.SortByColumn("Ascending"); Wait(vm.PendingSort);
        Assert(dispatched && vm.Items.Select(r => r.Name).SequenceEqual(Enumerable.Range(1,10000).Select(i => "file" + i)),
            "Large public sort publishes natural order while dispatcher remains responsive");
        string fixture = Path.Combine(root, "files"); Directory.CreateDirectory(fixture);
        foreach (var n in cases[0]) File.WriteAllText(Path.Combine(fixture,n), "x");
        Directory.CreateDirectory(Path.Combine(fixture,"folder10")); Directory.CreateDirectory(Path.Combine(fixture,"folder2"));
        var loaded = new FileSystemService((_,_) => {}).GetItems(fixture).Select(r => r.Name).ToArray();
        Assert(loaded.SequenceEqual(new[] { "folder2", "folder10" }.Concat(cases[0])), "Enumeration/startup prefetch order");
        Wait(vm.TryNavigateToPathAsync(fixture));
        File.WriteAllText(Path.Combine(fixture,"file3"), "x"); Until(() => vm.Items.Any(r => r.Name == "file3"));
        Assert(vm.Items.Select(r => r.Name).SequenceEqual(new[] { "folder2", "folder10", "file1", "file2", "file3", "file9", "file10", "file11", "file20", "file100" }), "Watcher add order");
        File.Move(Path.Combine(fixture,"file3"), Path.Combine(fixture,"file12")); Until(() => vm.Items.Any(r => r.Name == "file12") && vm.Items.All(r => r.Name != "file3"));
        Assert(vm.Items.Select(r => r.Name).SequenceEqual(new[] { "folder2", "folder10", "file1", "file2", "file9", "file10", "file11", "file12", "file20", "file100" }), "Watcher rename order");
        File.Delete(Path.Combine(fixture,"file12")); Until(() => vm.Items.All(r => r.Name != "file12"));
        string empty = Path.Combine(root,"empty"); Directory.CreateDirectory(empty); Wait(vm.TryNavigateToPathAsync(empty)); Assert(vm.Items.Count == 0, "Empty folder");
        Wait(vm.TryNavigateToPathAsync(fixture)); Assert(vm.Items.Select(r => r.Name).SequenceEqual(loaded), "Navigation order");
        typeof(ExplorerViewModel).GetMethod("CleanupTabResources", Private)!.Invoke(vm, null); typeof(ExplorerViewModel).GetMethod("CleanupTabResources", Private)!.Invoke(other, null);
        Console.WriteLine($"PASS: {checks} natural sorting checks; fixtures: {root}");
    }
}

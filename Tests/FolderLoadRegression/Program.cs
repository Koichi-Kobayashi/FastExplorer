using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Interop;
using System.Windows.Threading;
using FastExplorer.Data;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using Microsoft.Data.Sqlite;

internal static partial class Program
{
    private const BindingFlags Private = BindingFlags.Instance | BindingFlags.NonPublic;
    private static readonly string Root = Path.Combine(Path.GetTempPath(), "FastExplorer-loading-" + Guid.NewGuid());
    private static int checks;
    private static void Assert(bool value, string message) { checks++; if (!value) throw new InvalidOperationException(message); }
    private static Task InitialTags(ExplorerViewModel model) => (Task)typeof(ExplorerViewModel).GetProperty("PendingInitialTags", Private)!.GetValue(model)!;
    private static void Run(Task task)
    {
        var timeout = Stopwatch.StartNew();
        while (!task.IsCompleted) {
            if (timeout.Elapsed > TimeSpan.FromSeconds(40)) throw new TimeoutException("Loading timed out.");
            var frame = new DispatcherFrame();
            Dispatcher.CurrentDispatcher.BeginInvoke(DispatcherPriority.Background, new Action(() => frame.Continue = false));
            Dispatcher.PushFrame(frame); Thread.Sleep(1);
        }
        task.GetAwaiter().GetResult();
    }
    [STAThread]
    private static int Main()
    {
        Directory.CreateDirectory(Root);
        var app = new Application { ShutdownMode = ShutdownMode.OnExplicitShutdown };
        SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
        var settings = (WindowSettingsService)Activator.CreateInstance(typeof(WindowSettingsService), Private, null,
            [Path.Combine(Root, "settings.json"), null], null)!;
        var model = new ProbeModel(settings, Dispatcher.CurrentDispatcher);
        int failures = 0, audits = 0;
        void Audit(string name, Action action) {
            audits++;
            try { action(); Console.WriteLine("PASS " + name); }
            catch (Exception ex) { failures++; Console.WriteLine("FAIL " + name + ": " + ex.Message); }
        }
        try {
            Audit("directory enumeration retains listing metadata and natural order", () => {
                var fixture = Directory.CreateDirectory(Path.Combine(Root, "enumeration"));
                var child = fixture.CreateSubdirectory("z.folder");
                File.WriteAllText(Path.Combine(child.FullName, "nested.txt"), "nested");
                var hidden = Path.Combine(fixture.FullName, "item2.txt");
                File.WriteAllBytes(hidden, new byte[123]);
                File.SetAttributes(hidden, FileAttributes.Hidden);
                File.SetLastWriteTimeUtc(hidden, new DateTime(2024, 5, 6, 7, 8, 9, DateTimeKind.Utc));
                File.WriteAllText(Path.Combine(fixture.FullName, "item10.txt"), "file");
                var system = Path.Combine(fixture.FullName, "system.txt");
                File.WriteAllText(system, "system");
                File.SetAttributes(system, FileAttributes.System);

                var rows = new FileSystemService().GetItems(fixture.FullName + Path.DirectorySeparatorChar, throwOnError: true).ToArray();
                Assert(rows.Select(row => row.Name).SequenceEqual(["z.folder", "item2.txt", "item10.txt"]),
                    "List only immediate children, include hidden entries, skip system entries, and order folders first with natural names.");
                Assert(rows[0].IsDirectory && rows[0].Size == 0 && rows[0].Extension == string.Empty &&
                    rows[0].FullPath == child.FullName, "Folder metadata retains its path and no file size or extension.");
                var info = new FileInfo(hidden);
                Assert(!rows[1].IsDirectory && rows[1].FullPath == info.FullName && rows[1].Extension == info.Extension &&
                    rows[1].Size == info.Length && rows[1].Attributes == info.Attributes &&
                    rows[1].LastModified == info.LastWriteTime && rows[1].LastModified.Kind == info.LastWriteTime.Kind &&
                    rows[1].DateCreated == info.CreationTime && rows[1].DateCreated.Kind == info.CreationTime.Kind,
                    "File metadata matches FileInfo, including local timestamps, attributes and byte count.");
            });
            string folder = Path.Combine(Root, "many-files"); Directory.CreateDirectory(folder);
            for (int i = 0; i < 3000; i++) File.WriteAllText(Path.Combine(folder, $"item-{i:00000}.txt"), "data");
            var grid = new DataGrid { AutoGenerateColumns = false, CanUserAddRows = false, ItemsSource = model.FilteredItemsView, EnableRowVirtualization = true };
            grid.Columns.Add(new DataGridTextColumn { Binding = new Binding(nameof(FileSystemItem.Name)), Width = 300 });
            grid.Columns.Add(new DataGridTextColumn { Binding = new Binding(nameof(FileSystemItem.FormattedSize)), Width = 100 });
            grid.Columns.Add(new DataGridTextColumn { Binding = new Binding(nameof(FileSystemItem.TagsText)), Width = 160 });
            using var host = new HwndSource(new HwndSourceParameters("Folder loading regression") {
                Width = 650, Height = 350, WindowStyle = unchecked((int)0x80000000) });
            host.RootVisual = grid; grid.Measure(new Size(650, 350)); grid.Arrange(new Rect(0, 0, 650, 350)); grid.UpdateLayout();
            Audit("startup metadata yields to input", () => {
                model.ResetProbe(); var timer = Stopwatch.StartNew();
                long firstRows = -1;
                FileSystemItem? firstSelection = null;
                int lateResets = 0;
                ((System.Collections.Specialized.INotifyCollectionChanged)model.FilteredItemsView!).CollectionChanged += (_, e) => {
                    if (firstSelection != null && e.Action == System.Collections.Specialized.NotifyCollectionChangedAction.Reset) lateResets++;
                };
                void ObserveRows(object? sender, EventArgs e) {
                    if (firstRows < 0 && grid.ItemContainerGenerator.ContainerFromIndex(0) is DataGridRow row) {
                        firstRows = timer.ElapsedMilliseconds;
                        firstSelection = (FileSystemItem)row.Item; grid.SelectedItem = firstSelection;
                    }
                }
                grid.LayoutUpdated += ObserveRows;
                model.MetadataDelay = 1000;
                Run(model.NavigateToDirectoryAsync(folder));
                long navigationReady = timer.ElapsedMilliseconds;
                Assert(!InitialTags(model).IsCompleted, "Navigation must be available before slow initial tags finish.");
                Run(InitialTags(model));
                grid.UpdateLayout(); grid.LayoutUpdated -= ObserveRows; model.MetadataDelay = 0;
                Assert(model.WorkerThread != Environment.CurrentManagedThreadId, "Tag loading still runs on the UI thread.");
                Assert(model.InputDuringMetadata, "Input could not run while metadata was loading.");
                Assert(model.Items.Count == 3000 && model.Items.Select(i => i.Name).SequenceEqual(model.Items.Select(i => i.Name).Order(StringComparer.OrdinalIgnoreCase)), "Loading must retain all files and their order.");
                Console.WriteLine($"3,000 files: navigation ready {navigationReady} ms, including metadata {timer.ElapsedMilliseconds} ms; metadata thread {model.WorkerThread}, UI thread {Environment.CurrentManagedThreadId}; SQLite lookup completed synchronously: {model.SqliteCompletedSynchronously}.");
                Console.WriteLine($"FIRST ROW with 1,000 ms metadata delay: {firstRows} ms; metadata finished at {model.MetadataFinished} ms after navigation started.");
                Assert(firstRows >= 0 && firstRows < model.MetadataDelayStarted + 1000, "Initial rows must render before slow tag metadata completes.");
                Assert(model.Items[0].TagsText == "Home", "Initial tags must eventually appear on the existing rows.");
                Assert(firstSelection != null && ReferenceEquals(grid.SelectedItem, firstSelection) && lateResets == 0, "Late tags must preserve the first visible selection without resetting the list.");
            });
            Audit("tag refresh yields to input and keeps selection", () => {
                grid.SelectedItem = model.Items[5]; var selected = grid.SelectedItem;
                model.ResetProbe(); Run(model.RefreshTagsAsync());
                Assert(model.WorkerThread != Environment.CurrentManagedThreadId && model.InputDuringMetadata, "Tag refresh must also run away from UI input.");
                Assert(ReferenceEquals(selected, grid.SelectedItem), "Tag refresh must preserve the selected row.");
                Assert(model.Items[0].TagsText == "Home" && model.Items.Skip(1).All(item => item.TagsText == string.Empty), "Tag refresh must apply actual SQLite metadata for the whole folder.");
            });
            // The probe assigns Home to the first row on each load. Test cancellation before
            // the following watcher scenarios create folders and change which row is first.
            Audit("cancelled refresh discards late worker results", () => {
                using var cancellation = new CancellationTokenSource();
                model.IgnoreCancellation = true; model.OnInput = cancellation.Cancel;
                try { Run(model.RefreshTagsAsync(cancellation.Token)); }
                finally { model.IgnoreCancellation = false; model.OnInput = null; }
                Assert(cancellation.IsCancellationRequested, "The probe must actually cancel the refresh.");
                Assert(model.Items[0].TagsText == "Home" && model.Items.Skip(1).All(item => item.TagsText == string.Empty), "An uninterruptible worker must not change displayed tags after cancellation.");
            });
            Audit("explicit refresh coalesces requests and updates size and date bindings", () => {
                var retained = model.Items[5];
                var second = model.Items[8];
                var resized = model.Items[9];
                Assert(resized.FormattedSize == "1 KB", "Fixture size before refresh.");
                File.WriteAllBytes(resized.FullPath, new byte[1025]);
                grid.SelectedItems.Clear(); grid.SelectedItems.Add(retained); grid.SelectedItems.Add(second);
                var timestamp = retained.LastModified;
                int dateNotifications = 0;
                retained.PropertyChanged += (_, args) => {
                    if (args.PropertyName == nameof(FileSystemItem.FormattedDate)) dateNotifications++;
                };
                var refresh = model.Refresh();
                Assert(ReferenceEquals(refresh, model.Refresh()), "Repeated refresh must share the pending task.");
                Run(refresh);
                Assert(model.Items.Contains(retained) && retained.LastModified == timestamp, "Unchanged rows and timestamps must be retained.");
                var refreshed = model.Items.Single(item => item.FullPath == resized.FullPath);
                Assert(refreshed.Size == 1025 && refreshed.FormattedSize == "2 KB", "Refresh must update the byte count and size column.");
                Assert(dateNotifications > 0, "Explicit refresh must rebind relative dates even when timestamps do not change.");
                typeof(FastExplorer.Views.Pages.ExplorerPage).GetMethod("RestoreRefreshedListSelection",
                    BindingFlags.Static | BindingFlags.NonPublic)!.Invoke(null, new object[] { grid, new[] { retained, second } });
                Assert(grid.SelectedItems.Contains(retained) && grid.SelectedItems.Contains(second), "The refresh view must restore multiple selection after a collection view reset.");
            });
            Audit("folder creation publishes a sorted DataGrid row without watcher delivery", () => {
                typeof(ExplorerViewModel).GetMethod("CleanupFileSystemWatcher", Private)!.Invoke(model, null);
                string? notified = null;
                void OnCreated(object? sender, string path) => notified = path;
                model.NewItemCreated += OnCreated;
                var create = model.CreateNewFolderAsync();
                try { Run(create); }
                finally { model.NewItemCreated -= OnCreated; }
                var path = create.Result!;
                Assert(path != null && Directory.Exists(path), "A: The folder must exist on disk.");
                CheckFolderRow(model, grid, path!);
                Assert(notified == path && model.Items[0].FullPath == path, "Notify for the published folder, sorted before files.");
                Run(model.Refresh());
                CheckFolderRow(model, grid, path!);
            });
            Audit("manual refresh takes a new snapshot during an older automatic refresh", () => {
                var path = Path.Combine(folder, "外部 フォルダー");
                Task? manual = null;
                model.OnInput = () => {
                    model.OnInput = null;
                    Directory.CreateDirectory(path);
                    manual = model.Refresh();
                };
                var automatic = model.Refresh(showProgressRing: false);
                try { Run(automatic); }
                finally { model.OnInput = null; }
                Assert(manual != null && !ReferenceEquals(automatic, manual), "F5 must not join an automatic snapshot read before the new folder existed.");
                Run(manual!);
                CheckFolderRow(model, grid, path);
                Directory.Delete(path);
                Run(model.Refresh());
                Assert(!grid.Items.Cast<FileSystemItem>().Any(item => item.FullPath == path), "F5 must remove externally deleted entries.");
            });
            Audit("changes after enumeration but before CurrentPath are reconciled", () => {
                var dir = Directory.CreateDirectory(Path.Combine(Root, "before-adopt")).FullName;
                var probe = new ProbeModel(settings, Dispatcher.CurrentDispatcher);
                void Add(int from, int to) {
                    for (int i = from; i < to; i++) File.WriteAllText(Path.Combine(dir,$"file{i}.txt"), "abc");
                }
                try {
                    Add(0, 171);
                    int checkpoints = 0;
                    Func<string, bool, Task<ExplorerViewModel>?> hook = (_, _) => {
                        // NavigateToDirectoryAsync checks redirection at entry, after validation and after the snapshot.
                        if (++checkpoints == 3) Add(171, 200);
                        return null;
                    };
                    typeof(ExplorerViewModel).GetProperty("NavigationRedirect", Private)!.SetValue(probe, hook);
                    Run(probe.NavigateToDirectoryAsync(dir));
                    Assert(checkpoints >= 3 && Directory.GetFiles(dir).Length == 200, "Missing post-enumeration checkpoint.");
                    WaitForFolderChange(() => probe.Items.Count == 200);
                    Assert(probe.Items.Select(x => x.FullPath).SequenceEqual(new FileSystemService().GetItems(dir).Select(x => x.FullPath)),
                        "The displayed paths must include all writes before watcher adoption.");
                } finally { typeof(ExplorerViewModel).GetMethod("CleanupTabResources", Private)!.Invoke(probe, null); }
            });
            Audit("a change between navigation completion and refresh completion still starts another scan", () => {
                var dir = Directory.CreateDirectory(Path.Combine(Root, "finishing")).FullName;
                var probe = new ProbeModel(settings, Dispatcher.CurrentDispatcher);
                var vm = typeof(ExplorerViewModel);
                var finishing = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
                try {
                    Run(probe.NavigateToDirectoryAsync(dir));
                    Run(InitialTags(probe));
                    // Widen the interval between the inner navigation and RefreshCoreAsync returning.
                    vm.GetField("_pendingExplicitRefreshPath", Private)!.SetValue(probe, dir);
                    vm.GetField("_pendingExplicitRefresh", Private)!.SetValue(probe, finishing.Task);
                    string file = Path.Combine(dir, "after-snapshot.txt");
                    File.WriteAllText(file, "first");
                    var request = vm.GetMethod("ScheduleRefresh", Private)!;
                    Run(Task.Run(() => Parallel.For(0, 100, _ => request.Invoke(probe, null))));
                    Run(Task.Delay(850));
                    finishing.SetResult();
                    WaitForFolderChange(() => probe.Items.Count == 1);
                    var row = probe.Items.Single();
                    Assert(row.FullPath == file && row.Name == Path.GetFileName(file) && row.Size == 5, "The last request was lost.");
                    File.WriteAllText(file, "second-content");
                    File.SetAttributes(file, FileAttributes.Hidden);
                    WaitForFolderChange(() => probe.Items.Single().Size == 14 && probe.Items.Single().Attributes.HasFlag(FileAttributes.Hidden));
                    Assert(probe.FilteredItemsView!.Cast<FileSystemItem>().SequenceEqual(probe.Items), "View must match the snapshot.");
                } finally {
                    finishing.TrySetResult();
                    vm.GetMethod("CleanupTabResources", Private)!.Invoke(probe, null);
                }
            });
            Audit("watcher reconciles a second burst during metadata loading", () => {
                var path = Directory.CreateDirectory(Path.Combine(Root, "overlap")).FullName;
                var probe = new ProbeModel(settings, Dispatcher.CurrentDispatcher);
                void Write(int start, int end) {
                    for (int i = start; i < end; i++) File.WriteAllText(Path.Combine(path, $"資料{i}.txt"), "x");
                }
                try {
                    Write(0, 100);
                    Run(probe.NavigateToDirectoryAsync(path));
                    Run(InitialTags(probe));
                    var retained = probe.Items[0];
                    probe.MetadataDelay = 650; // the second timer tick overlaps the first snapshot
                    bool second = false;
                    probe.OnInput = () => {
                        probe.OnInput = null;
                        Write(171, 200);
                        second = true;
                    };
                    Write(100, 171);
                    WaitForFolderChange(() => second && probe.Items.Count == 200 &&
                        probe.FilteredItemsView!.Cast<FileSystemItem>().SequenceEqual(probe.Items));
                    Assert(ReferenceEquals(probe.Items[0], retained), "A watcher refresh must reuse unchanged rows.");
                    Assert(probe.Items.Select(x => x.FullPath).SequenceEqual(new FileSystemService().GetItems(path).Select(x => x.FullPath)),
                        "Rows must converge to the complete disk snapshot.");
                }
                finally { typeof(ExplorerViewModel).GetMethod("CleanupTabResources", Private)!.Invoke(probe, null); }
            });
            Audit("watcher reconciles external folder create, rename and delete", () => {
                var path = Path.Combine(folder, "外部 作成");
                var renamed = Path.Combine(folder, "外部 名前変更");
                Directory.CreateDirectory(path);
                WaitForFolderChange(() => model.Items.Any(item => item.FullPath == path));
                CheckFolderRow(model, grid, path);
                Directory.Move(path, renamed);
                WaitForFolderChange(() => model.Items.All(item => item.FullPath != path) &&
                    model.Items.Any(item => item.FullPath == renamed));
                CheckFolderRow(model, grid, renamed);
                Directory.Delete(renamed);
                WaitForFolderChange(() => model.Items.All(item => item.FullPath != renamed));
                Assert(grid.Items.Cast<FileSystemItem>().All(item => item.FullPath != renamed), "The deleted row must disappear from the DataGrid.");
            });
            Audit("consecutive creates survive a pending snapshot and descending name order", () => {
                model.SortByColumn("Descending");
                Run((Task)typeof(ExplorerViewModel).GetProperty("PendingSort", Private)!.GetValue(model)!);
                Task<string?>[]? creates = null;
                model.OnInput = () => {
                    model.OnInput = null;
                    creates = [model.CreateNewFolderAsync(), model.CreateNewFolderAsync()];
                };
                try { Run(model.Refresh(showProgressRing: false)); }
                finally { model.OnInput = null; }
                Assert(creates != null, "The create requests must start during refresh.");
                Run(Task.WhenAll(creates!));
                var first = creates![0].Result!;
                var second = creates[1].Result!;
                Assert(first != second && Directory.Exists(first) && Directory.Exists(second), "Two creates must use distinct names.");
                CheckFolderRow(model, grid, first);
                CheckFolderRow(model, grid, second);
                var ordered = model.Items.Where(item => item.IsDirectory && (item.FullPath == first || item.FullPath == second))
                    .Select(item => item.FullPath);
                Assert(ordered.SequenceEqual(new[] { first, second }.OrderDescending(StringComparer.OrdinalIgnoreCase)),
                    "Both numbered additions must follow descending name order.");
                model.SortByColumn("Ascending");
                Run((Task)typeof(ExplorerViewModel).GetProperty("PendingSort", Private)!.GetValue(model)!);
            });
            Audit("cancelled metadata cannot append old folder rows", () => {
                string other = Path.Combine(Root, "other"); Directory.CreateDirectory(other); File.WriteAllText(Path.Combine(other, "new.txt"), "new");
                model.ResetProbe(); model.OnInput = () => model.NavigateToDirectory(other);
                Run(model.NavigateToDirectoryAsync(folder, forceRefresh: true)); model.OnInput = null;
                Assert(model.InputDuringMetadata, "A newer navigation must be able to interrupt metadata loading.");
                var timeout = Stopwatch.StartNew();
                while (model.CurrentPath != other || model.Items.Count != 1 || model.Items[0].Name != "new.txt") {
                    if (timeout.Elapsed > TimeSpan.FromSeconds(20)) throw new TimeoutException("New navigation did not win.");
                    Run(Dispatcher.CurrentDispatcher.InvokeAsync(() => { }, DispatcherPriority.Background).Task); Thread.Sleep(1);
                }
                Assert(model.Items[0].FullPath == Path.Combine(other, "new.txt"), "Cancelled loading must not publish old folder rows.");
            });
            Audit("pre-cancelled refresh does not start metadata", () => {
                int loads = model.LoadCount; Run(model.RefreshTagsAsync(new CancellationToken(true)));
                Assert(model.LoadCount == loads, "Cancelled refresh must not queue extra database work.");
            });
            CheckLateInitialTags(Audit, settings);
            CheckPrefetch(Audit, settings);
            CheckReadyStartup(Audit, settings);
            CheckDeletedRows(Audit, settings);
            CheckNavigationSnapshots(Audit, settings);
            CheckSnapshotFilters(Audit, settings);
            Console.WriteLine($"{audits - failures}/{audits} checks passed; {checks} assertions; {failures} failures.");
            return failures == 0 ? 0 : 1;
        } finally {
            typeof(ExplorerViewModel).GetMethod("CleanupTabResources", Private)!.Invoke(model, null);
            if (Path.GetDirectoryName(Root) != Path.TrimEndingDirectorySeparator(Path.GetTempPath())) throw new InvalidOperationException("Unexpected root.");
            Directory.Delete(Root, true); app.Shutdown();
        }
    }

    private static void CheckFolderRow(ExplorerViewModel model, DataGrid grid, string path)
    {
        var enumerated = new FileSystemService().GetItems(model.CurrentPath, throwOnError: true).ToArray();
        Console.WriteLine($"A exists={Directory.Exists(path)}, B={enumerated.Length}, C={model.Items.Count}, D={model.FilteredItemsView!.Cast<FileSystemItem>().Count()}, E={grid.Items.Count} | {path}");
        Assert(enumerated.Count(item => item.FullPath == path && item.IsDirectory) == 1, "B: Enumeration must return one directory.");
        var row = model.Items.SingleOrDefault(item => item.FullPath == path);
        Assert(row != null, "C: The ViewModel must publish the directory exactly once.");
        Assert(model.FilteredItemsView!.Contains(row), "D: The collection view must include the directory.");
        grid.ScrollIntoView(row);
        grid.UpdateLayout();
        Assert(grid.ItemContainerGenerator.ContainerFromItem(row) is DataGridRow, "E: The DataGrid must realize the folder row.");
    }

    private static void WaitForFolderChange(Func<bool> condition)
    {
        var timeout = Stopwatch.StartNew();
        while (!condition())
        {
            if (timeout.Elapsed > TimeSpan.FromSeconds(10)) throw new TimeoutException("Watcher did not reconcile the external change.");
            Run(Dispatcher.CurrentDispatcher.InvokeAsync(() => { }, DispatcherPriority.Background).Task);
            Thread.Sleep(1);
        }
    }

    private sealed class ProbeModel(WindowSettingsService settings, Dispatcher dispatcher) : ExplorerViewModel(new FileSystemService((_, _) => { }), windowSettingsService: settings)
    {
        protected override Task UpdateTagsAfterRenameAsync(string oldPath, string newPath) => Task.CompletedTask;

        public int WorkerThread, LoadCount;
        public int MetadataDelay;
        public long MetadataDelayStarted, MetadataFinished;
        private readonly Stopwatch lifetime = Stopwatch.StartNew();
        public bool InputDuringMetadata;
        public bool SqliteCompletedSynchronously;
        public bool IgnoreCancellation;
        public Action? OnInput;
        public void ResetProbe() { WorkerThread = 0; InputDuringMetadata = false; lifetime.Restart(); }
        protected override Task LoadTagsForItemsAsync(List<FileSystemItem> items, CancellationToken ct)
        {
            WorkerThread = Environment.CurrentManagedThreadId; Interlocked.Increment(ref LoadCount);
            using var gate = new ManualResetEventSlim();
            // The queue can release this gate only if metadata work leaves UI input free.
            var input = dispatcher.InvokeAsync(() => { OnInput?.Invoke(); gate.Set(); }, DispatcherPriority.Input);
            InputDuringMetadata = gate.Wait(TimeSpan.FromSeconds(1));
            if (!input.Task.IsCompleted) input.Abort();
            if (!IgnoreCancellation && ct.IsCancellationRequested) return Task.CompletedTask;
            MetadataDelayStarted = lifetime.ElapsedMilliseconds;
            if (MetadataDelay > 0) Thread.Sleep(MetadataDelay);
            var sqlToken = IgnoreCancellation ? CancellationToken.None : ct;
            using var db = new SqliteConnection("Data Source=:memory:"); db.Open();
            var type = typeof(DbInitializer).Assembly.GetType("FastExplorer.Data.DbBootstrapper")!;
            ((Task)type.GetMethod("EnsureDatabaseAsync")!.Invoke(null, [db, "LoadingTest", "1", sqlToken])!).GetAwaiter().GetResult();
            if (items.Count > 0) TagAssignmentsRepository.AssignTagAsync(db, items[0].FullPath, "home", ct: sqlToken).GetAwaiter().GetResult();
            var lookup = TagLookupRepository.GetTagTextByPathsOrderedAsync(db, items.Select(item => item.FullPath), ct: sqlToken);
            SqliteCompletedSynchronously = lookup.IsCompleted;
            var tags = lookup.GetAwaiter().GetResult();
            if (!IgnoreCancellation && ct.IsCancellationRequested) return Task.CompletedTask;
            foreach (var item in items) item.TagsText = IgnoreCancellation ? "cancelled" : tags[item.FullPath];
            MetadataFinished = lifetime.ElapsedMilliseconds;
            return Task.CompletedTask;
        }
    }
}

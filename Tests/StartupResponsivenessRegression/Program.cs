using System.Collections.Specialized;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using System.Xml.Linq;
using FastExplorer.Helpers.Converter;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;

internal static class Program
{
    private const BindingFlags Private = BindingFlags.Instance | BindingFlags.NonPublic;
    private const BindingFlags Static = BindingFlags.Static | BindingFlags.NonPublic;
    private static readonly string Root = Path.Combine(Path.GetTempPath(), "FastExplorer-startup-" + Guid.NewGuid());
    private static readonly List<ExplorerViewModel> Models = [];
    private static readonly Type Icons = typeof(FileSystemService).Assembly.GetType("FastExplorer.Services.AsyncIconCache")!;
    private static readonly Type Gate = typeof(FileSystemService).Assembly.GetType("FastExplorer.Services.UiInteractionGate")!;
    private static int assertions;
    private static void Assert(bool condition, string message) { Interlocked.Increment(ref assertions); if (!condition) throw new InvalidOperationException(message); }
    private static object? Invoke(Type type, string name, object? instance, params object?[] args)
        => type.GetMethod(name, (instance == null ? Static : Private) | BindingFlags.Public)!.Invoke(instance, args);
    private static void Pump()
    {
        var frame = new DispatcherFrame();
        Dispatcher.CurrentDispatcher.BeginInvoke(DispatcherPriority.Background, new Action(() => frame.Continue = false));
        Dispatcher.PushFrame(frame); Thread.Sleep(1);
    }
    private static void Until(Func<bool> ready)
    {
        var watch = Stopwatch.StartNew();
        while (!ready()) { if (watch.Elapsed.TotalSeconds > 60) throw new TimeoutException(); Pump(); }
    }
    private static void Run(Task task) { Until(() => task.IsCompleted); task.GetAwaiter().GetResult(); }
    private static bool InputGate()
    {
        using var input = new ManualResetEventSlim();
        var operation = Application.Current.Dispatcher.InvokeAsync(() => input.Set(), DispatcherPriority.Input);
        bool replied = input.Wait(TimeSpan.FromSeconds(3)); if (!replied) operation.Abort(); return replied;
    }
    private static void SetDecoder(Func<string, int, ImageSource?>? decode) => Icons.GetProperty("DecoderOverride", Static)!.SetValue(null, decode);
    private static Task IconIdle() => (Task)Invoke(Icons, "WaitForIdleAsync", null)!;
    private static void Move(bool active) => Invoke(Gate, "SetActive", null, active);
    private static BitmapSource Solid(int size, byte blue)
    {
        byte[] pixels = new byte[size * size * 4];
        for (int i = 0; i < pixels.Length; i += 4) { pixels[i] = blue; pixels[i + 3] = 255; }
        var image = BitmapSource.Create(size, size, 96, 96, PixelFormats.Pbgra32, null, pixels, size * 4); image.Freeze(); return image;
    }
    private static byte Blue(BitmapSource source)
    {
        var bytes = new byte[4]; source.CopyPixels(new Int32Rect(0, 0, 1, 1), bytes, 4, 0); return bytes[0];
    }
    private static BitmapSource FileIcon(FileSystemItem item) => (BitmapSource)new FileIconConverter().Convert(item, typeof(ImageSource), null!, CultureInfo.InvariantCulture)!;
    private static bool HasSize(FileSystemItem item) => (bool)typeof(FileSystemItem).GetProperty("HasCachedSize", Private)!.GetValue(item)!;
    private static string FileAt(string name, string text = "data")
    {
        string path = Path.GetFullPath(Path.Combine(Root, name)); Directory.CreateDirectory(Path.GetDirectoryName(path)!); File.WriteAllText(path, text); return path;
    }
    private static ProbeModel Model()
    {
        var settings = (WindowSettingsService)Activator.CreateInstance(typeof(WindowSettingsService), Private, null,
            [Path.Combine(Root, Guid.NewGuid() + ".json"), null], null)!;
        var model = new ProbeModel(settings) { IsHomePage = false }; Models.Add(model); return model;
    }
    private sealed class ProbeModel(WindowSettingsService settings) : ExplorerViewModel(new FileSystemService((_, _) => { }), windowSettingsService: settings)
    {
        public int Loads;
        protected override Task LoadTagsForItemsAsync(List<FileSystemItem> items, CancellationToken ct) { Interlocked.Increment(ref Loads); return Task.CompletedTask; }
    }
    [DllImport("user32.dll")] private static extern IntPtr SendMessage(IntPtr hwnd, int message, IntPtr w, IntPtr l);
    [DllImport("ole32.dll")] private static extern int CoInitializeEx(IntPtr reserved, uint flags);
    [DllImport("ole32.dll")] private static extern void CoUninitialize();
    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    private struct ShellInfo
    {
        public IntPtr Icon; public int Index; public uint Attributes;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 260)] public string Name;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 80)] public string Type;
    }
    [DllImport("shell32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern IntPtr SHGetFileInfo(string path, uint attributes, ref ShellInfo info, uint size, uint flags);

    [STAThread]
    private static int Main()
    {
        Directory.CreateDirectory(Root);
        var app = new Application { ShutdownMode = ShutdownMode.OnExplicitShutdown };
        SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
        int ui = Environment.CurrentManagedThreadId, audits = 0, failures = 0;
        var shared = (WindowSettingsService)FastExplorer.App.Services.GetService(typeof(WindowSettingsService))!;
        var settingsPath = typeof(WindowSettingsService).GetField("_settingsFilePath", Private)!;
        var userPath = (string)settingsPath.GetValue(shared)!;
        byte[]? userBytes = File.Exists(userPath) ? File.ReadAllBytes(userPath) : null;
        var userTime = File.Exists(userPath) ? File.GetLastWriteTimeUtc(userPath) : DateTime.MinValue;
        settingsPath.SetValue(shared, Path.Combine(Root, "shared.json"));
        typeof(WindowSettingsService).GetField("_settings", Private)!.SetValue(shared, new WindowSettings());
        typeof(WindowSettingsService).GetField("_preserveUnreadSettings", Private)!.SetValue(shared, false);
        void Audit(string name, Action work)
        {
            audits++; try { work(); Console.WriteLine("PASS " + name); }
            catch (Exception ex) { failures++; Console.WriteLine("FAIL " + name + ": " + (ex.InnerException ?? ex)); }
            finally { Move(false); SetDecoder(null); }
        }
        try
        {
            Audit("deferred icons share one persistent STA and release input", () => {
                int calls = 0; var threads = new HashSet<int>(); bool input = true, sta = true;
                using var release = new ManualResetEventSlim();
                SetDecoder((key, size) => { lock (threads) threads.Add(Environment.CurrentManagedThreadId); sta &= Thread.CurrentThread.GetApartmentState() == ApartmentState.STA; input &= InputGate(); release.Wait(TimeSpan.FromSeconds(5)); Interlocked.Increment(ref calls); return Solid(size, 211); });
                var item = new FileSystemItem { FullPath = FileAt("icons/first.exe"), Extension = ".exe" };
                var watch = Stopwatch.StartNew(); var first = FileIcon(item); var again = FileIcon(item);
                Assert(watch.ElapsedMilliseconds < 1000 && ReferenceEquals(first, again), "Converters must return immediately and reuse the pending display.");
                release.Set();
                var second = FileIcon(new FileSystemItem { FullPath = FileAt("icons/second.exe"), Extension = ".exe" });
                var folder = (BitmapSource)new FolderPathIconConverter().Convert(Path.Combine(Root, "icons"), typeof(ImageSource), 64, CultureInfo.InvariantCulture)!;
                var sized = (BitmapSource)new FileIconWithSizeConverter().Convert([item, 128.0], typeof(ImageSource), null!, CultureInfo.InvariantCulture)!;
                Run(IconIdle()); Until(() => Blue(first) == 211 && Blue(second) == 211 && Blue(folder) == 211 && Blue(sized) == 211);
                Assert(calls == 4 && threads.Count == 1 && !threads.Contains(ui) && sta && input, "All decoders must share one non-UI STA, deduplicate requests, and permit input.");
                Assert(folder.PixelWidth == 64 && sized.PixelWidth == 128, "Placeholders and completed images must keep the requested dimensions.");
            });
            Audit("renamed and recycled rows cannot receive an old icon", () => {
                using var release = new ManualResetEventSlim();
                SetDecoder((key, size) => { if (key.Contains("old.exe")) release.Wait(TimeSpan.FromSeconds(5)); return Solid(size, key.Contains("old.exe") ? (byte)12 : (byte)240); });
                var item = new FileSystemItem { FullPath = FileAt("rename/old.exe"), Extension = ".exe" };
                var image = new Image(); BindingOperations.SetBinding(image, Image.SourceProperty, new Binding(nameof(FileSystemItem.IconItem)) { Source = item, Converter = new FileIconConverter() });
                var old = (BitmapSource)image.Source;
                item.FullPath = FileAt("rename/new.exe"); var current = (BitmapSource)image.Source; release.Set();
                Run(IconIdle()); Until(() => Blue(current) == 240 && Blue(old) == 12);
                Assert(!ReferenceEquals(old, current) && ReferenceEquals(image.Source, current), "Late old-path work must only update its original bitmap.");
            });
            Audit("native image lists survive concurrent short-lived apartments", () => {
                var initialInfo = new ShellInfo();
                var initialResult = SHGetFileInfo(Environment.GetFolderPath(Environment.SpecialFolder.Windows), 0, ref initialInfo, (uint)Marshal.SizeOf<ShellInfo>(), 0x4000);
                Assert(initialResult != IntPtr.Zero && initialInfo.Index >= 0, $"The system icon index must be initialized: result {initialResult}, index {initialInfo.Index}.");
                int invalidCom = 0; EventHandler<System.Runtime.ExceptionServices.FirstChanceExceptionEventArgs> handler = (_, e) => { if (e.Exception is InvalidComObjectException) Interlocked.Increment(ref invalidCom); };
                AppDomain.CurrentDomain.FirstChanceException += handler;
                try {
                    var shell = typeof(FileSystemService).Assembly.GetType("FastExplorer.Helpers.ShellImageList")!;
                    for (int round = 0; round < 3; round++) {
                        var jobs = Enumerable.Range(0, 4).Select(_ => {
                            var completion = new TaskCompletionSource();
                            var thread = new Thread(() => { int hr = CoInitializeEx(IntPtr.Zero, 2); try { for (int i = 0; i < 20; i++) { var bitmap = (BitmapSource?)Invoke(shell, "GetIcon", null, i % 3 == 0 ? 4 : 0, initialInfo.Index, 32, 0); Assert(bitmap != null && bitmap.IsFrozen, $"Native shell image must remain usable (index {initialInfo.Index}, initialized {hr})."); } completion.SetResult(); } catch (Exception ex) { completion.SetException(ex); } finally { if (hr >= 0) CoUninitialize(); } });
                            thread.SetApartmentState(ApartmentState.STA); thread.IsBackground = true; thread.Start(); return completion.Task;
                        }).ToArray();
                        Run(Task.WhenAll(jobs)); GC.Collect(); GC.WaitForPendingFinalizers();
                    }
                    var folder = (BitmapSource)new FolderPathIconConverter().Convert(Root, typeof(ImageSource), 256, CultureInfo.InvariantCulture)!; Run(IconIdle());
                    Assert(folder.PixelWidth == 256 && invalidCom == 0, "Repeated native calls must not throw the shared-RCW exception shown in the debugger.");
                    Func<bool> readBasicIcon = () => { var converter = new FileIconConverter(); var bitmap = (BitmapSource)typeof(FileIconConverter).GetMethod("GetIconFromShell", Private)!.Invoke(converter, ["Folder", 0x10u, true])!; var fallback = (BitmapSource)Invoke(Icons, "Fallback", null, 32)!; byte[] actual = new byte[4096], substitute = new byte[4096]; bitmap.CopyPixels(actual, 128, 0); fallback.CopyPixels(substitute, 128, 0); return !actual.SequenceEqual(substitute); };
                    var worker = Icons.GetField("Worker", Static)!.GetValue(null)!;
                    var iconWork = (Task<bool>)worker.GetType().GetMethod("RunAsync", Private)!.MakeGenericMethod(typeof(bool)).Invoke(worker, [readBasicIcon])!;
                    Run(iconWork); Assert(iconWork.Result, "The basic converter's native structure must retrieve a real shell icon rather than its managed fallback.");
                } finally { AppDomain.CurrentDomain.FirstChanceException -= handler; }
            });
            Audit("enumeration caches sizes before DataGrid rendering", () => {
                var path = FileAt("metadata/item.txt", "1234567");
                var task = Task.Run(() => new FileSystemService((_, _) => { }).GetItems(Path.GetDirectoryName(path)!).ToArray()); Run(task);
                File.Delete(path); var item = task.Result.Single();
                Assert(HasSize(item) && item.Size == 7 && item.FormattedSize.Length > 0, "Rendering must use enumeration metadata even when the source disappears.");
            });
            var folder = Path.Combine(Root, "many"); Directory.CreateDirectory(folder);
            for (int i = 0; i < 3000; i++) FileAt($"many/item-{i:00000}.txt");
            Audit("real DataGrid loading yields, keeps selection, and avoids final reset", () => {
                var model = Model(); var grid = new DataGrid { AutoGenerateColumns = false, CanUserAddRows = false, EnableRowVirtualization = true, EnableColumnVirtualization = true, ItemsSource = model.FilteredItemsView };
                grid.Template = (ControlTemplate)((ResourceDictionary)Application.LoadComponent(new Uri("/FastExplorer;component/Controls/FileDataGridTemplate.xaml", UriKind.Relative)))["FileDataGridTemplate"];
                grid.Columns.Add(new DataGridTextColumn { Binding = new Binding("Name"), Width = 250 }); grid.Columns.Add(new DataGridTextColumn { Binding = new Binding("FormattedSize"), Width = 100 });
                grid.Columns.Add(new DataGridTextColumn { Binding = new Binding("LastModified"), Width = 180 });
                var image = new FrameworkElementFactory(typeof(Image)); image.SetValue(FrameworkElement.WidthProperty, 32.0); image.SetBinding(Image.SourceProperty, new Binding("IconItem") { Converter = new FileIconConverter() });
                grid.Columns.Add(new DataGridTemplateColumn { CellTemplate = new DataTemplate { VisualTree = image }, Width = 40 });
                using var host = new HwndSource(new HwndSourceParameters("Startup regression") { Width = 650, Height = 350, WindowStyle = unchecked((int)0x80000000) }); host.RootVisual = grid;
                grid.Measure(new Size(650, 350)); grid.Arrange(new Rect(0, 0, 650, 350)); grid.UpdateLayout();
                int resets = 0, inputs = 0, maxBatch = 0, before = 0, appendPasses = 0, firstBatch = 0;
                var watch = new Stopwatch(); long firstRowMs = 0, firstLayoutMs = 0; FileSystemItem? selected = null;
                ((INotifyCollectionChanged)model.FilteredItemsView!).CollectionChanged += (_, e) => { if (e.Action == NotifyCollectionChangedAction.Reset && selected != null) resets++; };
                int initialResets = 0;
                model.Items.CollectionChanged += (_, e) => { if (e.Action == NotifyCollectionChangedAction.Reset && model.Items.Count != 0) initialResets++; if (model.Items.Count > 0 && selected == null) { firstRowMs = watch.ElapsedMilliseconds; selected = model.Items[0]; grid.SelectedItem = selected; } };
                grid.LayoutUpdated += (_, _) => { if (firstLayoutMs == 0 && grid.ItemContainerGenerator.ContainerFromIndex(0) is DataGridRow) firstLayoutMs = watch.ElapsedMilliseconds; };
                DispatcherHookEventHandler start = (_, _) => before = model.Items.Count;
                DispatcherHookEventHandler end = (_, _) => { int added = model.Items.Count - before; maxBatch = Math.Max(maxBatch, added); if (added > 0) { if (appendPasses++ == 0) firstBatch = added; } };
                var hooks = Dispatcher.CurrentDispatcher.Hooks; hooks.OperationStarted += start; hooks.OperationCompleted += end;
                var heartbeat = new DispatcherTimer(DispatcherPriority.Input) { Interval = TimeSpan.FromMilliseconds(5) }; heartbeat.Tick += (_, _) => inputs++; heartbeat.Start();
                watch.Start();
                try { Run(model.NavigateToDirectoryAsync(folder)); grid.UpdateLayout(); }
                finally { heartbeat.Stop(); hooks.OperationStarted -= start; hooks.OperationCompleted -= end; }
                Assert(model.Items.Count == 3000 && inputs > 0 && initialResets == 1, "Initial detail loading must publish the prepared snapshot once and allow input.");
                Assert(appendPasses == 1 && firstLayoutMs > 0 && firstLayoutMs <= watch.ElapsedMilliseconds, "The initial view must avoid thousands of individual notifications and render only its viewport.");
                Assert(resets == 0 && ReferenceEquals(grid.SelectedItem, selected), "Completion must retain the selected row without resetting the entire view.");
                Assert(model.Items.All(HasSize) && model.StatusBarText.StartsWith("3000"), "All sizes and the final item count must be ready.");
                var document = XDocument.Load(Path.Combine(AppContext.BaseDirectory, "ExplorerPage.source.xaml")); XNamespace ns = "http://schemas.microsoft.com/winfx/2006/xaml/presentation";
                Assert(document.Descendants(ns + "DataGrid").All(g => (string?)g.Attribute("EnableColumnVirtualization") == "True" && (string?)g.Attribute("EnableRowVirtualization") == "True"), "Both application grids must virtualize rows and columns.");
                Console.WriteLine($"3,000 rows: {watch.ElapsedMilliseconds} ms, first row: {firstRowMs} ms, first layout: {firstLayoutMs} ms, input ticks: {inputs}, append passes: {appendPasses}, first append: {firstBatch}, maximum append: {maxBatch}, final resets: {resets}.");
            });
            Audit("filter edits made during append apply at completion", () => {
                var model = Model(); model.SearchText = "item"; bool edited = false;
                model.Items.CollectionChanged += (_, e) => { if (!edited && e.Action is (NotifyCollectionChangedAction.Add or NotifyCollectionChangedAction.Reset) && model.Items.Count > 0) { edited = true; model.SearchText = "item-00000"; } };
                Run(model.NavigateToDirectoryAsync(folder));
                Assert(edited && model.Items.Count == 3000 && model.FilteredItemsView!.Cast<FileSystemItem>().Single().Name == "item-00000.txt", "Deferred filter changes must not be lost.");
            });
            Audit("expensive row observers still yield to input", () => {
                var model = Model(); model.SearchText = "slow"; var rows = Enumerable.Range(0, 100).Select(i => new FileSystemItem { Name = "slow-" + i, FullPath = Path.Combine(Root, "slow-" + i), Size = 0 }).ToArray();
                int sinceInput = 0, maxBeforeInput = 0, inputs = 0; bool queued = false;
                model.Items.CollectionChanged += (_, e) => {
                    if (e.Action != NotifyCollectionChangedAction.Add) return;
                    Thread.Sleep(2); ++sinceInput;
                    if (!queued) { queued = true; app.Dispatcher.BeginInvoke(DispatcherPriority.Input, new Action(() => { maxBeforeInput = Math.Max(maxBeforeInput, sinceInput); sinceInput = 0; queued = false; ++inputs; })); }
                };
                Run((Task)Invoke(typeof(ExplorerViewModel), "AppendInitialItemsAsync", model, rows, CancellationToken.None)!); Pump();
                Assert(model.Items.Count == 100 && inputs > 10 && maxBeforeInput <= 4, "A larger count limit must not prevent slow row handlers from yielding within the time budget.");
            });
            Audit("grouped, sorted, non-detail, large and nonempty lists retain incremental publication", () => {
                foreach (string mode in new[] { "grouped", "view-sort", "list", "large", "nonempty" })
                {
                    var model = Model(); int count = mode == "large" ? 8193 : 160;
                    var rows = Enumerable.Range(0, count).Select(i => new FileSystemItem { FullPath = Path.Combine(Root, mode, i + ".txt"), Name = i + ".txt", Extension = ".txt", Size = i }).ToArray();
                    FileSystemItem? original = null;
                    if (mode == "grouped") model.SetGroupBy("Type");
                    if (mode == "view-sort") model.FilteredItemsView!.SortDescriptions.Add(new System.ComponentModel.SortDescription(nameof(FileSystemItem.Name), System.ComponentModel.ListSortDirection.Ascending));
                    if (mode == "list") model.ViewMode = ViewMode.List;
                    if (mode == "nonempty") { original = new FileSystemItem { FullPath = Path.Combine(Root, "original.txt"), Name = "original.txt", Size = 0 }; model.Items.Add(original); model.SelectedItem = original; }
                    int resets = 0, adds = 0;
                    model.Items.CollectionChanged += (_, e) => { if (e.Action == NotifyCollectionChangedAction.Reset) resets++; if (e.Action == NotifyCollectionChangedAction.Add) adds++; };
                    Run((Task)Invoke(typeof(ExplorerViewModel), "AppendInitialItemsAsync", model, rows, CancellationToken.None)!);
                    Assert(resets == 0 && adds == count && model.Items.Count == count + (original == null ? 0 : 1), "Snapshot publication must stay limited to eligible empty detail views: " + mode);
                    if (original != null) Assert(ReferenceEquals(model.SelectedItem, original), "Incremental publication must retain an existing selection.");
                }
            });
            Audit("count boundaries choose complete or incremental initial publication", () => {
                foreach (var scenario in new[] { (0, ViewMode.Details, false), (1, ViewMode.Details, true), (16, ViewMode.Details, true), (64, ViewMode.List, true), (65, ViewMode.List, false), (65, ViewMode.Details, true), (127, ViewMode.Details, true), (128, ViewMode.Details, true), (8192, ViewMode.Details, true) })
                {
                    var (count, view, snapshot) = scenario; var model = Model(); model.ViewMode = view;
                    var rows = Enumerable.Range(0, count).Select(i => new FileSystemItem { FullPath = Path.Combine(Root, "count-" + count, i + ".txt"), Name = i + ".txt", Extension = ".txt", Size = i }).ToArray();
                    int resets = 0, adds = 0;
                    model.Items.CollectionChanged += (_, e) => { if (e.Action == NotifyCollectionChangedAction.Reset) resets++; if (e.Action == NotifyCollectionChangedAction.Add) adds++; };
                    Run((Task)Invoke(typeof(ExplorerViewModel), "AppendInitialItemsAsync", model, rows, CancellationToken.None)!);
                    Assert(model.Items.Count == count && resets == (snapshot ? 1 : 0) && adds == (snapshot ? 0 : count), $"Count {count}, view {view} must publish all items using the intended strategy.");
                    Assert(model.StatusBarText.StartsWith(count.ToString()), "Every count strategy must publish the final count.");
                }
            });
            Audit("reentrant navigation stops an obsolete append immediately", () => {
                var model = Model(); model.SearchText = "item"; var target = FileAt("reentrant/new.txt"); Task? latest = null; int oldAdds = 0;
                model.Items.CollectionChanged += (_, e) => {
                    if (e.Action is not (NotifyCollectionChangedAction.Add or NotifyCollectionChangedAction.Reset) || model.Items.Count == 0 || !model.Items[0].FullPath.StartsWith(folder + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase)) return;
                    ++oldAdds;
                    latest ??= model.NavigateToDirectoryAsync(Path.GetDirectoryName(target)!);
                };
                Run(model.NavigateToDirectoryAsync(folder)); Assert(latest != null, "The collection observer must start a newer navigation."); Run(latest!);
                Assert(oldAdds == 1 && model.Items.Count == 1 && model.Items[0].FullPath == target, "A canceled append must stop before adding further old rows or overwriting the latest list.");
            });
            Audit("native window movement pauses publication and latest navigation wins", () => {
                // Ready prefetch removes directory-I/O timing from the movement assertion.
                // Drain Dispatcher work to the gate instead of waiting for a flag set AFTER it.
                void Prime(string path) {
                    var type = typeof(FileSystemService).Assembly.GetType("FastExplorer.Services.StartupDirectoryPrefetch")!;
                    var shared = type.GetProperty("Shared", Static)!.GetValue(null)!;
                    Invoke(type, "Prepare", shared, null, path, true);
                    var pending = (System.Collections.IDictionary)type.GetField("_pending", Private)!.GetValue(shared)!;
                    Assert(pending.Count == 1, "Movement test must prepare exactly one directory.");
                    foreach (Task task in pending.Values) Run(task);
                }
                var model = Model(); using var host = new HwndSource(new HwndSourceParameters("Movement regression") { Width = 50, Height = 50 });
                host.AddHook((IntPtr h, int message, IntPtr w, IntPtr l, ref bool handled) => { Invoke(Gate, "ProcessWindowMessage", null, message); return IntPtr.Zero; });
                Prime(folder);
                SendMessage(host.Handle, 0x231, IntPtr.Zero, IntPtr.Zero);
                try {
                    var first = model.NavigateToDirectoryAsync(folder);
                    Dispatcher.CurrentDispatcher.Invoke(() => { }, DispatcherPriority.SystemIdle);
                    Assert((bool)Gate.GetProperty("IsActive", Static)!.GetValue(null)! && !first.IsCompleted && model.CurrentPath == folder && model.Items.Count == 0 && model.Loads == 0,
                        "Ready rows must wait at the active movement gate; tags must follow publication.");
                    var newPath = FileAt("latest/new.txt"); Prime(Path.GetDirectoryName(newPath)!);
                    var latest = model.NavigateToDirectoryAsync(Path.GetDirectoryName(newPath)!);
                    Dispatcher.CurrentDispatcher.Invoke(() => { }, DispatcherPriority.SystemIdle);
                    Assert(!latest.IsCompleted && model.Items.Count == 0, "Latest ready snapshot must also wait for movement to finish.");
                    SendMessage(host.Handle, 0x232, IntPtr.Zero, IntPtr.Zero); Run(Task.WhenAll(first, latest));
                    Assert(model.Items.Count == 1 && model.Items[0].FullPath == newPath, $"Movement must publish latest only: count {model.Items.Count}, path {model.CurrentPath}, rows {string.Join(",", model.Items.Take(3).Select(i => i.FullPath))}.");
                } finally { SendMessage(host.Handle, 0x232, IntPtr.Zero, IntPtr.Zero); }
            });
            Audit("icon publication also waits for window movement", () => {
                Move(true); SetDecoder((_, size) => Solid(size, 123)); var icon = FileIcon(new FileSystemItem { FullPath = FileAt("movement/icon.exe"), Extension = ".exe" });
                Run(IconIdle()); Pump(); Assert(Blue(icon) != 123, "Bitmap publication must pause during movement."); Move(false); Until(() => Blue(icon) == 123);
            });
            Audit("recent metadata yields and completion order cannot reorder history", () => {
                var model = Model(); string a = FileAt("recent/a.txt"), b = FileAt("recent/b.txt"); using var release = new ManualResetEventSlim(); bool input = true;
                typeof(ExplorerViewModel).GetProperty("RecentFileMetadataReader", Private)!.SetValue(model, (Func<string, FileSystemItem>)(p => { input &= InputGate(); if (p == a) release.Wait(TimeSpan.FromSeconds(5)); return new FileSystemItem { FullPath = p, Name = Path.GetFileName(p), Size = 4 }; }));
                var first = model.AddToRecentFilesAsync(a); var second = model.AddToRecentFilesAsync(b); Run(second); release.Set(); Run(first);
                var recent = (List<FileSystemItem>)typeof(ExplorerViewModel).GetField("_recentFiles", Private)!.GetValue(model)!;
                Assert(input && recent.Count == 2 && recent[0].FullPath == b, $"History must keep invocation order: input {input}, count {recent.Count}, paths {string.Join(",", recent.Select(i => i.FullPath))}.");
                Run(model.AddToRecentFilesAsync(b)); Assert(recent.Count == 2, "Repeated paths must not create duplicate history.");
            });
            Audit("shortcut work is STA, tracked, captured, and does not overwrite collisions", () => {
                var model = Model(); var target = FileAt("shortcut/target with spaces.txt"); var parent = Path.Combine(Root, "links"); Directory.CreateDirectory(parent); FileAt("links/sample.lnk", "existing"); Directory.CreateDirectory(Path.Combine(parent, "sample (1).lnk"));
                int thread = ui; bool sta = false, input = false, tracked = false;
                typeof(ExplorerViewModel).GetProperty("ShortcutCreatorOverride", Private)!.SetValue(model, (Action<string, string>)((stage, path) => { thread = Environment.CurrentManagedThreadId; sta = Thread.CurrentThread.GetApartmentState() == ApartmentState.STA; tracked = (bool)typeof(FileSystemService).Assembly.GetType("FastExplorer.Services.BackgroundFileWork")!.GetProperty("IsRunning", Static)!.GetValue(null)!; input = InputGate(); File.WriteAllText(stage, path); }));
                var task = (Task<string?>)Invoke(typeof(ExplorerViewModel), "CreateShortcutInFolderAsync", model, parent, target, "sample.lnk", false)!; model.CurrentPath = Root; Run(task);
                Assert(thread != ui && sta && input && tracked, "Shortcut shell and I/O work must run on a tracked non-UI STA.");
                Assert(task.Result == Path.Combine(parent, "sample (2).lnk") && File.ReadAllText(Path.Combine(parent, "sample.lnk")) == "existing", "Captured destinations and file/directory collisions must be preserved.");
                Assert(!Directory.EnumerateFiles(parent, ".fastexplorer-*").Any(), "Owned staging files must be cleaned.");
                typeof(ExplorerViewModel).GetProperty("ShortcutCreatorOverride", Private)!.SetValue(model, (Action<string, string>)((stage, path) => { File.WriteAllText(stage, path); File.WriteAllText(Path.Combine(parent, "race.lnk"), "unrelated"); }));
                var race = (Task<string?>)Invoke(typeof(ExplorerViewModel), "CreateShortcutInFolderAsync", model, parent, target, "race.lnk", false)!;
                try { Run(race); Assert(false, "A raced destination must reject publication."); } catch (IOException) { }
                Assert(File.ReadAllText(Path.Combine(parent, "race.lnk")) == "unrelated" && !Directory.EnumerateFiles(parent, ".fastexplorer-*").Any(), "Publication must preserve raced files and clean staging.");
            });
            Audit("stale recent metadata and closed tabs cannot publish", () => {
                var model = Model(); string path = FileAt("recent generations/item.txt"); using var entered = new ManualResetEventSlim(); using var release = new ManualResetEventSlim(); int calls = 0;
                typeof(ExplorerViewModel).GetProperty("RecentFileMetadataReader", Private)!.SetValue(model, (Func<string, FileSystemItem>)(p => { int call = Interlocked.Increment(ref calls); if (call == 1) { entered.Set(); release.Wait(TimeSpan.FromSeconds(5)); } return new FileSystemItem { FullPath = p, Name = call == 1 ? "old" : "current", Size = 4 }; }));
                var first = model.AddToRecentFilesAsync(path); Until(() => entered.IsSet); Run(model.AddToRecentFilesAsync(path)); release.Set(); Run(first);
                var recent = (List<FileSystemItem>)typeof(ExplorerViewModel).GetField("_recentFiles", Private)!.GetValue(model)!;
                Assert(recent.Count == 1 && recent[0].Name == "current", "An older completion must not replace newer metadata for the same path.");
                var closed = Model(); entered.Reset(); release.Reset();
                typeof(ExplorerViewModel).GetProperty("RecentFileMetadataReader", Private)!.SetValue(closed, (Func<string, FileSystemItem>)(p => { entered.Set(); release.Wait(TimeSpan.FromSeconds(5)); return new FileSystemItem { FullPath = p, Size = 4 }; }));
                var pending = closed.AddToRecentFilesAsync(path); Until(() => entered.IsSet); Invoke(typeof(ExplorerViewModel), "CleanupTabResources", closed); release.Set(); Run(pending);
                Assert(((List<FileSystemItem>)typeof(ExplorerViewModel).GetField("_recentFiles", Private)!.GetValue(closed)!).Count == 0, "A closed tab must discard late metadata.");
            });
            Audit("real shortcuts and quoted paste preserve their targets", () => {
                var model = Model(); string target = FileAt("native links/target with spaces.txt"), parent = Path.Combine(Root, "native paste"); Directory.CreateDirectory(parent);
                var create = (Task<string?>)Invoke(typeof(ExplorerViewModel), "CreateShortcutInFolderAsync", model, parent, target, null, false)!; Run(create);
                var resolver = typeof(FileSystemService).Assembly.GetType("FastExplorer.Helpers.ShellLinkResolver")!;
                var resolve = Task.Run(() => Invoke(resolver, "TryResolveTargetPath", null, create.Result)); Run(resolve);
                Assert(string.Equals((string?)resolve.Result, target, StringComparison.OrdinalIgnoreCase), $"Native shortcut must resolve: link {create.Result}, target {target}, resolved {resolve.Result}.");
                var paste = (Task<int>)Invoke(typeof(ExplorerViewModel), "PasteShortcutDataAsync", model, parent, new[] { create.Result!, create.Result! }, null)!; Run(paste); Assert(paste.Result == 1, "Duplicate file drops must copy one link.");
                paste = (Task<int>)Invoke(typeof(ExplorerViewModel), "PasteShortcutDataAsync", model, parent, Array.Empty<string>(), "\"" + target + "\"")!; Run(paste); Assert(paste.Result == 1, "A quoted path containing spaces must create one link.");
                typeof(ExplorerViewModel).GetProperty("StartMenuDirectoryOverride", Private)!.SetValue(model, Path.Combine(Root, "isolated start menu")); var pin = model.PinToStartMenuAsync(target); Run(pin); Assert(pin.Result && Directory.EnumerateFiles(Path.Combine(Root, "isolated start menu"), "*.lnk").Count() == 1, "Pin must operate in the isolated destination.");
            });
            Assert(userBytes == null ? !File.Exists(userPath) : File.ReadAllBytes(userPath).SequenceEqual(userBytes) && File.GetLastWriteTimeUtc(userPath) == userTime, "User settings must remain untouched.");
            Console.WriteLine($"{audits - failures}/{audits} audits; {assertions} assertions; {failures} failures.");
            return failures == 0 ? 0 : 1;
        }
        finally
        {
            Move(false); SetDecoder(null);
            foreach (var model in Models) Invoke(typeof(ExplorerViewModel), "CleanupTabResources", model);
            Run(IconIdle()); app.Shutdown();
            if (Path.GetDirectoryName(Path.GetFullPath(Root)) != Path.TrimEndingDirectorySeparator(Path.GetTempPath())) throw new InvalidOperationException("Unexpected cleanup root.");
            Directory.Delete(Root, true);
        }
    }
}

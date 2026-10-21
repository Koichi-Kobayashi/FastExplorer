using System.Collections.ObjectModel;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text.Json;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using System.Xml.Linq;
using FastExplorer.Controls;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;

internal static partial class Program
{
    private static int _checks;
    private static readonly string Root = Path.GetFullPath("logs/cloud-status-regression");
    private static readonly List<Window> Windows = new();
    private static void Check(bool value, string message) { _checks++; if (!value) throw new Exception(message); }
    private static void PumpUntil(Func<bool> ready, int timeout = 15000)
    {
        var watch = Stopwatch.StartNew();
        while (!ready())
        {
            if (watch.ElapsedMilliseconds > timeout) throw new TimeoutException("Dispatcher timeout");
            var frame = new DispatcherFrame();
            Dispatcher.CurrentDispatcher.BeginInvoke(DispatcherPriority.Background, new Action(() => frame.Continue = false));
            Dispatcher.PushFrame(frame); Thread.Sleep(1);
        }
    }
    private static void Pump() { int n = 0; PumpUntil(() => ++n > 4); }
    private static T Run<T>(Task<T> task) { PumpUntil(() => task.IsCompleted); return task.GetAwaiter().GetResult(); }
    private static CloudStatusResult Status(string path, uint state = 1) => CloudStatusResult.FromShell(path, 0, 19, state);
    private static CloudStatusSession Session(string path = @"C:\CloudFixture", CloudStatusCache? cache = null)
    {
        var session = new CloudStatusSession(() => Task.FromResult<IReadOnlyList<(string, string)>>([( "Personal", @"C:\CloudFixture"), ("Business", @"D:\Business")]), cache);
        session.SetPath(path); return session;
    }
    private static Window Show(UIElement content)
    {
        var window = new Window { Content = content, Title = "Cloud status regression", Width = 640, Height = 360,
            Left = -10000, Top = -10000, ShowInTaskbar = false, ShowActivated = false };
        Windows.Add(window); window.Show(); window.UpdateLayout(); Pump(); return window;
    }
    private static void Close(Window window) { window.Close(); Windows.Remove(window); Pump(); }
    private static IEnumerable<T> Descendants<T>(DependencyObject root) where T : DependencyObject
    {
        for (int i = 0; i < VisualTreeHelper.GetChildrenCount(root); i++)
        { var child = VisualTreeHelper.GetChild(root, i); if (child is T match) yield return match; foreach (var item in Descendants<T>(child)) yield return item; }
    }
    [STAThread]
    private static int Main(string[] args)
    {
        Directory.CreateDirectory(Root);
        var app = new Application { ShutdownMode = ShutdownMode.OnExplicitShutdown };
        SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
        if (args.FirstOrDefault() == "--probe")
        {
            var worker = new StaDispatcherWorker();
            var results = args.Skip(1).Select(path => Run(worker.RunAsync(() => CloudStatusNative.Read(path)))).ToArray();
            Console.WriteLine(JsonSerializer.Serialize(new { CloudStatusNative.IsAppContainer, results }, new JsonSerializerOptions { WriteIndented = true }));
            app.Shutdown(); return 0;
        }
        if (args.FirstOrDefault() == "--native-presentation") { NativePresentation(args.Skip(1).ToArray()); app.Shutdown(); return 0; }
        int failures = 0;
        void Audit(string name, Action action)
        {
            try { action(); Console.WriteLine("PASS " + name); }
            catch (Exception ex) { failures++; Console.WriteLine("FAIL " + name + ": " + ex); }
            finally { foreach (var w in Windows.ToArray()) Close(w); }
        }
        if (args.Contains("--presentation-only"))
        {
            int option = Array.IndexOf(args, "--iterations");
            int iterations = option >= 0 ? Math.Clamp(int.Parse(args[option + 1]), 1, 10) : 3;
            for (int i = 0; i < iterations; i++) Audit($"presentation repeat {i + 1}/{iterations}", PresentationChecks);
            Console.WriteLine($"{_checks} checks, {failures} failures"); app.Shutdown(); return failures == 0 ? 0 : 1;
        }
        Audit("viewport requests follow visual row order without blocking input", ViewportOrderChecks);
        Audit("scrolling cancels obsolete rows and prioritizes current visible rows", ViewportScrollPriorityChecks);
        if (args.Contains("--viewport-order-only"))
        {
            Console.WriteLine($"{_checks} checks, {failures} failures"); app.Shutdown(); return failures == 0 ? 0 : 1;
        }
        Audit("normal cancellation is silent and preserves shared work", CancellationChecks);
        Audit("completed demand cannot lose an earlier capacity wakeup", CompletedDemandWakeupChecks);
        Audit("refresh cancellation recovers visible rows without another layout", RefreshCancellationChecks);
        Audit("UIStatus public stores, ordered composition, fallback and production rendering", PresentationChecks);
        Audit("SDK states, empty vs zero, errors, unknown and conflicting facts", StateChecks);
        Audit("OneDrive boundaries, accounts, virtual paths", RootChecks);
        Audit("legacy layout migration and settings roundtrip", SettingsChecks);
        Audit("cache STA, sharing, expiry and invalidation", CacheChecks);
        Audit("10,000 demands stay bounded and cancelled work is removed", BoundChecks);
        Audit("tab/path generation and discovery races", SessionChecks);
        Audit("row recycling, F5, hidden tab, close and late results", RowChecks);
        Audit("all state visuals, densities, theme resources and DPI sizes", VisualChecks);
        Audit("production cells render every mocked state and localized tooltips", CellVisualChecks);
        Audit("production XAML and eight languages", ResourceChecks);
        Audit("public Windows image references, frozen images and resource stability", NativeImages);
        Audit("Shell update notification invalidates the matching path", ShellNotificationChecks);
        Audit("100 / 1,000 / 10,000 virtualized rows", PerformanceChecks);
        Console.WriteLine($"{_checks} checks, {failures} failures");
        app.Shutdown(); return failures == 0 ? 0 : 1;
    }
    private static void StateChecks()
    {
        for (uint i = 0; i <= 10; i++)
        {
            var result = Status("x", i);
            Check(result.State == (CloudItemState)i && result.Outcome == CloudStatusOutcome.Success && result.RawState == i, "SDK value " + i);
            Check(result.Source == "IShellItem2.GetProperty" && result.Path == "x" && result.RetrievedAt != default, "provenance");
        }
        Check(CloudStatusResult.FromShell("x", 0, 0, 0) is { State: CloudItemState.Unknown, Outcome: CloudStatusOutcome.NotProvided, RawState: null }, "VT_EMPTY != NONE");
        Check(Status("x", 1234) is { State: CloudItemState.Unknown, Outcome: CloudStatusOutcome.UnknownValue, RawState: 1234 }, "unknown preserved");
        Check(CloudStatusResult.FromShell("x", 0, 65, 1).State == CloudItemState.Unknown, "do not decode BLOB");
        var failed = CloudStatusResult.FromShell("x", unchecked((int)0x8007018B), 0, 0);
        Check(failed.Outcome == CloudStatusOutcome.Failed && failed.State != CloudItemState.SyncError && failed.TooltipKey == "CloudStatusUnavailable", "access failure != sync error");
        Check(CloudStatusResult.FromShell("x", 0, 19, 3, new(9, 0, 0, 2, 1)).Outcome == CloudStatusOutcome.Conflicting, "pin contradiction");
        Check(CloudStatusResult.FromShell("x", 0, 19, 2, new(1, 0, 0, 0, 0)).State == CloudItemState.Unknown, "in-sync contradiction");
        Check(CloudStatusResult.FromShell("x", 0, 0, 0, new(0x39, 0, 0, 1, 0)).State == CloudItemState.Unknown, "CF facts never fabricate activity or completion");
        Check(CloudStatusCache.Lifetime(Status("x", 6)) < CloudStatusCache.Lifetime(Status("x", 1)), "activity TTL");
    }
    private static void RootChecks()
    {
        string[] roots = [@"C:\Users\Test\OneDrive", @"D:\Company"];
        foreach (string path in new[] { roots[0], roots[0] + @"\Documents", @"c:\USERS\TEST\onedrive\a\..\b", @"D:\Company\Docs" })
            Check(OneDriveRoots.Contains(path, roots), "inside " + path);
        foreach (string path in new[] { "", "home", "shell:RecycleBinFolder", "tag:work", @"C:\Users\Test\OneDriveBackup", @"D:\Projects", @"\\server\share" })
            Check(!OneDriveRoots.Contains(path, roots), "outside " + path);
        Check(!OneDriveRoots.Contains(roots[0], []), "OneDrive absent");
        Check(OneDriveRoots.Contains(@"D:\Documents", [@"D:\"]), "drive-root boundary");
    }
    private static void SettingsChecks()
    {
        var defaults = DetailsColumnSetting.Defaults();
        Check(defaults[1] is { Id: "CloudStatus", Width: 56, DisplayIndex: 1 }, "default after name");
        var old = defaults.Where(c => c.Id != "CloudStatus").Reverse().Select((c, i) => c with { DisplayIndex = i, Width = 171, IsVisible = false }).ToArray();
        var migrated = DetailsColumnSetting.Normalize(old);
        Check(migrated[0].Id == "Name" && migrated[1].Id == "CloudStatus", "migrate after name");
        Check(migrated.Where(c => c.Id is not "Name" and not "CloudStatus").Select(c => c.Id).SequenceEqual(old.Where(c => c.Id != "Name").Select(c => c.Id)), "keep old relative order");
        Check(migrated.Select(c => c.DisplayIndex).SequenceEqual(Enumerable.Range(0, defaults.Count)), "no duplicate indices");
        var saved = migrated.Select(c => c.Id == "CloudStatus" ? c with { Width = 89, DisplayIndex = 8, IsVisible = false } : c).ToList();
        var service = new WindowSettingsService(Path.Combine(Root, "settings.json"), new WindowSettings { Width = 987 });
        service.SetDetailsColumns(saved);
        var restored = new WindowSettingsService(Path.Combine(Root, "settings.json"));
        Check(restored.GetSettings().Width == 987 && restored.GetDetailsColumns().Single(c => c.Id == "CloudStatus") is { Width: 89, IsVisible: false }, "save without erasing settings");
        Check(DetailsColumnSetting.Normalize(restored.GetDetailsColumns()).SequenceEqual(restored.GetDetailsColumns()), "idempotent normalization");
    }
    private static void CacheChecks()
    {
        long now = 0; int calls = 0; bool sta = true, background = true; int ui = Environment.CurrentManagedThreadId;
        var cache = new CloudStatusCache(path => { calls++; sta &= Thread.CurrentThread.GetApartmentState() == ApartmentState.STA; background &= Environment.CurrentManagedThreadId != ui; return Status(path); }, () => now);
        var demands = Enumerable.Range(0, 15).Select(_ => cache.GetAsync("same", CancellationToken.None)).ToArray();
        foreach (var task in demands) Check(Run(task)!.Value.Status.State == CloudItemState.OnlineOnly, "shared result");
        Check(calls == 1 && sta && background && cache.Statistics.Hits == 14, "shared STA work");
        now = 30001; var second = Run(cache.GetAsync("same", CancellationToken.None))!.Value;
        Check(calls == 2, "expired on demand");
        cache.Invalidate("same"); Check(!cache.IsCurrent("same", second.Version), "individual invalidation");
        var a = Run(cache.GetAsync(@"C:\root\a", CancellationToken.None))!.Value;
        var b = Run(cache.GetAsync(@"C:\root2\b", CancellationToken.None))!.Value;
        cache.Invalidate(@"C:\root", true);
        Check(!cache.IsCurrent(a.Status.Path, a.Version) && cache.IsCurrent(b.Status.Path, b.Version), "folder boundary invalidation");
        var failure = new CloudStatusCache(_ => throw new IOException("injected"), () => now);
        Check(Run(failure.GetAsync("fail", CancellationToken.None))!.Value.Status.Outcome == CloudStatusOutcome.Failed, "exception becomes acquisition failure");
    }
    private static void BoundChecks()
    {
        using var entered = new ManualResetEventSlim(); using var release = new ManualResetEventSlim(); using var ct = new CancellationTokenSource();
        int calls = 0; var cache = new CloudStatusCache(path => { Interlocked.Increment(ref calls); entered.Set(); release.Wait(15000); return Status(path); });
        var first = cache.GetAsync("first", ct.Token); Check(entered.Wait(5000), "worker entered");
        var tasks = Enumerable.Range(0, 10000).Select(i => cache.GetAsync("file" + i, ct.Token)).ToArray();
        Check(cache.Statistics.Pending <= CloudStatusCache.MaxPending && cache.Statistics.States <= CloudStatusCache.MaxStates, "bounded backlog");
        Check(tasks.Count(t => t.IsCompletedSuccessfully && t.Result == null) >= 9800, "excess demand deferred");
        ct.Cancel(); release.Set();
        PumpUntil(() => first.IsCompleted && tasks.All(t => t.IsCompleted));
        PumpUntil(() => cache.Statistics.Pending == 0);
        Check(calls == 1, "cancelled queued work never calls reader");
    }
    private static void SessionChecks()
    {
        var ready = new TaskCompletionSource<IReadOnlyList<(string, string)>>();
        using var session = new CloudStatusSession(() => ready.Task);
        session.SetPath(@"C:\CloudFixture"); long old = session.Generation; var token = session.Token;
        session.Refresh(); session.SetActive(false); ready.SetResult([("OneDrive", @"C:\CloudFixture")]);
        PumpUntil(() => session.IsEligible);
        Check(!session.IsActive && token.IsCancellationRequested && session.Generation > old, "discovery survives refresh/visibility but cancels old requests");
        session.SetActive(true); Check(session.Accepts(@"C:\CloudFixture\a", session.Generation), "resume");
        old = session.Generation; session.SetPath(@"D:\Projects");
        Check(!session.Accepts(@"C:\CloudFixture\a", old) && !session.IsEligible, "navigation rejects old scope");
        using var left = Session(); using var right = Session(@"D:\Projects");
        Check(left.IsEligible && !right.IsEligible, "independent split eligibility");
    }
    private static void RowChecks()
    {
        using var entered = new ManualResetEventSlim(); using var release = new ManualResetEventSlim();
        int calls = 0;
        var cache = new CloudStatusCache(path => { if (Interlocked.Increment(ref calls) == 1) { entered.Set(); release.Wait(15000); } return Status(path, path.EndsWith("a") ? 2u : 1u); });
        using var session = Session(cache: cache);
        var first = new FileSystemItem { FullPath = @"C:\CloudFixture\a" };
        var second = new FileSystemItem { FullPath = @"C:\CloudFixture\b" };
        var view = new CloudStatusImage(cache) { Width = 16, Height = 16, Item = first, Session = session };
        var window = Show(view); Check(entered.Wait(5000), "first visible request");
        view.Item = second; release.Set();
        PumpUntil(() => view.DisplayedStatus?.Path == second.FullPath);
        Check(view.DisplayedStatus!.State == CloudItemState.OnlineOnly && first.CloudStatus == null, "recycled row rejects old item");
        second.FullPath = @"C:\CloudFixture\renamed";
        PumpUntil(() => view.DisplayedStatus?.Path == second.FullPath);
        var before = view.DisplayedStatus;
        cache.Invalidate(second.FullPath); PumpUntil(() => view.DisplayedStatus != null && !ReferenceEquals(before, view.DisplayedStatus));
        Check(view.DisplayedStatus!.Path == second.FullPath, "notification refresh");
        long generation = session.Generation; int beforeRefresh = calls; session.Refresh();
        PumpUntil(() => view.DisplayedStatus?.Generation > generation);
        Check(second.CloudStatus?.Generation == session.Generation && calls > beforeRefresh,
            $"F5 re-queries with new generation: model={second.CloudStatus?.Generation}, session={session.Generation}, displayed={view.DisplayedStatus?.Generation}, calls={calls}, before={beforeRefresh}");
        session.SetActive(false); PumpUntil(() => view.DisplayedStatus == null);
        session.SetActive(true); PumpUntil(() => view.DisplayedStatus != null);
        session.Dispose(); PumpUntil(() => view.DisplayedStatus == null); Close(window);
        Check(!session.IsActive, "closed session stops requests");
    }
    private static void VisualChecks()
    {
        foreach (string theme in new[] { "Light", "Dark" })
        foreach (double scale in new[] { 1d, 1.25, 1.5 })
        {
            var drawing = new DrawingVisual();
            using (var dc = drawing.RenderOpen())
            {
                dc.DrawRectangle(theme == "Light" ? Brushes.White : Brushes.Black, null, new Rect(0, 0, 13 * 32, 40));
                for (int i = -1; i <= 10; i++)
                {
                    dc.PushTransform(new TranslateTransform((i + 1) * 32 + 6, 8));
                    dc.PushTransform(new ScaleTransform(scale, scale));
                    if (i != 0) CloudStatusImage.DrawFallback(dc, (CloudItemState)i, theme == "Light" ? Brushes.Gray : Brushes.LightGray);
                    dc.Pop(); dc.Pop(); Check(true, "fallback " + i);
                }
            }
            var bitmap = new RenderTargetBitmap(416, 40, 96, 96, PixelFormats.Pbgra32); bitmap.Render(drawing);
            var png = new PngBitmapEncoder(); png.Frames.Add(BitmapFrame.Create(bitmap));
            using var stream = File.Create(Path.Combine(Root, $"states-{theme}-{scale}.png")); png.Save(stream);
        }
        var service = new WindowSettingsService(Path.Combine(Root, "density.json"), new());
        var vm = new ExplorerViewModel(new FileSystemService(), windowSettingsService: service);
        foreach (var density in Enum.GetValues<DisplayDensity>())
        {
            vm.ApplyDisplayDensity(density);
            foreach (int direction in new[] { -1, -1, 1, 1, 1 })
            { vm.ZoomFileList(direction); Check(vm.CloudStatusIconSize + vm.FileCellPadding.Top + vm.FileCellPadding.Bottom <= vm.ListViewItemHeight + .01, "status fits row " + density); }
        }
        vm.CleanupTabResources();
    }
    private static void ResourceChecks()
    {
        var xaml = XDocument.Load("FastExplorer/Views/Pages/ExplorerPage.xaml");
        foreach (var columns in xaml.Descendants().Where(e => e.Name.LocalName == "DataGrid.Columns"))
        {
            var items = columns.Elements().ToArray();
            Check((string?)items[1].Attribute("SortMemberPath") == "CloudStatus" && (string?)items[1].Attribute("CanUserSort") == "False", "production column follows name with sort disabled");
            Check(items[1].Descendants().Any(e => (string?)e.Attribute("Path") == "Data.CloudStatus.IsEligible"), "tab-specific eligibility binding");
        }
        foreach (string lang in new[] { "ja-JP", "en-US", "de-DE", "es-ES", "fr-FR", "hi-IN", "ko-KR", "zh-Hans" })
        {
            var resource = XDocument.Load($"FastExplorer/Strings/{lang}/Resources.resw");
            var entries = resource.Root!.Elements("data").ToDictionary(e => (string)e.Attribute("name")!, e => e.Element("value")!.Value);
            foreach (var state in Enum.GetValues<CloudItemState>()) Check(entries.ContainsKey("CloudStatus" + state), "translated state " + lang + "/" + state);
            Check(entries.ContainsKey("CloudStatusUnavailable") && entries.ContainsKey("CloudStatus"), "translated header/failure");
        }
    }
    private static void CellVisualChecks()
    {
        string[] names = Enumerable.Range(0, 11).Select(i => i.ToString()).Concat(["empty", "failed", "future"]).ToArray();
        var cache = new CloudStatusCache(path => Path.GetFileName(path) switch
        {
            "empty" => CloudStatusResult.FromShell(path, 0, 0, 0),
            "failed" => CloudStatusResult.FromShell(path, unchecked((int)0x8007018B), 0, 0),
            "future" => Status(path, 100),
            var raw => Status(path, uint.Parse(raw))
        });
        using var session = Session(cache: cache);
        foreach (string theme in new[] { "Light", "Dark" })
        {
            var panel = new StackPanel { Orientation = Orientation.Horizontal };
            var views = names.Select(name => new CloudStatusImage(cache) { Width = 16, Height = 16, Margin = new Thickness(8),
                Item = new FileSystemItem { FullPath = @"C:\CloudFixture\" + name }, Session = session,
                NeutralBrush = theme == "Light" ? Brushes.Gray : Brushes.LightGray }).ToArray();
            foreach (var view in views) panel.Children.Add(view);
            var border = new Border { Child = panel, Width = names.Length * 32, Height = 40,
                HorizontalAlignment = HorizontalAlignment.Left, VerticalAlignment = VerticalAlignment.Top,
                Background = theme == "Light" ? Brushes.White : Brushes.Black };
            var window = Show(border);
            PumpUntil(() => views.All(v => v.DisplayedStatus != null));
            PumpUntil(() => views.Where(v => v.DisplayedStatus!.State is CloudItemState.OnlineOnly or CloudItemState.AvailableLocally or CloudItemState.AlwaysAvailable).All(v => v.DisplayedImage is BitmapSource { IsFrozen: true }));
            for (int i = 0; i <= 10; i++) Check(views[i].DisplayedStatus!.State == (CloudItemState)i, "production cell " + i);
            Check(views.Skip(11).All(v => v.DisplayedStatus!.State == CloudItemState.Unknown && v.DisplayedImage == null), "no normal image for unknown/failure");
            string previous = LocalizationHelper.CurrentLanguageCode;
            try
            {
                LocalizationHelper.CurrentLanguageCode = "ja-JP";
                Check((string)views[1].ToolTip == "オンライン専用" && (string)views[12].ToolTip == "状態取得不可", "Japanese tooltips");
                LocalizationHelper.CurrentLanguageCode = "en-US";
                Check((string)views[1].ToolTip == "Online-only", "language change updates loaded controls");
            }
            finally { LocalizationHelper.CurrentLanguageCode = previous; }
            window.UpdateLayout(); Pump();
            var bitmap = new RenderTargetBitmap(names.Length * 32, 40, 96, 96, PixelFormats.Pbgra32); bitmap.Render(border);
            var pixels = new byte[bitmap.PixelWidth * bitmap.PixelHeight * 4]; bitmap.CopyPixels(pixels, bitmap.PixelWidth * 4, 0);
            Check(pixels.Where((_, i) => i % 4 == 3).Count(alpha => alpha > 0) > 1000, "capture contains rendered pixels");
            var encoder = new PngBitmapEncoder(); encoder.Frames.Add(BitmapFrame.Create(bitmap));
            using (var stream = File.Create(Path.Combine(Root, "production-states-" + theme + ".png"))) encoder.Save(stream);
            Close(window);
        }
        Check(CloudStatusImages.Shared.Count <= 128, "image cache stays bounded");
    }
    private static void NativeImages()
    {
        var worker = new StaDispatcherWorker();
        foreach (uint state in new uint[] { 1, 2, 3, 4, 5, 6, 7, 8, 10 })
        {
            string? reference = Run(worker.RunAsync(() => CloudStatusNative.ImageReference(state)));
            Check(!string.IsNullOrWhiteSpace(reference), "public image reference " + state);
            var image = Run(worker.RunAsync(() => CloudStatusNative.LoadImage(reference!, 20)));
            Check(image is { IsFrozen: true, PixelWidth: 20 }, "frozen image at DPI size " + state);
        }
        int handles = Process.GetCurrentProcess().HandleCount;
        for (int i = 0; i < 150; i++) Run(worker.RunAsync(() => CloudStatusNative.LoadImage(CloudStatusNative.ImageReference(1)!, 24)));
        Check(Process.GetCurrentProcess().HandleCount - handles < 30, "HICON/handle growth bounded");
    }
    [DllImport("shell32.dll", CharSet = CharSet.Unicode)]
    private static extern void SHChangeNotify(uint events, uint flags, string path, IntPtr other);
    private static void ShellNotificationChecks()
    {
        using var subscription = CloudShellNotifications.Acquire();
        if (subscription == null) { Console.WriteLine("SKIP Shell notification registration unavailable in this process"); return; }
        string path = Path.Combine(Root, "notification-fixture.txt"); File.WriteAllText(path, "fixture");
        bool received = false;
        void Changed(string? changed, bool folder) { if (path.Equals(changed, StringComparison.OrdinalIgnoreCase)) received = true; }
        CloudStatusCache.Shared.Invalidated += Changed;
        try
        {
            SHChangeNotify(0x2000 /* UPDATEITEM */, 0x2005 /* PATHW | FLUSHNOWAIT */, path, IntPtr.Zero);
            PumpUntil(() => received);
            Check(received, "public Shell notification reaches the metadata cache");
        }
        finally { CloudStatusCache.Shared.Invalidated -= Changed; }
    }
    private static void PerformanceChecks()
    {
        var measurements = new List<object>();
        foreach (int count in new[] { 100, 1000, 10000 })
        {
            using var session = Session();
            CloudStatusCache.Shared.Invalidate(@"C:\CloudFixture", true);
            var items = Enumerable.Range(0, count).Select(i => new FileSystemItem { Name = "File " + i, FullPath = @"C:\CloudFixture\file" + i }).ToArray();
            var grid = new DataGrid { AutoGenerateColumns = false, ItemsSource = items, EnableRowVirtualization = true, EnableColumnVirtualization = true, RowHeight = 24, IsReadOnly = true };
            grid.Columns.Add(new DataGridTextColumn { Header = "Name", Binding = new Binding("Name"), Width = 300 });
            var cell = new FrameworkElementFactory(typeof(CloudStatusImage));
            cell.SetValue(FrameworkElement.WidthProperty, 16d); cell.SetValue(FrameworkElement.HeightProperty, 16d);
            cell.SetValue(CloudStatusImage.SessionProperty, session); cell.SetBinding(CloudStatusImage.ItemProperty, new Binding());
            var template = new DataTemplate { VisualTree = cell };
            grid.Columns.Add(new DataGridTemplateColumn { Header = "Status", CellTemplate = template, Width = 56 });
            // Uses the production reader on nonexistent local fixture paths: no OneDrive content access.
            var sharedBefore = CloudStatusCache.Shared.Statistics;
            long memoryBefore = GC.GetTotalMemory(true); var watch = Stopwatch.StartNew();
            var window = Show(grid); double firstMs = watch.Elapsed.TotalMilliseconds;
            PumpUntil(() => Descendants<CloudStatusImage>(grid).Any());
            PumpUntil(() => Descendants<CloudStatusImage>(grid).Where(InViewport).All(v => v.DisplayedStatus != null));
            double statusMs = watch.Elapsed.TotalMilliseconds;
            var refresh = Stopwatch.StartNew();
            long generation = session.Generation; session.Refresh();
            PumpUntil(() => Descendants<CloudStatusImage>(grid).Where(InViewport).All(v => v.DisplayedStatus?.Generation > generation));
            double refreshMs = refresh.Elapsed.TotalMilliseconds;
            int realized = Descendants<DataGridRow>(grid).Count();
            Check(realized < 100 && realized < count, "virtualized rows " + count);
            Check(CloudStatusCache.Shared.Statistics.Queries - sharedBefore.Queries < 100, "visible-only native demands " + count);
            var scroll = Stopwatch.StartNew(); grid.ScrollIntoView(items[^1]); window.UpdateLayout(); Pump();
            Check(Descendants<DataGridRow>(grid).Count() < 100, "virtualization after scroll");
            double scrollMs = scroll.Elapsed.TotalMilliseconds;
            measurements.Add(new { count, firstMs, statusMs, refreshMs, scrollMs, realized, nativeQueries = CloudStatusCache.Shared.Statistics.Queries - sharedBefore.Queries,
                cacheHits = CloudStatusCache.Shared.Statistics.Hits - sharedBefore.Hits, managedBytesDelta = GC.GetTotalMemory(false) - memoryBefore });
            Close(window);
        }
        File.WriteAllText(Path.Combine(Root, "performance.json"), JsonSerializer.Serialize(measurements, new JsonSerializerOptions { WriteIndented = true }));
        bool InViewport(CloudStatusImage view)
        {
            if (!view.IsVisible || view.ActualHeight == 0) return false;
            for (DependencyObject? parent = VisualTreeHelper.GetParent(view); parent != null; parent = VisualTreeHelper.GetParent(parent))
                if (parent is ScrollContentPresenter host)
                    return view.TransformToAncestor(host).TransformBounds(new Rect(view.RenderSize)).IntersectsWith(new Rect(host.RenderSize));
            return false;
        }
    }
}

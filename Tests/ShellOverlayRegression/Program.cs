using FastExplorer.Controls;
using FastExplorer.Helpers.Converter;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;

internal static class Program
{
    private static int _checks;
    private static readonly List<Window> Windows = new();
    private static readonly string Root = Path.Combine(Path.GetTempPath(), "FastExplorer-overlay-" + Guid.NewGuid());
    private static void Check(bool condition, string description) { _checks++; if (!condition) throw new Exception(description); }
    private static void PumpUntil(Func<bool> ready, int timeout = 10000)
    {
        var clock = Stopwatch.StartNew();
        while (!ready())
        {
            if (clock.ElapsedMilliseconds > timeout) throw new TimeoutException("Dispatcher test timed out");
            var frame = new DispatcherFrame();
            Dispatcher.CurrentDispatcher.BeginInvoke(DispatcherPriority.Background, new Action(() => frame.Continue = false));
            Dispatcher.PushFrame(frame); Thread.Sleep(1);
        }
    }
    private static T Run<T>(Task<T> task) { PumpUntil(() => task.IsCompleted); return task.GetAwaiter().GetResult(); }
    private static void Run(Task task) { PumpUntil(() => task.IsCompleted); task.GetAwaiter().GetResult(); }
    private static void Delay(int ms) { var until = Environment.TickCount64 + ms; PumpUntil(() => Environment.TickCount64 >= until, ms + 5000); }
    private static BitmapSource Pixel(byte red)
    {
        var source = BitmapSource.Create(1, 1, 96, 96, PixelFormats.Pbgra32, null, new byte[] { 0, 0, red, 255 }, 4);
        source.Freeze(); return source;
    }
    private static FileSystemItem Item(string path) => new() { Name = Path.GetFileName(path), FullPath = path, Extension = Path.GetExtension(path) };
    private static Window Show(UIElement content, string title = "Shell overlay regression")
    {
        var window = new Window { Content = content, Width = 600, Height = 400, Title = title, ShowInTaskbar = false };
        Windows.Add(window); window.Show(); window.UpdateLayout(); return window;
    }
    private static void Close(Window window) { window.Close(); Windows.Remove(window); Delay(20); }

    [STAThread]
    private static int Main(string[] args)
    {
        if (args.FirstOrDefault() == "--fake-overlay-worker") return RegisteredOverlayChecks.FakeWorker(args);
        Directory.CreateDirectory(Root);
        var app = new Application { ShutdownMode = ShutdownMode.OnExplicitShutdown };
        SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
        try
        {
            if (args.FirstOrDefault() == "--probe") return Probe(args[1], args.Length > 2 ? args[2] : null);
            if (args.FirstOrDefault() == "--registered-probe")
            {
                using var client = new IsolatedShellOverlay.Client();
                var worker = new StaDispatcherWorker();
                foreach (string path in args.Skip(1))
                {
                    var clock = Stopwatch.StartNew();
                    var descriptor = Run(worker.RunAsync(() => client.Query(path)));
                    Console.WriteLine($"REGISTERED_PROBE path={path}; success={descriptor.Success}; base={descriptor.BaseIndex}; slot={descriptor.OverlaySlot}; provider={descriptor.ProviderKey}; badge={descriptor.Badge?.PixelWidth}; elapsedMs={clock.ElapsedMilliseconds}");
                    foreach (int size in new[] { 16, 32, 48, 64, 128, 256 })
                    {
                        var result = Run(ShellOverlayCache.Shared.GetAsync(path, size, 144, default));
                        Check(result.Success, "real isolated path query must succeed");
                        if (result.OverlaySlot != 0) Check(result.Image?.PixelWidth == size, "real isolated render must return the requested physical size");
                        Console.WriteLine($"REGISTERED_RENDER pixels={size}; success={result.Success}; image={result.Image?.PixelWidth}");
                    }
                }
                return 0;
            }
            int failures = 0;
            void Audit(string name, Action test)
            {
                try { test(); Console.WriteLine("PASS " + name); }
                catch (Exception ex) { failures++; Console.WriteLine("FAIL " + name + ": " + ex); }
                finally { foreach (var window in Windows.ToArray()) Close(window); }
            }
            if (args.Contains("--shutdown-only"))
            {
                Audit("pipe shutdown ownership and pending IO", () => OverlayShutdownChecks.Run(Check));
                Audit("WPF UIA client requests after dispatcher shutdown", () => AutomationShutdownChecks.Run(Check));
                Console.WriteLine($"Shutdown assertions: {_checks}; failures: {failures}");
                return failures == 0 ? 0 : 1;
            }
            Audit("pipe shutdown ownership and pending IO", () => OverlayShutdownChecks.Run(Check));
            Audit("WPF UIA client requests after dispatcher shutdown", () => AutomationShutdownChecks.Run(Check));
            Audit("registered handlers beyond 15, HRESULTs, priority and ownership", () => RegisteredOverlayChecks.Providers(Check));
            Audit("custom composition, DPI and provider image cache separation", () => RegisteredOverlayChecks.Drawing(Check, Run));
            Audit("isolated worker crash, timeout, quarantine and restart limit", () => RegisteredOverlayChecks.Isolation(Check));
            Audit("Shell packed indices and failure vs zero", () =>
            {
                Check(ShellOverlayNative.Unpack(unchecked((int)0x02000123)) == (0x123, 2), "base index and overlay slot must be separated");
                Check(ShellOverlayNative.Unpack(0) == (0, 0), "base image zero is valid");
                var zero = new ShellOverlayNative.Descriptor(true, 0, 0, null);
                Check(zero.Success && !default(ShellOverlayNative.Descriptor).Success, "no overlay must not be an API failure");
            });
            Audit("same extension, shared query/images, separate paths, STA", () =>
            {
                int calls = 0, renders = 0; bool sta = true, background = true; int ui = Environment.CurrentManagedThreadId;
                var cache = new ShellOverlayCache(path => { Interlocked.Increment(ref calls); sta &= Thread.CurrentThread.GetApartmentState() == ApartmentState.STA; background &= Environment.CurrentManagedThreadId != ui; Thread.Sleep(15); return new(true, 0, path.EndsWith("none.cs") ? 0 : path.EndsWith("changed.cs") ? 3 : 2, null); },
                    (_, _) => { Interlocked.Increment(ref renders); return Pixel(100); });
                var shared = Enumerable.Range(0, 20).Select(_ => cache.GetAsync("C:\\repo\\clean.cs", 32, 96, default)).ToArray();
                Run(Task.WhenAll(shared));
                Check(calls == 1 && renders == 1, "same path work and composite must be shared");
                Check(Run(cache.GetAsync("C:\\repo\\changed.cs", 32, 96, default)).OverlaySlot == 3, "same extension can have another overlay");
                Check(Run(cache.GetAsync("C:\\repo\\none.cs", 32, 96, default)).Image == null, "zero must keep the ordinary image");
                Run(cache.GetAsync("C:\\repo\\another.cs", 32, 96, default));
                Check(calls == 4 && renders == 2, "composites shared by base/slot/size, never by extension status");
                Run(cache.GetAsync("C:\\repo\\Clean.cs", 32, 96, default));
                Check(calls == 5, "case-sensitive identities must not alias");
                Check(sta && background, "native work must stay on initialized background STA");
            });
            Audit("negative/failure TTL, invalidation, DPI and sizes", () =>
            {
                long now = 0; int calls = 0;
                var cache = new ShellOverlayCache(path => { calls++; return new(path != "fail", 0, path == "zero" ? 0 : 2, null); }, (_, _) => Pixel(110), () => now);
                var first = Run(cache.GetAsync("zero", 32, 96, default));
                Run(cache.GetAsync("zero", 32, 96, default)); Check(calls == 1, "zero must not busy-poll");
                now = 5001; Run(cache.GetAsync("zero", 32, 96, default)); Check(calls == 2, "zero must expire");
                Check(!Run(cache.GetAsync("fail", 32, 96, default)).Success, "failure must be recorded separately");
                now += 1999; Run(cache.GetAsync("fail", 32, 96, default)); Check(calls == 3, "failure has bounded retry");
                now += 2; Run(cache.GetAsync("fail", 32, 96, default)); Check(calls == 4, "failure can recover after TTL");
                foreach (int size in new[] { 16, 20, 24, 32, 48, 64, 96, 128, 192, 256 })
                { var result = Run(cache.GetAsync("C:\\repo\\x", size, 144, default)); Check(result.Image?.PixelWidth == size && result.Image.IsFrozen, "physical pixels and frozen images"); }
                int previous = calls; cache.InvalidateFolder("C:\\repo"); Run(cache.GetAsync("C:\\repo\\x", 48, 120, default)); Check(calls == previous + 1, "folder invalidation must force a new real-path query");
                Check(!cache.IsCurrent("zero", first.Version), "old versions must be rejected");
                Check(!ShellOverlayCache.IsWithin("C:\\repository\\x", "C:\\repo"), "invalidation must respect directory boundaries");
            });
            Audit("queued cancellation, bounded backlog, slow provider leaves input free", () =>
            {
                using var entered = new ManualResetEventSlim(); using var release = new ManualResetEventSlim();
                var cache = new ShellOverlayCache(_ => { entered.Set(); if (!release.Wait(10000)) throw new TimeoutException(); return new(true, 0, 0, null); });
                var first = cache.GetAsync("slow", 32, 96, default);
                PumpUntil(() => entered.IsSet);
                var tokens = Enumerable.Range(0, 10000).Select(_ => new CancellationTokenSource()).ToArray();
                var tasks = tokens.Select((ct, i) => cache.GetAsync("queued-" + i, 32, 96, ct.Token)).ToArray();
                Check(cache.Statistics.Pending <= ShellOverlayCache.MaxPending, "10,000 requests must not create an unbounded native backlog");
                bool input = false; app.Dispatcher.BeginInvoke(DispatcherPriority.Input, new Action(() => input = true));
                PumpUntil(() => input); Check(!first.IsCompleted, "UI must process input while provider is blocked");
                foreach (var ct in tokens) ct.Cancel();
                PumpUntil(() => cache.Statistics.Pending == 0);
                release.Set(); Run(first);
                foreach (var task in tasks) { try { Run(task); } catch (OperationCanceledException) { } }
                Check(cache.Statistics.Queries == 1, "scrolled/closed queued work must not invoke Shell");
                foreach (var ct in tokens) ct.Dispose();
            });
            Audit("in-flight invalidation drops old completion", () =>
            {
                using var entered = new ManualResetEventSlim(); using var release = new ManualResetEventSlim();
                int calls = 0;
                var cache = new ShellOverlayCache(_ => { if (Interlocked.Increment(ref calls) == 1) { entered.Set(); release.Wait(10000); } return new(true, 0, calls, null); }, (_, _) => Pixel(20));
                var old = cache.GetAsync("C:\\repo\\file.cs", 32, 96, default); PumpUntil(() => entered.IsSet);
                cache.InvalidateFolder("C:\\repo");
                var latest = cache.GetAsync("C:\\repo\\file.cs", 32, 96, default); release.Set();
                Check(!Run(old).Success, "invalidated completion must not be published");
                Check(Run(latest).OverlaySlot == 2 && calls == 2, "latest request must fetch again");
            });
            Audit("recycled Image never applies another item's late icon", () =>
            {
                using var entered = new ManualResetEventSlim(); using var release = new ManualResetEventSlim();
                var cache = new ShellOverlayCache(path => { if (path.EndsWith("old")) { entered.Set(); release.Wait(10000); } return new(true, 0, path.EndsWith("old") ? 1 : 2, null); }, (d, _) => Pixel((byte)(d.OverlaySlot * 50)));
                var fallback = Pixel(1);
                var image = new ShellIconImage(cache) { Width = 32, Height = 32, Item = Item("C:\\old"), FallbackSource = fallback };
                var window = Show(image); PumpUntil(() => entered.IsSet);
                image.Item = Item("C:\\new"); release.Set();
                PumpUntil(() => image.Source is BitmapSource b && b != fallback && PixelRed(b) == 100);
                Check(image.Item.FullPath == "C:\\new" && image.Source is BitmapSource current && PixelRed(current) == 100, "old item must not overwrite new source");
                image.Visibility = Visibility.Collapsed; cache.InvalidateFolder(null); Delay(300);
                Check(ReferenceEquals(image.Source, fallback), "hidden items retain only ordinary fallback");
                Close(window);
            });
            Audit("normal extension icons remain shared and network fallback stays intact", () =>
            {
                var converter = new FileIconConverter();
                var first = converter.Convert(Item("C:\\a.cs"), typeof(ImageSource), null!, System.Globalization.CultureInfo.InvariantCulture);
                var second = converter.Convert(Item("C:\\b.cs"), typeof(ImageSource), null!, System.Globalization.CultureInfo.InvariantCulture);
                Check(ReferenceEquals(first, second), "ordinary .cs images must remain shared");
                var cache = new ShellOverlayCache(_ => throw new Exception("network discovery must not use path overlay query"));
                var fallback = Pixel(5); var image = new ShellIconImage(cache) { Width = 32, Height = 32, Item = new() { Kind = FileSystemItemKind.NetworkComputer, FullPath = "\\\\server" }, FallbackSource = fallback };
                var window = Show(image); Delay(400);
                Check(cache.Statistics.Queries == 0 && ReferenceEquals(image.Source, fallback), "network device factory fallback must stay available"); Close(window);
            });
            Audit("visible invalidation updates the bound image and detached views stop", () =>
            {
                int slot = 2;
                var cache = new ShellOverlayCache(_ => new(true, 0, slot, null), (d, _) => Pixel((byte)(d.OverlaySlot * 50)));
                var fallback = Pixel(1);
                var image = new ShellIconImage(cache) { Width = 32, Height = 32, Item = Item("C:\\view\\item.cs"), FallbackSource = fallback };
                var window = Show(image);
                PumpUntil(() => image.Source is BitmapSource b && b != fallback && PixelRed(b) == 100);
                slot = 3; cache.InvalidateFolder("C:\\view");
                PumpUntil(() => image.Source is BitmapSource b && b != fallback && PixelRed(b) == 150);
                Check(cache.Statistics.Queries == 2, "invalidating cache must update Image, not just dictionary");
                Close(window); long calls = cache.Statistics.Queries; cache.InvalidateFolder("C:\\view"); Delay(350);
                Check(cache.Statistics.Queries == calls, "unloaded view must release invalidation subscription and demand");
            });
            Audit("ordinary async bitmap updates repaint without changing layout", () =>
            {
                var bitmap = new WriteableBitmap(Pixel(1));
                var image = new ShellIconImage(new ShellOverlayCache(_ => default)) { Width = 32, Height = 32, FallbackSource = bitmap };
                var canvas = new Canvas(); canvas.Children.Add(image);
                var window = Show(canvas); Delay(50);
                bitmap.WritePixels(new Int32Rect(0, 0, 1, 1), new byte[] { 0, 0, 88, 255 }, 4, 0); Delay(50);
                var capture = new RenderTargetBitmap(32, 32, 96, 96, PixelFormats.Pbgra32); capture.Render(image);
                var center = new byte[4]; capture.CopyPixels(new Int32Rect(16, 16, 1, 1), center, 4, 0);
                Check(center[2] == 88, $"normal placeholder must update when AsyncIconCache writes pixels (center={center[2]})"); Close(window);
            });
            Audit("refresh retains the displayed icon until a new result is ready", () =>
            {
                int calls = 0; long now = 0;
                using var entered = new ManualResetEventSlim(); using var release = new ManualResetEventSlim();
                var cache = new ShellOverlayCache(_ =>
                {
                    int call = Interlocked.Increment(ref calls);
                    if (call > 1) { entered.Set(); release.Wait(10000); }
                    return new(true, 0, call == 1 ? 2 : 3, null);
                }, (d, _) => Pixel((byte)(d.OverlaySlot * 50)), () => now);
                var fallback = Pixel(1);
                var image = new ShellIconImage(cache) { Width = 32, Height = 32, Item = Item("C:\\stable\\item.cs"), FallbackSource = fallback };
                var window = Show(image);
                PumpUntil(() => image.Source is BitmapSource b && PixelRed(b) == 100);
                var displayed = image.Source;
                now = 5001; image.UpdateViewport(true); PumpUntil(() => entered.IsSet);
                Check(ReferenceEquals(image.Source, displayed), "TTL refresh must not flash fallback");
                cache.InvalidateFolder("C:\\stable");
                Check(ReferenceEquals(image.Source, displayed), "watcher/F5 invalidation must retain the current same-path image");
                image.Item = Item("C:\\stable\\item.cs");
                Check(ReferenceEquals(image.Source, displayed), "same-path row replacement must retain the current image");
                release.Set();
                PumpUntil(() => image.Source is BitmapSource b && PixelRed(b) == 150);
                image.Item = Item("C:\\different.cs");
                Check(ReferenceEquals(image.Source, fallback), "a recycled row must immediately discard another path's composite");
                Close(window);
            });
            foreach (int count in new[] { 1000, 10000 }) Audit($"{count:N0} nonvirtualized icons query only viewport", () => ViewportPerformance(count));
            Audit("composite image cache has a byte budget", () =>
            {
                var cache = new ShellOverlayCache(path => new(true, int.Parse(path), 2, null), (_, _) => Pixel(30));
                for (int i = 0; i < 180; i++) Run(cache.GetAsync(i.ToString(), 256, 96, default));
                Check(cache.Statistics.ImageBytes <= 32 * 1024 * 1024 && cache.Statistics.Images <= 128, "composite cache must honor pixel byte budget");
                Console.WriteLine($"CACHE states={cache.Statistics.States}; images={cache.Statistics.Images}; bytes={cache.Statistics.ImageBytes}");
            });
            Audit("F5 refresh invalidates visible Shell state without purging ordinary icons", () =>
            {
                var settings = (WindowSettingsService)Activator.CreateInstance(typeof(WindowSettingsService), BindingFlags.Instance | BindingFlags.NonPublic, null, [Path.Combine(Root, "settings.json"), null], null)!;
                var model = new ExplorerViewModel(new FileSystemService((_, _) => { }), windowSettingsService: settings);
                try
                {
                    Run(model.NavigateToDirectoryAsync(Root)); int invalidations = 0;
                    void Invalidated(string? path) { if (path == Root) invalidations++; }
                    ShellOverlayCache.Shared.Invalidated += Invalidated;
                    void WaitForRefresh(int previous)
                    {
                        PumpUntil(() => invalidations > previous);
                        // Invalidated fires at Refresh entry. Wait for the navigation and its
                        // queued watcher replacement before mutating the next fixture file.
                        var navigation = (Task?)typeof(ExplorerViewModel).GetField("_activeNavigationTask", BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(model);
                        if (navigation != null) Run(navigation);
                        app.Dispatcher.Invoke(() => { }, DispatcherPriority.ApplicationIdle);
                    }
                    try
                    {
                        Run(model.Refresh()); Check(invalidations >= 1, "F5 path must invalidate state before list reload");
                        string watched = Path.Combine(Root, "watched.txt");
                        int before = invalidations; File.WriteAllText(watched, "created");
                        WaitForRefresh(before); Check(true, "file creation invalidates via existing watcher refresh");
                        before = invalidations; File.AppendAllText(watched, "changed"); WaitForRefresh(before);
                        before = invalidations; string renamed = Path.Combine(Root, "renamed.txt"); File.Move(watched, renamed); WaitForRefresh(before);
                        before = invalidations; File.Delete(renamed); WaitForRefresh(before);
                        Check(true, "content, rename and deletion also invalidate visible folder state");
                    }
                    finally { ShellOverlayCache.Shared.Invalidated -= Invalidated; }
                }
                finally { model.CleanupFileSystemWatcher(); }
            });
            Audit("native Shell fallback and shortcut with resource smoke test", NativeSmoke);
            Console.WriteLine($"Assertions={_checks}; failures={failures}");
            return failures == 0 ? 0 : 1;
        }
        catch (Exception ex) { Console.WriteLine(ex); return 1; }
        finally
        {
            foreach (var window in Windows.ToArray()) window.Close();
            app.Shutdown();
            // Delete only the GUID-specific temporary test directory created by this process.
            if (Path.GetFullPath(Root).StartsWith(Path.GetFullPath(Path.GetTempPath()), StringComparison.OrdinalIgnoreCase) && Directory.Exists(Root)) Directory.Delete(Root, true);
        }
    }

    private static byte PixelRed(BitmapSource source)
    { var pixels = new byte[source.PixelWidth * source.PixelHeight * 4]; source.CopyPixels(pixels, source.PixelWidth * 4, 0); return pixels[2]; }

    private static void ViewportPerformance(int count)
    {
        var cache = new ShellOverlayCache(_ => new(true, 0, 2, null), (_, _) => Pixel(120));
        var panel = new WrapPanel(); var fallback = Pixel(1);
        for (int i = 0; i < count; i++) panel.Children.Add(new ShellIconImage(cache) { Width = 32, Height = 32, Item = Item($"C:\\fixture\\file{i}.cs"), FallbackSource = fallback });
        var scroll = new ScrollViewer { Content = panel, VerticalScrollBarVisibility = ScrollBarVisibility.Auto, HorizontalScrollBarVisibility = ScrollBarVisibility.Disabled };
        var clock = Stopwatch.StartNew(); var window = Show(scroll);
        PumpUntil(() => cache.Statistics.Queries > 0); Delay(500);
        long first = cache.Statistics.Queries;
        Check(first > 0 && first < 300, "only intersecting icon rectangles may issue provider queries");
        // Exclude the existing WrapPanel's initial 10,000-visual realization/first render.
        // Measure responsiveness once that first frame has been presented.
        window.Dispatcher.Invoke(() => { }, DispatcherPriority.ApplicationIdle);
        bool input = false; var inputClock = Stopwatch.StartNew();
        Application.Current.Dispatcher.BeginInvoke(DispatcherPriority.Input, new Action(() => input = true));
        PumpUntil(() => input); long inputMs = inputClock.ElapsedMilliseconds;
        Console.WriteLine($"INPUT rows={count}; delayMs={inputMs}");
        Check(inputMs < 250, "viewport geometry work must yield to UI input");
        scroll.ScrollToEnd(); window.UpdateLayout(); Delay(700);
        Check(cache.Statistics.Queries < 600, "scrolling to the end must not query intervening rows");
        long beforeHidden = cache.Statistics.Queries; scroll.Visibility = Visibility.Collapsed; Delay(300);
        Check(cache.Statistics.Queries == beforeHidden, "hidden tab/pane may not continue to query");
        Console.WriteLine($"PERF rows={count}; first+settleMs={clock.ElapsedMilliseconds}; queriesFirst={first}; queriesAfterScroll={cache.Statistics.Queries}; pending={cache.Statistics.Pending}; imageBytes={cache.Statistics.ImageBytes}; inputMs={inputMs}; managedBytes={GC.GetTotalMemory(false)}");
        Close(window);
    }

    private static string Shortcut()
    {
        string path = Path.Combine(Root, "positive.lnk");
        var type = Type.GetTypeFromProgID("WScript.Shell")!;
        object shell = Activator.CreateInstance(type)!; object? link = null;
        try { dynamic ws = shell; link = ws.CreateShortcut(path); dynamic shortcut = link; shortcut.TargetPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "notepad.exe"); shortcut.Save(); }
        finally { if (link != null) Marshal.FinalReleaseComObject(link); Marshal.FinalReleaseComObject(shell); }
        return path;
    }
    [DllImport("user32.dll")] private static extern uint GetGuiResources(IntPtr process, uint flags);
    private static void NativeSmoke()
    {
        string shortcut = Shortcut();
        var worker = new StaDispatcherWorker();
        var descriptor = Run(worker.RunAsync(() => ShellOverlayNative.Query(shortcut)));
        Check(descriptor.Success && descriptor.OverlaySlot > 0 && descriptor.Composite != null, "Shell shortcut is only an API positive control, not third-party validation");
        string file = Path.Combine(Root, "plain.txt"); File.WriteAllText(file, "test");
        var plain = Run(worker.RunAsync(() => ShellOverlayNative.Query(file)));
        Check(plain.Success, "ordinary file query succeeds");
        var folder = Run(worker.RunAsync(() => ShellOverlayNative.Query(Root)));
        Check(folder.Success, "folder query succeeds");
        int childId = 0;
        using (var client = new IsolatedShellOverlay.Client(start =>
        {
            var child = Process.Start(start)!; childId = child.Id; return child;
        }))
        {
            Check(Run(worker.RunAsync(() => client.Query(Root))).Success, "real isolated registry/COM query must succeed");
            using var child = Process.GetProcessById(childId);
            _ = child.Handle;
            client.Dispose();
            Check(child.WaitForExit(3000) && child.ExitCode == 0, "normal worker shutdown must release COM on its STA and exit without forced termination");
        }
        Check(!Run(worker.RunAsync(() => ShellOverlayNative.Query(Path.Combine(Root, "missing", "no-file")))).Success, "missing path returns failure");
        var cache = new ShellOverlayCache();
        foreach (int size in new[] { 16, 20, 24, 32, 48, 64, 96, 128, 192, 256 })
        { var result = Run(cache.GetAsync(shortcut, size, 144, default)); Check(result.Image?.PixelWidth == size, "native composite size"); }
        using var process = Process.GetCurrentProcess();
        uint gdi = GetGuiResources(process.Handle, 0), user = GetGuiResources(process.Handle, 1);
        for (int i = 0; i < 150; i++) Run(worker.RunAsync(() => ShellOverlayNative.Query(shortcut)));
        GC.Collect(); GC.WaitForPendingFinalizers();
        uint afterGdi = GetGuiResources(process.Handle, 0), afterUser = GetGuiResources(process.Handle, 1);
        Console.WriteLine($"NATIVE shortcutSlot={descriptor.OverlaySlot}; base={descriptor.BaseIndex}; plainSlot={plain.OverlaySlot}; folderSlot={folder.OverlaySlot}; GDI={gdi}->{afterGdi}; USER={user}->{afterUser}");
        Check(afterGdi <= gdi + 4 && afterUser <= user + 4, "repeated HICON queries must not leak GDI/USER handles");
    }
    private static int Probe(string path, string? output)
    {
        var worker = new StaDispatcherWorker(); var descriptor = Run(worker.RunAsync(() => ShellOverlayNative.Query(path)));
        Console.WriteLine($"PROBE path={path}; success={descriptor.Success}; base={descriptor.BaseIndex}; overlay={descriptor.OverlaySlot}");
        if (output != null && descriptor.Composite != null)
        {
            Directory.CreateDirectory(output);
            var encoder = new PngBitmapEncoder(); encoder.Frames.Add(BitmapFrame.Create(descriptor.Composite));
            using var file = File.Create(Path.Combine(output, "shell-composite.png")); encoder.Save(file);
        }
        return 0;
    }
}

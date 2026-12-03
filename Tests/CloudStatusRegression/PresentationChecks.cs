using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Text.Json;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using FastExplorer.Controls;
using FastExplorer.Models;
using FastExplorer.Services;

internal static partial class Program
{
    private const string StatusOrder = "prop:System.StorageProviderState;System.StorageProviderCustomStates";
    [StructLayout(LayoutKind.Sequential)] private struct TestKey { public Guid Id; public uint Pid; }
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int TestSet(IntPtr self, ref TestKey key, IntPtr value);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int TestSerialize(IntPtr self, out IntPtr bytes, out uint length);
    [DllImport("propsys.dll")] private static extern int PSCreateMemoryPropertyStore(ref Guid iid, out IntPtr store);
    [DllImport("propsys.dll", CharSet = CharSet.Unicode)] private static extern int PSGetPropertyKeyFromName(string name, out TestKey key);
    [DllImport("ole32.dll")] private static extern int PropVariantClear(IntPtr value);
    private static T TestMethod<T>(IntPtr obj, int slot) where T : Delegate => Marshal.GetDelegateForFunctionPointer<T>(Marshal.ReadIntPtr(Marshal.ReadIntPtr(obj), slot * IntPtr.Size));
    private static IntPtr TestBuffer() { var p = Marshal.AllocHGlobal(24); for (int i = 0; i < 24; i++) Marshal.WriteByte(p, i, 0); return p; }
    private static void WriteTestValue(IntPtr p, object value)
    {
        if (value is uint number) { Marshal.WriteInt16(p, 19); Marshal.WriteInt32(p, 8, (int)number); }
        else if (value is string text) { Marshal.WriteInt16(p, 31); Marshal.WriteIntPtr(p, 8, Marshal.StringToCoTaskMemUni(text)); }
        else if (value is string[] strings)
        {
            Marshal.WriteInt16(p, 0x101F); Marshal.WriteInt32(p, 8, strings.Length);
            var list = Marshal.AllocCoTaskMem(strings.Length * IntPtr.Size);
            for (int i = 0; i < strings.Length; i++) Marshal.WriteIntPtr(list, i * IntPtr.Size, Marshal.StringToCoTaskMemUni(strings[i]));
            Marshal.WriteIntPtr(p, IntPtr.Size == 8 ? 16 : 12, list);
        }
        else if (value is byte[] bytes)
        {
            Marshal.WriteInt16(p, 0x1011); Marshal.WriteInt32(p, 8, bytes.Length);
            var data = Marshal.AllocCoTaskMem(bytes.Length); Marshal.Copy(bytes, 0, data, bytes.Length);
            Marshal.WriteIntPtr(p, IntPtr.Size == 8 ? 16 : 12, data);
        }
        else throw new InvalidOperationException();
    }
    // Test payloads are made by Windows, not a hand-written serialization format.
    private static byte[] SerializeTestStore(params (string Name, object Value)[] entries)
    {
        var iid = new Guid("886D8EEB-8CF2-4446-8D02-CDBA1DBDCF99");
        Marshal.ThrowExceptionForHR(PSCreateMemoryPropertyStore(ref iid, out var store));
        IntPtr persist = IntPtr.Zero, bytes = IntPtr.Zero;
        try
        {
            foreach (var entry in entries)
            {
                Marshal.ThrowExceptionForHR(PSGetPropertyKeyFromName(entry.Name, out var key)); var p = TestBuffer();
                try { WriteTestValue(p, entry.Value); Marshal.ThrowExceptionForHR(TestMethod<TestSet>(store, 6)(store, ref key, p)); }
                finally { PropVariantClear(p); Marshal.FreeHGlobal(p); }
            }
            iid = new("E318AD57-0AA0-450F-ACA5-6FAB7103D917");
            Marshal.ThrowExceptionForHR(Marshal.QueryInterface(store, in iid, out persist));
            Marshal.ThrowExceptionForHR(TestMethod<TestSerialize>(persist, 5)(persist, out bytes, out uint length));
            var result = new byte[length]; Marshal.Copy(bytes, result, 0, result.Length); return result;
        }
        finally { if (bytes != IntPtr.Zero) Marshal.FreeCoTaskMem(bytes); if (persist != IntPtr.Zero) Marshal.Release(persist); Marshal.Release(store); }
    }
    private static CloudStatusPresentation DecodeTest(byte[]? bytes, ushort type = 65, int hr = 0)
    {
        var p = TestBuffer();
        try
        {
            if (bytes != null) WriteTestValue(p, bytes);
            Marshal.WriteInt16(p, unchecked((short)type));
            return CloudStatusPresentationNative.Decode(hr, p);
        }
        finally { PropVariantClear(p); Marshal.FreeHGlobal(p); }
    }
    private static CloudStatusPresentation CheckUnsupportedWithoutException(Func<CloudStatusPresentation> decode, string scenario)
    {
        bool sawInvalidData = false;
        void OnFirstChance(object? sender, System.Runtime.ExceptionServices.FirstChanceExceptionEventArgs args)
        {
            if (args.Exception is InvalidDataException) sawInvalidData = true;
        }

        AppDomain.CurrentDomain.FirstChanceException += OnFirstChance;
        try
        {
            var result = decode();
            Check(result.Outcome == CloudPresentationOutcome.Unsupported && result.Badges.Count == 0, scenario);
            Check(!sawInvalidData, scenario + " does not throw even when first-chance exceptions are enabled");
            return result;
        }
        finally { AppDomain.CurrentDomain.FirstChanceException -= OnFirstChance; }
    }

    private static void PresentationChecks()
    {
        var worker = new StaDispatcherWorker();
        string sync = Run(worker.RunAsync(() => CloudStatusNative.ImageReference(2)))!;
        string extra = Run(worker.RunAsync(() => CloudStatusNative.ImageReference(1)))!;
        byte[] nested = SerializeTestStore(("System.ItemCustomState.StateList", new[] { "arbitrary-id", "other" }),
            ("System.ItemCustomState.Values", new[] { "Provider label", "Second" }),
            ("System.ItemCustomState.IconReferences", new[] { extra, sync }));
        byte[] Ui(object custom, object? state = null, object? order = null, object? flag = null) => SerializeTestStore(
            ("System.PropList.StatusIcons", order ?? StatusOrder), ("System.PropList.StatusIconsDisplayFlag", flag ?? 3u),
            ("System.StorageProviderState", state ?? 2u), ("System.StorageProviderCustomStates", custom));
        var full = Run(worker.RunAsync(() => DecodeTest(Ui(nested))));
        Check(full.Outcome == CloudPresentationOutcome.Success && full.Badges.Count == 3, "public nested stores decode three badges");
        Check(full.Badges.Select(b => b.ImageReference).SequenceEqual([sync, extra, sync]), "provider sequence preserved");
        Check(full.Badges[1].DisplayValue == "Provider label", "provider text retained without interpreting ID");
        int handlesBefore = Process.GetCurrentProcess().HandleCount;
        for (int i = 0; i < 100; i++) Check(DecodeTest(Ui(nested)).Badges.Count == 3, "repeated public store lifetime " + i);
        Check(Process.GetCurrentProcess().HandleCount - handlesBefore < 20, "property-store handles remain bounded" );
        var noCustom = DecodeTest(Ui(SerializeTestStore(("System.StorageProviderFullyQualifiedId", "synthetic-provider"))));
        Check(noCustom.Outcome == CloudPresentationOutcome.Success && noCustom.Badges.Count == 1, "empty custom store retains synchronization");
        Check(DecodeTest(null, 0).Outcome == CloudPresentationOutcome.NotProvided, "VT_EMPTY");
        Check(DecodeTest(null, 1).Outcome == CloudPresentationOutcome.NotProvided, "VT_NULL");
        Check(DecodeTest(null, 19).Outcome == CloudPresentationOutcome.Unsupported, "wrong outer type");
        Check(DecodeTest(null, 0, unchecked((int)0x80004005)).Outcome == CloudPresentationOutcome.Failed, "HRESULT failure");
        CheckUnsupportedWithoutException(() => DecodeTest([]), "empty blob");
        Check(DecodeTest([0, 0, 0, 0, 0, 0, 0, 0]).Outcome != CloudPresentationOutcome.Success, "invalid serialized store");
        var unsupported = CheckUnsupportedWithoutException(() => DecodeTest(Ui(nested, flag: 99u)), "unobserved display flag");
        CheckUnsupportedWithoutException(() => DecodeTest(Ui(nested, state: 999u)), "unknown UI sync state");
        CheckUnsupportedWithoutException(() => DecodeTest(Ui(nested, state: "wrong type")), "incorrect inner property type");
        CheckUnsupportedWithoutException(() => DecodeTest(Ui(nested, order: "prop:System.SomeFutureProperty")), "unrecognized presentation list");
        var reversed = DecodeTest(Ui(nested, order: "prop:System.StorageProviderCustomStates;System.StorageProviderState"));
        Check(reversed.Badges.Select(b => b.ImageReference).SequenceEqual([extra, sync, sync]), "returned property order honored");
        var partial = SerializeTestStore(("System.ItemCustomState.IconReferences", new[] { extra }));
        CheckUnsupportedWithoutException(() => DecodeTest(Ui(partial)), "incomplete custom vectors rejected as a whole");
        var wrong = SerializeTestStore(("System.ItemCustomState.IconReferences", 1u));
        CheckUnsupportedWithoutException(() => DecodeTest(Ui(wrong)), "wrong vector type rejected");
        Check(DecodeTest(Ui(new byte[] { 1, 2, 3, 4 })).Outcome != CloudPresentationOutcome.Success, "nested storage conversion failure");
        CheckUnsupportedWithoutException(() => CloudStatusPresentationNative.Compose(StatusOrder, 3, 2, ["a"], ["x"], [extra], _ => null),
            "missing sync reference never yields custom only");
        Check(CloudStatusPresentationNative.Compose(StatusOrder, 3, 2, ["a"], ["x"], [""], _ => sync).Outcome != CloudPresentationOutcome.Success, "empty custom reference rejects entire presentation");
        Check(CloudStatusPresentationNative.Compose(StatusOrder, 3, 2, ["a"], [], [extra], _ => sync).Outcome != CloudPresentationOutcome.Success, "mismatching vector lengths");
        var bitmap = Run(CloudStatusImages.Shared.GetReferenceAsync(sync, 16, 96, "Light"));
        Check(bitmap is { IsFrozen: true }, "frozen production reference image");
        int imageCount = CloudStatusImages.Shared.Count;
        Check(ReferenceEquals(bitmap, Run(CloudStatusImages.Shared.GetReferenceAsync(sync, 16, 96, "Light"))) && CloudStatusImages.Shared.Count == imageCount, "reference cache reused");
        foreach (var presentation in new[] { noCustom, full, full with { Badges = full.Badges.Take(2).ToArray() } })
            Check(Run(CloudStatusImages.LoadPresentationAsync(presentation, _ => Task.FromResult(bitmap)))?.Length == presentation.Badges.Count, "one/two/three image composition");
        int attempt = 0;
        Check(Run(CloudStatusImages.LoadPresentationAsync(full, _ => Task.FromResult(++attempt == 2 ? null : bitmap))) == null, "partial image load does not display orphan badges");
        Check(Run(CloudStatusImages.LoadPresentationAsync(full, _ => throw new IOException("fixture"))) == null, "image exceptions safely fallback");
        Check(Run(CloudStatusImages.LoadPresentationAsync(new(CloudPresentationOutcome.Success, []), _ => Task.FromResult(bitmap))) == null, "empty presentation fallback");
        foreach (string reference in new[] { @"\\server\share\bad.dll,0", "https://example.invalid/a.ico", @"C:\missing\resource.dll,-1" })
            Check(Run(CloudStatusImages.Shared.GetReferenceAsync(reference, 16, 96, "Light")) == null, "unsafe/missing resource fallback");

        CloudStatusPresentation current = full;
        var trace = new System.Collections.Concurrent.ConcurrentQueue<string>();
        var clock = Stopwatch.StartNew();
        void Record(string detail) { trace.Enqueue($"{clock.Elapsed.TotalMilliseconds:F1}ms thread={Environment.CurrentManagedThreadId} {detail}"); while (trace.Count > 256) trace.TryDequeue(out _); }
        var cache = new CloudStatusCache(path => {
            var captured = Volatile.Read(ref current);
            Record($"read path={path}, badges={captured.Badges.Count}, outcome={captured.Outcome}");
            return Status(path, 2) with { Presentation = captured };
        });
        using var session = Session(cache: cache);
        session.PropertyChanged += (_, _) => Record($"session generation={session.Generation}, active={session.IsActive}, eligible={session.IsEligible}");
        cache.Invalidated += (path, folder) => Record($"invalidate path={path}, folder={folder}, statistics={cache.Statistics}");
        void WaitFor(CloudStatusImage view, Func<bool> ready, string stage) {
            string? previous = null;
            try {
                PumpUntil(() => {
                    var type = typeof(CloudStatusImage);
                    var flags = System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic;
                    string sample = $"stage={stage}, session={view.Session?.Generation}, status={view.DisplayedStatus?.Generation}, revision={type.GetField("_revision", flags)!.GetValue(view)}, version={type.GetField("_version", flags)!.GetValue(view)}, request={type.GetField("_request", flags)!.GetValue(view) != null}, deferred={type.GetField("_deferred", flags)!.GetValue(view)}, capacity={cache.HasCapacity}, presentation={view.UsesPresentation}, images={view.DisplayedImages.Count}, bitmap={view.DisplayedImage != null}, visible={view.IsVisible}, size={view.ActualWidth}x{view.ActualHeight}, cache={cache.Statistics}";
                    if (sample != previous) { Record(sample); previous = sample; }
                    return ready() && (view.DisplayedStatus == null ||
                        (view.DisplayedStatus.Generation == view.Session?.Generation && ReferenceEquals(view.DisplayedStatus.Presentation, Volatile.Read(ref current))));
                });
                Record($"completed {stage}");
            } catch (Exception error) {
                Record($"FAILED {stage}: {error}");
                throw new TimeoutException($"Cloud presentation stage {stage} failed. Latest: {previous}", error);
            }
        }
        string diagnostic = Path.Combine(Root, "presentation-" + Guid.NewGuid().ToString("N") + ".json");
        try {
        foreach (var theme in new[] { "Light", "Dark" }) foreach (double size in new[] { 12d, 16d, 24d })
        {
            cache.Invalidate(@"C:\CloudFixture", true);
            var view = new CloudStatusImage(cache) { Height = size, Item = new FileSystemItem { FullPath = @"C:\CloudFixture\presentation" }, Session = session,
                HorizontalAlignment = HorizontalAlignment.Left, VerticalAlignment = VerticalAlignment.Top,
                NeutralBrush = theme == "Light" ? Brushes.Gray : Brushes.LightGray };
            var host = new Border { Background = theme == "Light" ? Brushes.White : Brushes.Black, Child = view };
            var window = Show(host);
            WaitFor(view, () => view.UsesPresentation && view.DisplayedImages.Count == 3, $"{theme}/{size}/full");
            Check(view.DesiredSize.Width == size * 3 + 4 && view.ActualHeight == size, "horizontal composition preserves row height");
            Check(((string)view.ToolTip).Contains("Provider label"), "provider tooltip only after valid image composition");
            view.NeutralBrush = theme == "Light" ? Brushes.LightGray : Brushes.Gray;
            WaitFor(view, () => view.UsesPresentation, $"{theme}/{size}/presentation");
            Check(view.DisplayedImages.Count == 3, "live brush/theme refresh preserves composition" );
            foreach (double dpi in new[] { 96d, 144d, 192d })
            {
                var render = new RenderTargetBitmap(400, 100, dpi, dpi, PixelFormats.Pbgra32); render.Render(host);
                Check(render.PixelWidth == 400, "production control rasterized at DPI " + dpi);
            }
            host.Width = 20; host.ClipToBounds = true; window.UpdateLayout(); Pump();
            Check(view.ClipToBounds, "narrow layout clips instead of increasing row height");
            Interlocked.Exchange(ref current, noCustom); session.Refresh(); WaitFor(view, () => view.UsesPresentation && view.DisplayedImages.Count == 1, $"{theme}/{size}/refresh-single");
            Check(view.DisplayedStatus!.State == CloudItemState.AvailableLocally && !((string)view.ToolTip).Contains("Provider label"), "F5 updates presentation with unchanged synchronization");
            if (theme == "Light" && size == 16)
            {
                Interlocked.Exchange(ref current, unsupported);
                session.Refresh();
                WaitFor(view, () => view.DisplayedStatus?.Presentation == unsupported && view.DisplayedImage != null, "unsupported-format-fallback");
                Check(!view.UsesPresentation && view.DisplayedImages.Count == 1 && view.DisplayedStatus!.State == CloudItemState.AvailableLocally,
                    "An unsupported presentation keeps the independently read synchronization icon.");
            }
            current = full with { Badges = [new(sync), new(@"C:\missing\resource.dll,-1", "must not show")] };
            session.Refresh(); WaitFor(view, () => view.DisplayedStatus?.Presentation == current && view.DisplayedImage != null, $"{theme}/{size}/bad-image-fallback");
            Check(!view.UsesPresentation && view.DisplayedImages.Count == 1 && !((string)view.ToolTip).Contains("must not show"), "bad image uses previous synchronization representation");
            Interlocked.Exchange(ref current, full); view.Item = new FileSystemItem { FullPath = @"C:\CloudFixture\recycled" };
            cache.Invalidate(view.Item.FullPath); WaitFor(view, () => view.UsesPresentation, $"{theme}/{size}/presentation");
            Check(view.DisplayedStatus!.Path == view.Item.FullPath, "recycled row uses its own composition");
            session.SetActive(false); WaitFor(view, () => view.DisplayedStatus == null, $"{theme}/{size}/inactive");
            Check(view.DisplayedImages.Count == 0, "inactive tab releases displayed composition");
            session.SetActive(true); WaitFor(view, () => view.UsesPresentation, $"{theme}/{size}/presentation");
            Close(window); Interlocked.Exchange(ref current, full);
        }
        cache.Invalidate(@"C:\CloudFixture", true); Interlocked.Exchange(ref current, full);
        using var otherSession = Session(cache: cache);
        var firstView = new CloudStatusImage(cache) { Height = 16, Session = session, Item = new FileSystemItem { FullPath = @"C:\CloudFixture\window-a" } };
        var secondView = new CloudStatusImage(cache) { Height = 16, Session = otherSession, Item = new FileSystemItem { FullPath = @"C:\CloudFixture\window-b" } };
        var firstWindow = Show(firstView); var secondWindow = Show(secondView);
        WaitFor(firstView, () => firstView.UsesPresentation && secondView.UsesPresentation, "two-windows");
        Check(firstView.DisplayedStatus!.Path != secondView.DisplayedStatus!.Path, "two windows retain file-specific status");
        session.SetActive(false); WaitFor(firstView, () => firstView.DisplayedStatus == null, "first-window-inactive");
        Check(secondView.UsesPresentation, "hiding one window's session preserves the other window");
        Close(firstWindow); Close(secondWindow);
        } finally {
            File.WriteAllText(diagnostic, JsonSerializer.Serialize(trace.ToArray(), new JsonSerializerOptions { WriteIndented = true }));
            Console.WriteLine("Presentation diagnostics: " + diagnostic);
            Run(worker.ShutdownAsync().ContinueWith(_ => true));
        }
    }

    private static void NativePresentation(string[] paths)
    {
        Directory.CreateDirectory("logs"); var worker = new StaDispatcherWorker();
        var results = new List<CloudStatusResult>(); var measurements = new List<object>();
        foreach (string path in paths)
        {
            foreach (bool include in new[] { false, true }) for (int i = 0; i < 5; i++)
            {
                var measured = Run(worker.RunAsync(() => { var watch = Stopwatch.StartNew(); var value = CloudStatusNative.Read(path, include); return (Value: value, Milliseconds: watch.Elapsed.TotalMilliseconds); }));
                var result = measured.Value;
                measurements.Add(new { path, includePresentation = include, iteration = i, milliseconds = measured.Milliseconds });
                if (include && i == 4) results.Add(result);
            }
        }
        var cache = new CloudStatusCache(path => results.Single(r => r.Path == path));
        foreach (string theme in new[] { "Light", "Dark" }) foreach (double size in new[] { 12d, 16d, 24d })
        {
            using var session = new CloudStatusSession(() => Task.FromResult<IReadOnlyList<(string, string)>>([("Personal", Path.GetDirectoryName(paths[0])!)]), cache);
            session.SetPath(Path.GetDirectoryName(paths[0])!);
            var panel = new StackPanel(); var views = new List<CloudStatusImage>();
            foreach (var result in results)
            {
                var strip = new StackPanel { Orientation = Orientation.Horizontal, Height = 30 };
                strip.Children.Add(new TextBlock { Text = Path.GetFileName(result.Path), Width = 200,
                    Foreground = theme == "Light" ? Brushes.Black : Brushes.White });
            var view = new CloudStatusImage(cache) { Height = size, Session = session, Item = new FileSystemItem { FullPath = result.Path }, VerticalAlignment = VerticalAlignment.Center,
                    NeutralBrush = theme == "Light" ? Brushes.Gray : Brushes.LightGray };
                strip.Children.Add(view); panel.Children.Add(strip); views.Add(view);
            }
            var host = new Border { Child = panel, Background = theme == "Light" ? Brushes.White : Brushes.Black };
            var window = Show(host);
            PumpUntil(() => views.All(v => v.DisplayedStatus != null && (v.DisplayedStatus.Presentation?.Outcome != CloudPresentationOutcome.Success || v.UsesPresentation)), 30000);
            var render = new RenderTargetBitmap(640, 360, 96, 96, PixelFormats.Pbgra32); render.Render(host);
            var encoder = new PngBitmapEncoder(); encoder.Frames.Add(BitmapFrame.Create(render));
            string output = $"logs/uistatus-production-control-{theme}-{size}.png";
            using (var file = File.Create(output)) encoder.Save(file);
            Console.WriteLine(JsonSerializer.Serialize(new { theme, size, output, rows = views.Select(v => new { v.Item!.FullPath, icons = v.DisplayedImages.Count, v.UsesPresentation, tooltip = v.ToolTip }) }));
            Close(window);
        }
        Console.WriteLine(JsonSerializer.Serialize(new { CloudStatusNative.IsAppContainer, results, measurements, imageCacheEntries = CloudStatusImages.Shared.Count }, new JsonSerializerOptions { WriteIndented = true }));
        Run(worker.ShutdownAsync().ContinueWith(_ => true));
    }
}

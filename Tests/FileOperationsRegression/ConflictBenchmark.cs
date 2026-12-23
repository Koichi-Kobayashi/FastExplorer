using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Text.Json;
using System.Windows;
using System.Windows.Automation.Peers;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Threading;
using FastExplorer.Helpers;
using FastExplorer.Services;

internal sealed class ConflictBenchmark
{
    [DllImport("user32.dll")]
    private static extern int GetGuiResources(IntPtr process, int flag);

    private readonly Stopwatch clock = new();
    private double Now => clock.Elapsed.TotalMilliseconds;
    private string scenario = "";
    private double found, shown, input, ready, click, copying, bulk, scroll, expand, lastInput, gap;
    private int nodes, realized, rows, notifications, status, prompts;
    private readonly Dictionary<string, string> expected = new(StringComparer.OrdinalIgnoreCase);

    internal static void Run(string root, string[] args)
    {
        var app = new Application { ShutdownMode = ShutdownMode.OnExplicitShutdown };
        var theme = args.Contains("--dark") ? "Dark" : "Light";
        app.Resources.MergedDictionaries.Add((ResourceDictionary)System.Windows.Markup.XamlReader.Parse(
            $"<ui:ThemesDictionary xmlns:ui=\"clr-namespace:Wpf.Ui.Markup;assembly=Wpf.Ui\" Theme=\"{theme}\" />"));
        app.Resources.MergedDictionaries.Add(new Wpf.Ui.Markup.ControlsDictionary());
        var bench = new ConflictBenchmark();
        EventManager.RegisterClassHandler(typeof(ConflictListView), FrameworkElement.LoadedEvent, new RoutedEventHandler(bench.OnShown));
        var task = app.Dispatcher.InvokeAsync(async () =>
        {
            var host = new Wpf.Ui.Controls.ContentDialogHost();
            var owner = new Window { Width = 980, Height = 820, ShowInTaskbar = false, ShowActivated = false,
                Opacity = 0, Style = new Style(typeof(Window)), Content = host };
            NameScope.SetNameScope(owner, new NameScope());
            owner.RegisterName("RootContentDialog", host);
            app.MainWindow = owner;
            owner.Show();
            await Dispatcher.Yield(DispatcherPriority.ApplicationIdle);
            Console.WriteLine(JsonSerializer.Serialize(new { os = Environment.OSVersion.ToString(), Environment.ProcessorCount,
                runtime = Environment.Version.ToString(), dpi = VisualTreeHelper.GetDpi(owner).PixelsPerInchX, theme }));
            await bench.Sample(root, 78, "cold", 0, 0);
            if (args.Contains("--probe")) await Probe(root);
            if (args.Contains("--smoke")) { owner.Close(); return; }
            int repeat = int.Parse(args[Array.IndexOf(args, "--conflict-performance") + 1]);
            foreach (int count in args.Contains("--focus") ? new[] { 78 } :
                args.Contains("--large") ? new[] { 1000, 10000 } : new[] { 1, 10, 78, 100 })
            for (int run = 1; run <= repeat; run++)
            {
                // Keep both builds under the discovery budget. Log each real request separately.
                bool firstOnly = args.Contains("--first");
                int limit = firstOnly || args.Contains("--single") ? count : 500;
                for (int offset = 0; offset < count; offset += limit)
                    await bench.Sample(root, Math.Min(limit, count - offset), firstOnly ? "first" : "replace", run, offset, count);
            }
            if (!args.Contains("--large") && !args.Contains("--focus"))
                foreach (string mode in new[] { "skip", "individual", "mixed", "equal", "large", "details" })
                    for (int run = 1; run <= Math.Min(3, repeat); run++) await bench.Sample(root, 78, mode, run, 0);
            owner.Close();
        }).Task.Unwrap();
        _ = task.ContinueWith(_ => app.Dispatcher.BeginInvokeShutdown(DispatcherPriority.Normal), TaskScheduler.Default);
        Dispatcher.Run();
        task.GetAwaiter().GetResult();
    }

    private static int Nodes(DependencyObject parent)
    {
        int count = 1;
        for (int i = 0; i < VisualTreeHelper.GetChildrenCount(parent); i++) count += Nodes(VisualTreeHelper.GetChild(parent, i));
        return count;
    }

    private async void OnShown(object sender, RoutedEventArgs e)
    {
        var list = (ConflictListView)sender;
        bool first = ++prompts == 1;
        if (first) shown = Now;
        list.PropertyChanged += (_, _) => status++;
        foreach (var row in list.Rows) row.PropertyChanged += (_, _) => notifications++;
        rows += list.Rows.Count;
        await Dispatcher.Yield(DispatcherPriority.Input);
        if (first) input = Now;
        double start = Now;
        list.BulkAction.SelectedValue = scenario == "skip" ? ConflictAction.Skip : ConflictAction.Replace;
        if (scenario == "individual")
            for (int i = 1; i < list.Rows.Count; i += 2) list.Rows[i].Action = ConflictAction.Skip;
        list.UpdateLayout();
        bulk += Now - start;
        if (scenario == "details")
        {
            start = Now;
            list.Rows[0].DetailsExpanded = true;
            list.UpdateLayout();
            expand = Now - start;
            start = Now;
            list.ConflictRows.ScrollIntoView(list.Rows[^1]);
            list.UpdateLayout();
            scroll = Now - start;
        }
        if (!list.CanContinue)
        {
            var enabled = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
            list.PropertyChanged += (_, _) => { if (list.CanContinue) enabled.TrySetResult(); };
            await Task.WhenAny(enabled.Task, list.InitializeAsync());
        }
        if (!list.CanContinue) throw new IOException(list.Status.Text);
        if (first) ready = Now;
        if (!list.BulkAction.Focusable || new ComboBoxAutomationPeer(list.BulkAction).GetAutomationControlType() != AutomationControlType.ComboBox)
            throw new InvalidOperationException("Bulk action lost keyboard or automation support.");
        nodes = Math.Max(nodes, Nodes(list));
        realized = Math.Max(realized, list.Rows.Count(row => list.ConflictRows.ItemContainerGenerator.ContainerFromItem(row) != null));
        foreach (var row in list.Rows) expected.Add(row.DestinationPath, row.Action == ConflictAction.Skip ? "old" : "new");
        if (first) click = Now;
        var dialog = FindDialog(list);
        var button = (Button)dialog.Template.FindName("PrimaryButton", dialog);
        if (!button.IsEnabled || !button.Focusable || string.IsNullOrEmpty(new ButtonAutomationPeer(button).GetName()))
            throw new InvalidOperationException("Continue is inaccessible.");
        if (scenario == "first") { dialog.Hide(); return; }
        ((System.Windows.Automation.Provider.IInvokeProvider)new ButtonAutomationPeer(button)).Invoke();
    }

    private static OverwriteContentDialog FindDialog(DependencyObject child)
    {
        while (child is not OverwriteContentDialog) child = VisualTreeHelper.GetParent(child);
        return (OverwriteContentDialog)child;
    }

    private async Task Sample(string root, int count, string mode, int run, int offset, int total = 0)
    {
        scenario = mode;
        string dir = Path.Combine(root, Guid.NewGuid().ToString("N"));
        var paths = await Task.Run(() =>
        {
            var items = new List<ConflictPath>();
            for (int i = 0; i < count; i++)
            {
                string suffix = mode == "mixed" ? new[] { ".txt", ".dll", ".png", ".exe" }[i % 4] : ".txt";
                string name = Path.Combine(mode == "mixed" ? Path.Combine($"d{i % 5}", "sub") : "", $"{i:D5}" + suffix);
                string a = Path.Combine(dir, "from", name), b = Path.Combine(dir, "to", name);
                Directory.CreateDirectory(Path.GetDirectoryName(a)!);
                Directory.CreateDirectory(Path.GetDirectoryName(b)!);
                File.WriteAllText(a, mode == "equal" ? "new" : "new-data");
                File.WriteAllText(b, "old");
                if (mode == "large" && i == 42) using (var file = File.OpenWrite(a)) file.SetLength(32 << 20);
                File.SetLastWriteTimeUtc(b, File.GetLastWriteTimeUtc(a).AddDays(mode == "equal" ? 0 : -1));
                items.Add(new(a, b));
            }
            return items;
        });
        expected.Clear();
        found = shown = input = ready = click = copying = bulk = expand = scroll = gap = lastInput = 0;
        realized = nodes = rows = prompts = notifications = status = 0;
        using var process = Process.GetCurrentProcess();
        var cpu = process.TotalProcessorTime;
        long allocation = GC.GetTotalAllocatedBytes();
        var timer = new DispatcherTimer(DispatcherPriority.Input) { Interval = TimeSpan.FromMilliseconds(5) };
        timer.Tick += (_, _) => { double now = Now; gap = Math.Max(gap, now - lastInput); lastInput = now; };
        var service = new FileSystemService((_, _) => { });
        timer.Start();
        clock.Restart();
        await Task.Run(async () =>
        {
            var context = new FileTransferContext();
            foreach (var path in paths) context.Plan(path.Source, path.Destination, TransferKind.Copy);
            context.DiscoverConflicts();
            found = Now;
            foreach (var item in context.Items)
            {
                int boundary = 0;
                await service.CopyItemWithResultAsync(item.SourcePath, item.DestinationPath, context, true, item,
                    () => { if (++boundary == 3 && copying == 0) copying = Now; });
                if (mode == "first" && item.Status == TransferStatus.Cancelled) break;
                if (item.Status is not (TransferStatus.Success or TransferStatus.Skipped))
                    throw new IOException(item.Status.ToString(), item.Error);
            }
        }).WaitAsync(TimeSpan.FromMinutes(10));
        clock.Stop();
        timer.Stop();
        gap = Math.Max(gap, Now - lastInput);
        process.Refresh();
        Console.WriteLine(JsonSerializer.Serialize(new { mode, run, count, total = total == 0 ? count : total, offset,
            rows, prompts, found, display = shown - found, firstInput = input - shown, info = ready - shown,
            enabled = ready - found, start = copying == 0 ? (double?)null : copying - click,
            copy = copying == 0 ? (double?)null : Now - copying, elapsed = Now, bulk, expand, scroll, gap,
            notifications, status, nodes, realized, cpu = (process.TotalProcessorTime - cpu).TotalMilliseconds,
            alloc = GC.GetTotalAllocatedBytes() - allocation, memory = process.PrivateMemorySize64,
            handles = process.HandleCount, gdi = GetGuiResources(process.Handle, 0) }));
        if (mode == "first" ? prompts != 1 || copying != 0 || rows == 0 : rows != count || expected.Count != count)
            throw new InvalidOperationException("Incorrect count");
        await Task.Run(() =>
        {
            foreach (var path in paths)
            {
                var data = File.ReadAllBytes(path.Destination);
                if (mode == "first" || expected[path.Destination] == "old" ? !data.AsSpan().SequenceEqual("old"u8) :
                    !data.AsSpan().SequenceEqual(File.ReadAllBytes(path.Source))) throw new IOException("Content mismatch");
            }
            Directory.Delete(dir, true);
        });
    }

    private static async Task Probe(string root)
    {
        var icons = new FastExplorer.Helpers.Converter.FileIconConverter();
        var item = new FastExplorer.Models.FileSystemItem { Name = "icon.md", FullPath = Path.Combine(root, "icon.md"), Extension = ".md" };
        File.WriteAllText(item.FullPath, "icon");
        await AsyncIconCache.WaitForIdleAsync();
        for (int i = 0; i < 2; i++)
        {
            var clock = Stopwatch.StartNew();
            _ = icons.Convert(item, typeof(ImageSource), null!, System.Globalization.CultureInfo.InvariantCulture);
            double placeholder = clock.Elapsed.TotalMilliseconds;
            await AsyncIconCache.WaitForIdleAsync();
            double decoded = clock.Elapsed.TotalMilliseconds;
            var cache = ShellOverlayCache.Shared;
            long queries = cache.Statistics.Queries;
            clock.Restart();
            var icon = await cache.GetAsync(item.FullPath, 28, 96, CancellationToken.None);
            Console.WriteLine(JsonSerializer.Serialize(new { iconPass = i, placeholder, decoded,
                overlay = clock.Elapsed.TotalMilliseconds, queries = cache.Statistics.Queries - queries, icon.Success }));
        }
        await Task.Run(() =>
        {
            var paths = Enumerable.Range(0, 100).Select(i =>
            {
                var path = new ConflictPath(Path.Combine(root, $"s{i}.txt"), Path.Combine(root, $"d{i}.txt"));
                File.WriteAllText(path.Source, "new-data");
                File.WriteAllText(path.Destination, "old");
                return path;
            }).ToArray();
            string file = paths[0].Source;
            void Measure(string probe, Action work, int degree = 1, int n = 200)
            {
                var times = new double[n];
                for (int i = 0; i < n; i++)
                {
                    long before = Stopwatch.GetTimestamp();
                    work();
                    times[i] = Stopwatch.GetElapsedTime(before).TotalMilliseconds;
                }
                Console.WriteLine(JsonSerializer.Serialize(new { probe, degree, thread = Environment.CurrentManagedThreadId,
                    apartment = Thread.CurrentThread.GetApartmentState().ToString(), times }));
            }
            Measure("open", () => File.OpenRead(file).Dispose());
            Measure("identity", () => FileIdentity.Capture(file));
            using var stream = File.OpenRead(file);
            Measure("streams", () => FileContentHash.GetNamedStreams(file));
            Measure("hashWithStreams", () => { stream.Position = 0; FileContentHash.Capture(file, stream); });
            Measure("attributes", () => File.GetAttributes(file));
            Measure("modified", () => File.GetLastWriteTimeUtc(file));
            Measure("length", () => _ = new FileInfo(file).Length);
            Measure("snapshot", () => FileVersion.Capture(file));
            Measure("pair", () => ConflictDetails.Capture(paths[0]));
            foreach (int degree in new[] { 1, 2, 4, 8 })
                Measure("100pairs", () => Parallel.ForEach(paths, new ParallelOptions { MaxDegreeOfParallelism = degree },
                    path => ConflictDetails.Capture(path)), degree, 12);
        });
    }
}

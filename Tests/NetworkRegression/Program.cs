using System.Globalization;
using System.Reflection;
using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Threading;
using FastExplorer.Helpers.Converter;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;

internal static class Program
{
    private static int checks;
    private static readonly List<ExplorerViewModel> Models = new();
    private static readonly string TempRoot = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "FastExplorer-network-" + Guid.NewGuid());
    private static readonly BindingFlags Private = BindingFlags.Instance | BindingFlags.NonPublic;
    [STAThread]
    private static void Main(string[] args)
    {
        var app = new Application { ShutdownMode = ShutdownMode.OnExplicitShutdown };
        SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
        System.IO.Directory.CreateDirectory(TempRoot);
        try
        {
            var task = Run(args);
            var frame = new DispatcherFrame();
            _ = task.ContinueWith(_ => app.Dispatcher.BeginInvoke(new Action(() => frame.Continue = false)));
            Dispatcher.PushFrame(frame);
            task.GetAwaiter().GetResult();
            Console.WriteLine($"PASS: {checks} network regression checks.");
        }
        finally
        {
            foreach (var vm in Models) typeof(ExplorerViewModel).GetMethod("CleanupTabResources", Private)!.Invoke(vm, null);
            if (System.IO.Path.GetDirectoryName(TempRoot) != System.IO.Path.TrimEndingDirectorySeparator(System.IO.Path.GetTempPath())) throw new InvalidOperationException("Unexpected temporary directory.");
            System.IO.Directory.Delete(TempRoot, true);
        }
    }
    private static void Check(bool condition, string message) { checks++; if (!condition) throw new InvalidOperationException(message); }
    private static FileSystemItem Computer(string name) => new() { Name = name, FullPath = @"\\" + name, IsDirectory = true, Kind = FileSystemItemKind.NetworkComputer };
    private static FileSystemItem Share(string server, string name) => new() { Name = name, FullPath = @"\\" + server + "\\" + name, IsDirectory = true, Kind = FileSystemItemKind.NetworkShare };
    private static ExplorerViewModel Model(Func<string, CancellationToken, Task<IReadOnlyList<FileSystemItem>>> loader)
    {
        var settings = (WindowSettingsService)RuntimeHelpers.GetUninitializedObject(typeof(WindowSettingsService));
        typeof(WindowSettingsService).GetField("_settings", Private)!.SetValue(settings, new WindowSettings());
        typeof(WindowSettingsService).GetField("_settingsFilePath", Private)!.SetValue(settings, System.IO.Path.Combine(TempRoot, Guid.NewGuid() + ".json"));
        var vm = new ExplorerViewModel(new FileSystemService((_, _) => { }), windowSettingsService: settings);
        typeof(ExplorerViewModel).GetProperty("NetworkItemsLoader", Private)!.SetValue(vm, loader);
        Models.Add(vm);
        return vm;
    }
    private static NetworkBrowserService Service(Func<string, CancellationToken, IReadOnlyList<FileSystemItem>> enumerate, TimeSpan timeout) =>
        (NetworkBrowserService)Activator.CreateInstance(typeof(NetworkBrowserService), Private, null, new object[] { enumerate, timeout }, null)!;
    private static async Task Until(Func<bool> ready)
    {
        for (int i = 0; i < 500; i++) { if (ready()) return; await Task.Delay(10); }
        throw new TimeoutException("Navigation did not complete.");
    }
    private static async Task Run(string[] args)
    {
        if (args.Contains("--native-probe-only") || args.Contains("--native-icons-probe-only"))
        {
            var timer = System.Diagnostics.Stopwatch.StartNew();
            try
            {
                var actual = await NetworkBrowserService.Shared.GetItemsAsync(NetworkBrowserService.RootPath, default, true);
                Console.WriteLine("Native Shell probe: elapsedMs=" + timer.ElapsedMilliseconds + "; count=" + actual.Count + "; " +
                    string.Join(", ", actual.GroupBy(item => item.NetworkCategory).Select(group => group.Key + "=" + group.Count())));
                if (args.Contains("--native-icons-probe-only"))
                {
                    var output = System.IO.Path.GetFullPath("Tests/bin/network-native-icons");
                    System.IO.Directory.CreateDirectory(output);
                    var converter = new FileIconWithSizeConverter();
                    for (int index = 0; index < actual.Count; index++)
                    {
                        var item = actual[index];
                        System.Windows.Media.Imaging.BitmapSource? image = null;
                        for (int wait = 0; wait < 400; wait++)
                        {
                            image = converter.Convert(new object[] { item, 48 }, typeof(object), null!, CultureInfo.InvariantCulture) as System.Windows.Media.Imaging.BitmapSource;
                            if (image?.IsFrozen == true) break;
                            await Task.Delay(25);
                        }
                        if (image?.IsFrozen != true) throw new TimeoutException("Shell icon did not settle.");
                        var encoder = new System.Windows.Media.Imaging.PngBitmapEncoder();
                        encoder.Frames.Add(System.Windows.Media.Imaging.BitmapFrame.Create(image));
                        using var file = System.IO.File.Create(System.IO.Path.Combine(output, "device-" + index + ".png"));
                        encoder.Save(file);
                        Console.WriteLine($"Shell image: {item.Name}; {image.PixelWidth}x{image.PixelHeight}; device-{index}.png");
                    }
                }
            }
            catch (Exception ex) { Console.WriteLine("Native Shell probe unavailable: " + ex.GetType().Name + "; HRESULT=" + ex.HResult + "; elapsedMs=" + timer.ElapsedMilliseconds); }
            return;
        }
        Check(NetworkBrowserService.IsRoot("SHELL:NetworkPlacesFolder"), "Root matching.");
        Check(NetworkBrowserService.IsServer(@"\\NAS\"), "Server trailing slash.");
        Check(!NetworkBrowserService.IsServer(@"\\NAS\Public"), "Share must use FileSystemService.");
        Check(!NetworkBrowserService.IsServer(@"\\?\C:\"), "Extended local paths are not servers.");
        Check(NetworkBrowserService.GetParent(@"\\NAS\Public") == @"\\NAS", "Share parent.");
        Check(NetworkBrowserService.GetParent(@"\\NAS") == NetworkBrowserService.RootPath, "Server parent.");
        var crumbs = (List<BreadcrumbItem>)new PathToBreadcrumbItemsConverter().Convert(@"\\NAS\Public\Documents", typeof(object), null!, CultureInfo.InvariantCulture);
        Check(crumbs.Count == 4 && crumbs[1].Path == @"\\NAS" && crumbs[2].Path == @"\\NAS\Public", "UNC breadcrumbs preserve navigable server/share targets.");
        Check(Computer("NAS").FormattedDate == "", "Virtual resources must not show fabricated timestamps.");
        int virtualFileExceptions = 0;
        EventHandler<System.Runtime.ExceptionServices.FirstChanceExceptionEventArgs> observer = (_, e) =>
        {
            if (e.Exception is System.IO.FileNotFoundException) virtualFileExceptions++;
        };
        AppDomain.CurrentDomain.FirstChanceException += observer;
        try
        {
            var device = new FileSystemItem { Name = "Device", FullPath = @"::\{F02C1A0D-BE21-4350-88B0-7367FC96EF3C}\Provider\Microsoft.Networking.WCN\test", Kind = FileSystemItemKind.NetworkDevice };
            Check(device.Size == 0 && device.FormattedSize == string.Empty, "Virtual devices have no filesystem size.");
            var selection = Model((_, _) => Task.FromResult<IReadOnlyList<FileSystemItem>>(new[] { device }));
            selection.SelectedItems.Add(device); selection.SelectedItem = device;
            await Task.Delay(50);
            Check(selection.StatusSizeText == string.Empty, "Device selection must not calculate or display a file size.");
            Check(virtualFileExceptions == 0, "Virtual parsing names must never reach FileInfo.Length.");
        }
        finally { AppDomain.CurrentDomain.FirstChanceException -= observer; }
        var missing = System.IO.Path.Combine(TempRoot, "Missing");
        Check(!new FileSystemService().GetItems(missing).Any(), "Ordinary filesystem empty-on-error behavior is retained.");
        try { new FileSystemService().GetItems(missing, throwOnError: true); throw new InvalidOperationException("Strict filesystem load hid its error."); }
        catch (System.IO.DirectoryNotFoundException) { checks++; }
        Check(new FileIconConverter().Convert(Computer("NAS"), typeof(object), null!, CultureInfo.InvariantCulture) != null, "Network computer icon.");

        var entered = new TaskCompletionSource<ApartmentState>(TaskCreationOptions.RunContinuationsAsynchronously);
        using var release = new ManualResetEventSlim();
        var service = Service((_, token) => { entered.TrySetResult(Thread.CurrentThread.GetApartmentState()); release.Wait(); token.ThrowIfCancellationRequested(); return new[] { Computer("Late") }; }, TimeSpan.FromSeconds(3));
        using var cancel = new CancellationTokenSource();
        var slow = service.GetItemsAsync(NetworkBrowserService.RootPath, cancel.Token);
        Check(await entered.Task == ApartmentState.STA, "Shell worker apartment.");
        bool responsive = false;
        await Application.Current.Dispatcher.InvokeAsync(() => responsive = true);
        Check(responsive && !slow.IsCompleted, "Native enumeration must not block dispatcher.");
        cancel.Cancel();
        try { await slow; throw new InvalidOperationException("Cancellation was ignored."); } catch (OperationCanceledException) { checks++; }
        release.Set();
        using var timeoutRelease = new ManualResetEventSlim();
        var timed = Service((_, _) => { timeoutRelease.Wait(); return Array.Empty<FileSystemItem>(); }, TimeSpan.FromMilliseconds(100));
        try { await timed.GetItemsAsync(NetworkBrowserService.RootPath, default); throw new InvalidOperationException("Timeout was ignored."); }
        catch (TimeoutException) { checks++; }
        finally { timeoutRelease.Set(); }

        int loads = 0;
        var vm = Model((path, _) => { loads++; return Task.FromResult<IReadOnlyList<FileSystemItem>>(NetworkBrowserService.IsRoot(path) ? new[] { Computer("SERVER"), Computer("NAS") } : new[] { Share("NAS", "Public") }); });
        await vm.NavigateToDirectoryAsync(NetworkBrowserService.RootPath);
        Check(vm.Items.Count == 2 && vm.Items[0].Name == "NAS" && vm.StatusBarText.StartsWith("2"), "Sorted root/count.");
        await vm.TryNavigateToPathAsync(@"\\NAS");
        Check(vm.CurrentPath == @"\\NAS" && vm.Items.Single().Kind == FileSystemItemKind.NetworkShare, "Address bar server/share enumeration.");
        vm.NavigateToParentCommand.Execute(null);
        await Until(() => vm.CurrentPath == NetworkBrowserService.RootPath && vm.Items.Count == 2);
        vm.NavigateForwardCommand.Execute(null);
        await Until(() => vm.CurrentPath == @"\\NAS" && vm.Items.Count == 1);
        int before = loads; await vm.Refresh(); Check(loads == before + 1, "Refresh must enumerate shares again.");
        vm.SelectedItem = vm.Items[0]; vm.DeleteItemsCommand.Execute(null);
        Check(vm.Items.Count == 1, "Share resource cannot be deleted as a folder.");

        var late = new TaskCompletionSource<IReadOnlyList<FileSystemItem>>(TaskCreationOptions.RunContinuationsAsynchronously);
        var first = Model((_, _) => late.Task);
        var second = Model((_, _) => Task.FromResult<IReadOnlyList<FileSystemItem>>(new[] { Computer("OtherPane") }));
        var pending = first.NavigateToDirectoryAsync(NetworkBrowserService.RootPath);
        await Task.Delay(200);
        Check(first.IsLoading, "Existing loading indicator must appear during network search.");
        await second.NavigateToDirectoryAsync(NetworkBrowserService.RootPath);
        first.NavigateToHome();
        late.SetResult(new[] { Computer("Stale") }); await pending;
        Check(first.IsHomePage && first.Items.All(i => i.Name != "Stale"), "Home transition rejects obsolete enumeration.");
        Check(second.Items.Single().Name == "OtherPane", "Pane/tab results remain independent.");

        var delayed = new TaskCompletionSource<IReadOnlyList<FileSystemItem>>(TaskCreationOptions.RunContinuationsAsynchronously);
        var folder = Model((_, _) => delayed.Task);
        var obsolete = folder.NavigateToDirectoryAsync(NetworkBrowserService.RootPath);
        await folder.NavigateToDirectoryAsync(TempRoot);
        delayed.SetResult(new[] { Computer("Obsolete") }); await obsolete;
        Check(folder.CurrentPath == TempRoot && folder.Items.All(i => !i.IsNetworkResource), "Folder navigation rejects obsolete network results.");
        var empty = Model((_, _) => Task.FromResult<IReadOnlyList<FileSystemItem>>(Array.Empty<FileSystemItem>()));
        await empty.NavigateToDirectoryAsync(NetworkBrowserService.RootPath);
        Check(empty.Items.Count == 0 && !empty.IsLoading && empty.StatusBarText.StartsWith("0"), "Empty discovery is a normal view.");

        string? notified = null;
        var denied = Model((_, _) => Task.FromException<IReadOnlyList<FileSystemItem>>(new UnauthorizedAccessException("Denied test share")));
        typeof(ExplorerViewModel).GetProperty("NetworkErrorNotifier", Private)!.SetValue(denied, (Func<string, Task>)(message => { notified = message; return Task.CompletedTask; }));
        await denied.NavigateToDirectoryAsync(@"\\DeniedServer");
        Check(notified == "Denied test share" && !denied.IsLoading && denied.Items.Count == 0, "Denied resources notify and finish loading without crashing.");

        var older = new TaskCompletionSource<IReadOnlyList<FileSystemItem>>(TaskCreationOptions.RunContinuationsAsynchronously);
        var newer = new TaskCompletionSource<IReadOnlyList<FileSystemItem>>(TaskCreationOptions.RunContinuationsAsynchronously);
        var race = Model((path, _) => NetworkBrowserService.IsRoot(path) ? older.Task : newer.Task);
        var oldLoad = race.NavigateToDirectoryAsync(NetworkBrowserService.RootPath);
        var newLoad = race.NavigateToDirectoryAsync(@"\\NAS");
        await Task.Delay(200);
        older.SetResult(new[] { Computer("Old") }); await oldLoad;
        Check(race.IsLoading && race.CurrentPath == string.Empty, "Cancelled load keeps the current spinner; an unread destination must not replace the current path.");
        newer.SetResult(new[] { Share("NAS", "Public") }); await newLoad;
        Check(!race.IsLoading && race.CurrentPath == @"\\NAS" && race.Items.Single().Kind == FileSystemItemKind.NetworkShare, "New generation owns the successful path and result.");

        var closing = new TaskCompletionSource<IReadOnlyList<FileSystemItem>>(TaskCreationOptions.RunContinuationsAsynchronously);
        var closed = Model((_, _) => closing.Task);
        var closingLoad = closed.NavigateToDirectoryAsync(NetworkBrowserService.RootPath);
        typeof(ExplorerViewModel).GetMethod("CleanupTabResources", Private)!.Invoke(closed, null);
        closing.SetResult(new[] { Computer("ClosedTab") }); await closingLoad;
        Check(closed.Items.All(i => i.Name != "ClosedTab"), "Closing a tab rejects pending network results.");

        var enteredShared = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
        using var releaseShared = new ManualResetEventSlim(); int discoveryCalls = 0;
        var shared = Service((_, _) => { Interlocked.Increment(ref discoveryCalls); enteredShared.TrySetResult(true); releaseShared.Wait(); return new[] { Computer("Shared") }; }, TimeSpan.FromSeconds(3));
        using var cancelledWaiter = new CancellationTokenSource();
        var cancelledRequest = shared.GetItemsAsync(NetworkBrowserService.RootPath, cancelledWaiter.Token);
        await enteredShared.Task;
        var keepRequest = shared.GetItemsAsync(NetworkBrowserService.RootPath, default);
        var refreshedRequest = shared.GetItemsAsync(NetworkBrowserService.RootPath, default, true);
        cancelledWaiter.Cancel();
        try { await cancelledRequest; throw new InvalidOperationException("Shared waiter cancellation was ignored."); }
        catch (OperationCanceledException) { checks++; }
        Check(discoveryCalls == 1 && !keepRequest.IsCompleted, "Cancelled tab and repeated F5 do not duplicate or cancel a shared discovery.");
        releaseShared.Set(); await keepRequest; await refreshedRequest;
        await shared.GetItemsAsync(NetworkBrowserService.RootPath, default);
        Check(discoveryCalls == 1, "New tab uses fresh discovery cache.");
        await shared.GetItemsAsync(NetworkBrowserService.RootPath, default, true);
        Check(discoveryCalls == 2, "F5 bypasses completed cache.");
        using var releaseRefresh = new ManualResetEventSlim();
        int cacheCalls = 0;
        var refreshing = Service((_, _) => {
            if (Interlocked.Increment(ref cacheCalls) == 1) return new[] { Computer("Cached") };
            releaseRefresh.Wait(); return new[] { Computer("Updated") };
        }, TimeSpan.FromSeconds(3));
        await refreshing.GetItemsAsync(NetworkBrowserService.RootPath, default);
        var forced = refreshing.GetItemsAsync(NetworkBrowserService.RootPath, default, true);
        try
        {
            var watch = System.Diagnostics.Stopwatch.StartNew();
            var cached = await refreshing.GetItemsAsync(NetworkBrowserService.RootPath, default).WaitAsync(TimeSpan.FromMilliseconds(300));
            Check(cached.Single().Name == "Cached" && !forced.IsCompleted && cacheCalls <= 2,
                "Another tab uses fresh cached devices immediately while F5 discovery continues.");
            Console.WriteLine($"Cached Network reopen during refresh: {watch.ElapsedMilliseconds} ms; refresh is still pending.");
        }
        finally { releaseRefresh.Set(); await forced; }
        Check((await refreshing.GetItemsAsync(NetworkBrowserService.RootPath, default)).Single().Name == "Updated",
            "Completed refresh replaces the cached network results.");
        var routeResult = new TaskCompletionSource<IReadOnlyList<FileSystemItem>>(TaskCreationOptions.RunContinuationsAsynchronously);
        int routeCalls = 0;
        var route = Model((_, _) => { routeCalls++; return routeResult.Task; });
        await route.NavigateToDirectoryAsync(TempRoot);
        var clickRoute = route.NavigateToDirectoryAsync(NetworkBrowserService.RootPath);
        var invokedRoute = route.NavigateToDirectoryAsync(NetworkBrowserService.RootPath);
        Check(routeCalls == 1 && ReferenceEquals(clickRoute, invokedRoute), "Click and ItemInvoked share one in-flight navigation from an ordinary folder tab.");
        routeResult.SetResult(new[] { Computer("Route") }); await clickRoute; await invokedRoute;

        var sharedResult = new TaskCompletionSource<IReadOnlyList<FileSystemItem>>(TaskCreationOptions.RunContinuationsAsynchronously);
        var tabA = Model((_, _) => sharedResult.Task);
        var tabB = Model((_, _) => sharedResult.Task);
        await tabA.NavigateToDirectoryAsync(TempRoot);
        await tabB.NavigateToDirectoryAsync(TempRoot);
        var pendingA = tabA.NavigateToDirectoryAsync(NetworkBrowserService.RootPath);
        var pendingB = tabB.NavigateToDirectoryAsync(NetworkBrowserService.RootPath);
        Check(tabA.IsNetworkSearchPending && tabB.IsNetworkSearchPending && tabA.IsLoading && tabB.IsLoading,
            "Each tab immediately displays its own pending shared network search.");
        Check(tabB.CanGoBack, "Back is available before the pending destination has created history.");
        tabB.NavigateToParentCommand.Execute(null);
        Check(!tabB.IsNetworkSearchPending && !tabB.IsLoading && tabB.CurrentPath == TempRoot && tabA.IsNetworkSearchPending,
            "Back cancels only B's search and preserves its original folder while A continues.");
        sharedResult.SetResult(new[] { Computer("Tabs") });
        await pendingA; await pendingB;
        Check(tabA.IsNetworkRoot && !tabA.IsNetworkSearchPending && tabA.CanGoBack && !tabB.IsNetworkRoot,
            "Shared discovery completion cannot move a canceled tab; successful navigation retains Back history.");
        tabA.NavigateToParentCommand.Execute(null);
        await Until(() => tabA.CurrentPath == TempRoot);
        Check(tabA.CanGoForward, "Back from the completed network view records Forward history.");
        var homeResult = new TaskCompletionSource<IReadOnlyList<FileSystemItem>>(TaskCreationOptions.RunContinuationsAsynchronously);
        var homeSearch = Model((_, _) => homeResult.Task);
        var homeLoad = homeSearch.NavigateToDirectoryAsync(NetworkBrowserService.RootPath);
        homeSearch.IsLoading = false;
        Check(homeSearch.IsNetworkSearchPending && homeSearch.IsNavigationBusy, "Network wait remains visible even if generic loading is cleared.");
        // 選択・表示の状態が途中で変化しても、開始時の空パス（ホーム）を保持する。
        homeSearch.IsHomePage = false;
        homeResult.SetResult(new[] { Computer("Home origin") }); await homeLoad;
        Check(homeSearch.CanGoBack && !homeSearch.IsNavigationBusy, "Home-origin search retains Back history independently of the later display state.");
        homeSearch.NavigateToParentCommand.Execute(null);
        Check(homeSearch.IsHomePage && homeSearch.CurrentPath == string.Empty, "Back returns to the original Home after network completion.");

        var classify = typeof(FileSystemItem).Assembly.GetType("FastExplorer.Models.NetworkDeviceCategories")!
            .GetMethod("Classify", BindingFlags.Static | BindingFlags.NonPublic)!;
        NetworkDeviceCategory Category(string id, bool server = false) => (NetworkDeviceCategory)classify.Invoke(null, new object[] { new[] { id }, server })!;
        Check(Category("Computers.Server") == NetworkDeviceCategory.Computer && Category("Storage.NAS") == NetworkDeviceCategory.Computer, "Windows computer/NAS category IDs.");
        Check(Category("Imaging.Scanner") == NetworkDeviceCategory.Scanner && Category("Scanners") == NetworkDeviceCategory.Scanner, "Windows scanner category IDs.");
        Check(Category("PrintFax.Printer.Laser") == NetworkDeviceCategory.Printer && Category("Printers") == NetworkDeviceCategory.Printer, "Windows printer category IDs.");
        Check(Category("PrintFax.MFP") == NetworkDeviceCategory.Multifunction && Category("MFP") == NetworkDeviceCategory.Multifunction, "Windows multifunction category IDs.");
        Check(Category("NetworkInfrastructure.Router") == NetworkDeviceCategory.Other && Category("Unknown") == NetworkDeviceCategory.Other, "Unclassified devices are not guessed from names.");
        Check(Category("Unknown", true) == NetworkDeviceCategory.Computer, "UNC server has filesystem navigation semantics.");
        var deviceRows = Enum.GetValues<NetworkDeviceCategory>().Select((category, index) => new FileSystemItem
        {
            Name = "Same display name", FullPath = "shell-test-" + index, Kind = FileSystemItemKind.NetworkDevice, NetworkCategory = category
        }).ToArray();
        var grouped = Model((_, _) => Task.FromResult<IReadOnlyList<FileSystemItem>>(deviceRows));
        await grouped.NavigateToDirectoryAsync(NetworkBrowserService.RootPath);
        Check(grouped.IsNetworkRoot && grouped.IsGroupingEnabled && grouped.FilteredItemsView!.Groups!.Count == 5 && grouped.Items.Count == 5, "All five categories group independently; same names retain distinct identities.");
        var priorRows = grouped.Items.ToArray();
        typeof(ExplorerViewModel).GetProperty("NetworkItemsLoader", Private)!.SetValue(grouped,
            (Func<string, CancellationToken, Task<IReadOnlyList<FileSystemItem>>>)((_, _) => Task.FromException<IReadOnlyList<FileSystemItem>>(new TimeoutException("Test timeout"))));
        typeof(ExplorerViewModel).GetProperty("NetworkErrorNotifier", Private)!.SetValue(grouped, (Func<string, Task>)(_ => Task.CompletedTask));
        await grouped.Refresh();
        Check(grouped.Items.SequenceEqual(priorRows) && grouped.IsNetworkRoot, "Failed F5 preserves the last successful grouped view.");
        typeof(ExplorerViewModel).GetProperty("NetworkItemsLoader", Private)!.SetValue(grouped,
            (Func<string, CancellationToken, Task<IReadOnlyList<FileSystemItem>>>)((_, _) => Task.FromResult<IReadOnlyList<FileSystemItem>>(new[] { deviceRows[0] })));
        await grouped.Refresh();
        Check(grouped.Items.Count == 1 && grouped.FilteredItemsView!.Groups!.Count == 1, "Successful refresh removes disconnected devices and empty categories.");
        await grouped.NavigateToDirectoryAsync(TempRoot);
        Check(!grouped.IsNetworkRoot && !grouped.IsGroupingEnabled, "Folder navigation restores ordinary grouping.");

        using var releasePartial = new ManualResetEventSlim();
        var partialService = (NetworkBrowserService)Activator.CreateInstance(typeof(NetworkBrowserService), Private, null,
            new object[] { (Func<string, CancellationToken, Action<FileSystemItem>, IReadOnlyList<FileSystemItem>>)((_, _, report) =>
            { report(Computer("Partial")); releasePartial.Wait(); return new[] { Computer("Partial") }; }), TimeSpan.FromMilliseconds(200) }, null)!;
        NetworkEnumerationTimeoutException? partialFailure = null;
        try { await partialService.GetItemsAsync(NetworkBrowserService.RootPath, default); }
        catch (NetworkEnumerationTimeoutException ex) { partialFailure = ex; }
        finally { releasePartial.Set(); }
        Check(partialFailure?.PartialItems.Count == 1, "Native timeout carries collected items without extending its budget.");
        int timeoutNotices = 0;
        var partialVm = Model((_, _) => Task.FromException<IReadOnlyList<FileSystemItem>>(partialFailure!));
        typeof(ExplorerViewModel).GetProperty("NetworkErrorNotifier", Private)!.SetValue(partialVm, (Func<string, Task>)(_ => { timeoutNotices++; return Task.CompletedTask; }));
        await partialVm.NavigateToDirectoryAsync(NetworkBrowserService.RootPath);
        Check(partialVm.Items.Single().Name == "Partial" && timeoutNotices == 1 && !partialVm.IsLoading, "Partial results publish while retaining the timeout notice.");
        partialVm.Items.Add(Computer("PreviouslyFound"));
        await partialVm.Refresh();
        Check(partialVm.Items.Count == 2 && timeoutNotices == 2, "Incomplete refresh must not infer that previously found devices disconnected.");

        if (args.Contains("--probe"))
        {
            var actual = await new NetworkBrowserService().GetItemsAsync(NetworkBrowserService.RootPath, default);
            Console.WriteLine("Shell network probe: " + actual.Count + " devices; " + string.Join(", ", actual.GroupBy(i => i.NetworkCategory).Select(g => g.Key + "=" + g.Count())));
        }
    }
}

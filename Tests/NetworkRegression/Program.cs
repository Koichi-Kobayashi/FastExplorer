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
        Check(NetworkBrowserService.IsRoot("SHELL:NetworkPlacesFolder"), "Root matching.");
        Check(NetworkBrowserService.IsServer(@"\\NAS\"), "Server trailing slash.");
        Check(!NetworkBrowserService.IsServer(@"\\NAS\Public"), "Share must use FileSystemService.");
        Check(!NetworkBrowserService.IsServer(@"\\?\C:\"), "Extended local paths are not servers.");
        Check(NetworkBrowserService.GetParent(@"\\NAS\Public") == @"\\NAS", "Share parent.");
        Check(NetworkBrowserService.GetParent(@"\\NAS") == NetworkBrowserService.RootPath, "Server parent.");
        var crumbs = (List<BreadcrumbItem>)new PathToBreadcrumbItemsConverter().Convert(@"\\NAS\Public\Documents", typeof(object), null!, CultureInfo.InvariantCulture);
        Check(crumbs.Count == 4 && crumbs[1].Path == @"\\NAS" && crumbs[2].Path == @"\\NAS\Public", "UNC breadcrumbs preserve navigable server/share targets.");
        Check(Computer("NAS").FormattedDate == "", "Virtual resources must not show fabricated timestamps.");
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

        if (args.Contains("--probe"))
        {
            var actual = await new NetworkBrowserService().GetItemsAsync(NetworkBrowserService.RootPath, default);
            Console.WriteLine("Shell network probe: " + actual.Count + " computers; " + string.Join(", ", actual.Select(i => i.FullPath)));
            if (actual.Count > 0)
            {
                var shares = await new NetworkBrowserService().GetItemsAsync(actual[0].FullPath, default);
                Console.WriteLine("Shell share probe: " + shares.Count + " shares; " + string.Join(", ", shares.Select(i => i.FullPath)));
            }
        }
    }
}

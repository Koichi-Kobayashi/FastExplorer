using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Windows;
using System.Windows.Threading;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;

internal static partial class Program
{
    private const BindingFlags Private = BindingFlags.Instance | BindingFlags.NonPublic;
    private static readonly string Root = Path.Combine(Path.GetTempPath(), "FastExplorer-tab-activity-" + Guid.NewGuid());
    private static readonly List<CountingModel> Models = new();
    private static int checks;
    private static object? Call(ExplorerViewModel vm, string name, params object[] args)
        => typeof(ExplorerViewModel).GetMethod(name, Private)!.Invoke(vm, args);
    private static bool Visible(ExplorerViewModel vm) => (bool)typeof(ExplorerViewModel).GetProperty("IsTabVisible", Private)!.GetValue(vm)!;
    private static void Assert(bool value, string message) { checks++; if (!value) throw new InvalidOperationException(message); }
    private static void Until(Func<bool> done)
    {
        var watch = Stopwatch.StartNew();
        while (!done())
        {
            if (watch.Elapsed > TimeSpan.FromSeconds(10)) throw new TimeoutException("Tab activity did not settle.");
            var frame = new DispatcherFrame();
            Dispatcher.CurrentDispatcher.BeginInvoke(DispatcherPriority.Background, new Action(() => frame.Continue = false));
            Dispatcher.PushFrame(frame); Thread.Sleep(1);
        }
    }
    private static void Run(Task task) { Until(() => task.IsCompleted); task.GetAwaiter().GetResult(); }
    private static void SetVisible(ExplorerViewModel vm, bool visible) => Call(vm, "SetTabVisible", visible);
    private static void Changed(ExplorerViewModel vm) => Call(vm, "ScheduleRefresh");
    private static Task Automatic(ExplorerViewModel vm) => (Task)Call(vm, "RequestAutomaticRefreshAsync")!;
    private static WindowSettingsService Settings(string name) => (WindowSettingsService)Activator.CreateInstance(typeof(WindowSettingsService), Private, null,
        [Path.Combine(Root, name + ".json"), null], null)!;
    private static CountingModel Model(string name)
    {
        var path = Path.Combine(Root, name); Directory.CreateDirectory(path); File.WriteAllText(Path.Combine(path, "one.txt"), "one");
        var vm = new CountingModel(Settings(name)); Models.Add(vm);
        Run(vm.NavigateToDirectoryAsync(path)); Run((Task)typeof(ExplorerViewModel).GetProperty("PendingInitialTags", Private)!.GetValue(vm)!);
        // 監視通知は明示的に送る。OSの通知のまとめ方にテスト結果を依存させない。
        Call(vm, "CleanupFileSystemWatcher");
        return vm;
    }
    private sealed class CountingModel(WindowSettingsService settings)
        : ExplorerViewModel(new FileSystemService((_, _) => { }), windowSettingsService: settings)
    {
        internal int Reads;
        internal TaskCompletionSource? ReadGate;
        protected override async Task LoadTagsForItemsAsync(List<FileSystemItem> items, CancellationToken ct)
        {
            int read = Interlocked.Increment(ref Reads);
            if (ReadGate is { } gate) await gate.Task;
            foreach (var item in items) item.TagsText = "read-" + read;
        }
    }

    [STAThread]
    private static void Main()
    {
        Directory.CreateDirectory(Root);
        var app = new Application { ShutdownMode = ShutdownMode.OnExplicitShutdown };
        SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
        try
        {
            var vm = Model("hidden");
            var original = vm.Items.Single(); vm.SelectedItem = original; vm.SelectedItems.Add(original);
            SetVisible(vm, false); int before = vm.Reads;
            for (int i = 0; i < 100; i++) { Changed(vm); Run(Automatic(vm)); Run(vm.RefreshTagsAsync()); }
            Run(Task.Delay(700));
            Assert(vm.Reads == before, "A hidden tab enumerated files or read tags after automatic notifications.");
            Assert(vm.Items.Single() == original && vm.SelectedItem == original, "Deferral changed the retained list or selection.");
            SetVisible(vm, true);
            Until(() => vm.Reads == before + 1 && !vm.IsLoading);
            Run(Task.Delay(700));
            Assert(vm.Reads == before + 1, "Showing a dirty tab must combine folder and tag changes into one refresh.");
            Assert(vm.Items.Single() == original && vm.SelectedItems.Contains(original), "Refresh must preserve existing row identity and selection.");

            Call(vm, "CleanupFileSystemWatcher");
            before = vm.Reads; Changed(vm); SetVisible(vm, false); Run(Task.Delay(700));
            Assert(vm.Reads == before, "Hiding a tab failed to stop an already queued refresh timer.");
            SetVisible(vm, true); Until(() => vm.Reads > before); Run(Task.Delay(100));
            Assert(vm.Reads == before + 1, "The paused refresh was lost or repeated.");

            SetVisible(vm, false); before = vm.Reads;
            for (int i = 0; i < 30; i++) Run(vm.RefreshTagsAsync());
            Assert(vm.Reads == before, "Hidden tag-only updates performed database work.");
            SetVisible(vm, true); Until(() => vm.Reads > before); Run(Task.Delay(100));
            Assert(vm.Reads == before + 1 && vm.Items.Single() == original, "Tag-only resume must update retained rows once.");

            SetVisible(vm, false); before = vm.Reads; Run(Automatic(vm)); Run(vm.Refresh());
            Assert(vm.Reads == before + 1, "Explicit refresh must remain available for a hidden target.");
            Call(vm, "CleanupFileSystemWatcher");
            SetVisible(vm, true); Run(Task.Delay(700));
            Assert(vm.Reads == before + 1, "Explicit refresh must consume changes already deferred before it.");
            SetVisible(vm, false);
            Run(Automatic(vm)); Call(vm, "CleanupTabResources"); SetVisible(vm, true); Run(Task.Delay(700));
            Assert(vm.Reads == before + 1, "Closing a dirty tab resurrected deferred work.");

            CheckPaneVisibility();
            CheckTagResultAfterHiding();
            CheckHiddenHome();
            CheckRefreshSettings();
            CheckSettingsControls(app);
            Console.WriteLine($"PASS: {checks} tab activity checks.");
        }
        finally
        {
            foreach (var vm in Models) Call(vm, "CleanupTabResources");
            app.Shutdown();
            if (Path.GetDirectoryName(Root) != Path.TrimEndingDirectorySeparator(Path.GetTempPath())) throw new InvalidOperationException("Unexpected test root.");
            Directory.Delete(Root, true);
        }
    }

    private static void CheckPaneVisibility()
    {
        var settings = Settings("page");
        settings.SetBackgroundTabRefreshMode(BackgroundTabRefreshMode.AlwaysPause);
        var page = new ExplorerPageViewModel(new FileSystemService((_, _) => { }), windowSettingsService: settings);
        ExplorerTab Tab(string name)
        {
            var vm = Model(name);
            return new ExplorerTab { ViewModel = vm, CurrentPath = vm.CurrentPath, Title = name, IsItemsLoaded = true };
        }
        var one = Tab("one"); var two = Tab("two"); var right = Tab("right");
        page.Tabs.Add(one); page.Tabs.Add(two); page.SelectedTab = one;
        Assert(Visible(one.ViewModel) && !Visible(two.ViewModel), "Single pane must activate only its selected tab.");
        page.SelectedTab = two;
        Assert(!Visible(one.ViewModel) && Visible(two.ViewModel), "Selection did not suspend the previous tab.");
        page.LeftPaneTabs.Add(one); page.RightPaneTabs.Add(right);
        page.SelectedLeftPaneTab = one; page.SelectedRightPaneTab = right; page.IsSplitPaneEnabled = true;
        Assert(Visible(one.ViewModel) && Visible(right.ViewModel) && !Visible(two.ViewModel), "Both split panes must remain active.");
        settings.SetBackgroundTabRefreshThreshold(4);
        settings.SetBackgroundTabRefreshMode(BackgroundTabRefreshMode.WhenManyTabs);
        Assert(CanRefresh(two.ViewModel), "The same tab in Single and Left collections was counted twice.");
        var fourth = Tab("split-policy-fourth"); page.RightPaneTabs.Add(fourth);
        Assert(!CanRefresh(two.ViewModel) && CanRefresh(one.ViewModel) && CanRefresh(right.ViewModel),
            "The policy must count both split panes while keeping their visible tabs updated.");
        page.RightPaneTabs.Remove(fourth);
        Assert(CanRefresh(two.ViewModel), "Removing a tab from the other pane did not restore the small-tab policy.");
        settings.SetBackgroundTabRefreshMode(BackgroundTabRefreshMode.AlwaysPause);
        page.ActivePane = 2;
        Assert(Visible(one.ViewModel) && Visible(right.ViewModel), "Changing keyboard focus suspended the other visible pane.");
        int leftReads = ((CountingModel)one.ViewModel).Reads, rightReads = ((CountingModel)right.ViewModel).Reads, hiddenReads = ((CountingModel)two.ViewModel).Reads;
        Changed(one.ViewModel); Changed(right.ViewModel); Changed(two.ViewModel);
        Until(() => ((CountingModel)one.ViewModel).Reads > leftReads && ((CountingModel)right.ViewModel).Reads > rightReads);
        Run(Task.Delay(100));
        Assert(((CountingModel)two.ViewModel).Reads == hiddenReads, "A background tab refreshed while the two visible panes updated.");
        page.IsSplitPaneEnabled = false;
        Assert(Visible(two.ViewModel) && !Visible(one.ViewModel) && !Visible(right.ViewModel), "Leaving split mode retained hidden active tabs.");
        page.Tabs.Remove(two);
        Assert(!Visible(two.ViewModel), "A removed selected tab remained active.");

        // 選択直後に別タブへ切り替えた場合、まだ始まっていない初回列挙を実行しない。
        one.IsItemsLoaded = false; one.ViewModel.Items.Clear();
        page.Tabs.Add(right); page.SelectedTab = one; page.SelectedTab = right;
        leftReads = ((CountingModel)one.ViewModel).Reads;
        Run(Task.Delay(150));
        Assert(((CountingModel)one.ViewModel).Reads == leftReads && !one.IsItemsLoaded, "A queued initial load ran after its tab became hidden.");
        page.SelectedTab = one;
        Until(() => one.IsItemsLoaded && ((CountingModel)one.ViewModel).Reads > leftReads);
        Assert(((CountingModel)one.ViewModel).Reads == leftReads + 1, "Reselecting a skipped initial load must still enumerate exactly once.");
    }

    private static void CheckTagResultAfterHiding()
    {
        var vm = Model("late-tag"); var item = vm.Items.Single(); string old = item.TagsText;
        vm.ReadGate = new(TaskCreationOptions.RunContinuationsAsynchronously);
        int before = vm.Reads; var refresh = vm.RefreshTagsAsync();
        Until(() => vm.Reads > before); SetVisible(vm, false); vm.ReadGate.SetResult(); Run(refresh);
        Assert(item.TagsText == old, "A late tag result modified a hidden list.");
        vm.ReadGate = null; before = vm.Reads; SetVisible(vm, true);
        Until(() => item.TagsText != old);
        Assert(vm.Reads == before + 1, "A late hidden tag result was not retried on display.");
    }

    private static void CheckHiddenHome()
    {
        var vm = Model("home");
        var recent = Path.Combine(Root, "recent"); Directory.CreateDirectory(recent); File.WriteAllText(Path.Combine(recent, "one.lnk"), "fixture");
        string target = vm.Items.Single().FullPath; int reads = 0;
        typeof(ExplorerViewModel).GetProperty("RecentItemsDirectoryOverride", Private)!.SetValue(vm, recent);
        typeof(ExplorerViewModel).GetProperty("RecentShortcutResolver", Private)!.SetValue(vm,
            (Func<string, string?>)(_ => { Interlocked.Increment(ref reads); return target; }));
        SetVisible(vm, false); vm.NavigateToHome(); Run(Task.Delay(150));
        Assert(reads == 0, "A hidden Home tab resolved recent shortcuts.");
        SetVisible(vm, true);
        var pending = (Task)typeof(ExplorerViewModel).GetProperty("PendingHomeWidgets", Private)!.GetValue(vm)!;
        Run(pending);
        Assert(reads == 1 && vm.RecentFilesList.Single().FullPath == target, "Showing Home must resume its deferred widgets.");
    }
}

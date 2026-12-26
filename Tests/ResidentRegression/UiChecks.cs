using System.Diagnostics;
using StartupState = Windows.ApplicationModel.StartupTaskState;
using System.IO;
using System.IO.Pipes;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.Json;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Markup;
using System.Windows.Media;
using System.Windows.Threading;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages.SettingsPage;

internal static class UiChecks
{
    private static readonly string Root = Path.Combine(Path.GetTempPath(), "FastExplorer-resident-" + Guid.NewGuid());
    private static int checks, cases, failures;
    private static void Assert(bool value, string message) { checks++; if (!value) throw new InvalidOperationException(message); }
    private static void Pump() { var frame = new DispatcherFrame(); Dispatcher.CurrentDispatcher.BeginInvoke(DispatcherPriority.Background, () => frame.Continue = false); Dispatcher.PushFrame(frame); Thread.Sleep(1); }
    private static void Until(Func<bool> done)
    {
        var watch = Stopwatch.StartNew();
        while (!done()) { if (watch.Elapsed.TotalSeconds > 15) throw new TimeoutException("Resident work did not finish."); Pump(); }
    }
    private static void Await(Task task) { Until(() => task.IsCompleted); task.GetAwaiter().GetResult(); }
    private static WindowSettingsService Settings(string name) => new(Path.Combine(Root, name + ".json"));
    private static Window Window() => new() { Width = 700, Height = 500, Left = -10000, Top = -10000, ShowActivated = false, ShowInTaskbar = false, Icon = new System.Windows.Media.Imaging.BitmapImage(new Uri("pack://application:,,,/FastExplorer;component/Assets/Icon/FastExplorer.ico")) };
    private sealed class FakeTray(bool registered = true) : IResidentTray
    {
        public bool Disposed;
        public bool IsRegistered => registered && !Disposed;
        public void Dispose() => Disposed = true;
    }
    private sealed class Model(WindowSettingsService settings) : ExplorerViewModel(new FileSystemService((_, _) => { }), windowSettingsService: settings)
    {
        public int Reads;
        protected override Task LoadTagsForItemsAsync(List<FileSystemItem> items, CancellationToken ct) { Interlocked.Increment(ref Reads); return Task.CompletedTask; }
    }
    private static void Case(string name, Action work)
    {
        cases++;
        try { work(); Console.WriteLine("PASS " + name); }
        catch (Exception ex) { failures++; Console.WriteLine("FAIL " + name + ": " + ex); }
    }

    internal static int Run()
    {
        Directory.CreateDirectory(Root);
        var app = new Application { ShutdownMode = ShutdownMode.OnExplicitShutdown };
        SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
        app.Resources.MergedDictionaries.Add((ResourceDictionary)XamlReader.Parse("<ui:ThemesDictionary xmlns:ui=\"clr-namespace:Wpf.Ui.Markup;assembly=Wpf.Ui\" Theme=\"Light\" />"));
        app.Resources.MergedDictionaries.Add((ResourceDictionary)XamlReader.Parse("<ui:ControlsDictionary xmlns:ui=\"clr-namespace:Wpf.Ui.Markup;assembly=Wpf.Ui\" />"));
        app.Resources.MergedDictionaries.Add(new ResourceDictionary { Source = new Uri("pack://application:,,,/FastExplorer;component/Resources/ControlAnimationStyles.xaml") });
        try
        {
            Case("settings switches load and reload without animation warnings", () => checks += SettingsAnimationChecks.Run(app));
            Case("settings window placement persists independently and recovers safely", () => checks += SettingsPlacementChecks.Run(Root));
            Case("tray thumbnails and matching borders identify each window independently", () => checks += ResidentTrayIdentityChecks.Run(app, Root));
            Case("startup follows Windows and never silently enables", () => {
                var settings = Settings("startup");
                var vm = new SettingsViewModel(settings);
                Await(vm.RefreshStartupAsync());
                Assert(!vm.CanChangeStartup && !vm.StartupEnabled, "unpackaged");
                var state = StartupState.Disabled;
                int enabled = 0;
                vm.StartupAccess = (resident, request) =>
                {
                    if (request == true && resident) { enabled++; state = StartupState.Enabled; }
                    if (!resident || request == false) state = StartupState.Disabled;
                    return Task.FromResult<StartupState?>(state);
                };
                vm.KeepRunningInBackground = true;
                Assert(vm.CanChangeStartup && !vm.StartupEnabled, "default off");
                Await(vm.RefreshStartupAsync(true));
                Assert(vm.StartupEnabled, "explicit enable");
                Await(vm.RefreshStartupAsync(false));
                Assert(!vm.StartupEnabled, "explicit disable");
                foreach (var value in new[] { StartupState.DisabledByUser, StartupState.DisabledByPolicy, StartupState.EnabledByPolicy })
                {
                    state = value;
                    Await(vm.RefreshStartupAsync());
                    Assert(!vm.CanChangeStartup && vm.StartupEnabled == (value == StartupState.EnabledByPolicy), value.ToString());
                }
                state = StartupState.Enabled;
                vm.KeepRunningInBackground = false;
                Assert(!vm.StartupEnabled && !vm.CanChangeStartup, "parent off");
                vm.KeepRunningInBackground = true;
                Assert(!vm.StartupEnabled && enabled == 1, "no automatic re-enable");
            });
            Case("prewarm stays hidden until exactly one request wins", () => {
                using var lease = ResidentActivation.ReservePrewarm();
                Assert(lease != null && ResidentActivation.ReservePrewarm() == null, "duplicate prewarm");
                var settings = Settings("prewarm");
                settings.SetKeepRunningInBackground(true);
                var window = Window();
                // The generic WPF-UI Window style sets AllowsTransparency after EnsureHandle.
                window.Style = null;
                int shown = 0;
                window.IsVisibleChanged += (_, _) => { if (window.IsVisible) shown++; };
                using var service = new ResidentWindowService(window, settings, _ => {}, _ => {}, (_, _, _) => new FakeTray());
                Assert(service.TryPrewarm(_ => window.Show()), "prewarm registration");
                Pump();
                Assert(service.IsResident && shown == 0, "no flash");
                var requests = new[] { ResidentActivation.TryForwardAsync([], [Environment.ProcessId]), ResidentActivation.TryForwardAsync([], [Environment.ProcessId]) };
                Await(Task.WhenAll(requests));
                Pump();
                Assert(requests.Count(t => t.Result) == 1 && shown == 1 && !service.IsResident,
                    $"single claim: {requests[0].Result}/{requests[1].Result}, shown={shown}, resident={service.IsResident}");
                service.RequestExit();
            });
            Case("opt-in persists and General toggle updates immediately", () => {
                var service = Settings("option"); var vm = new SettingsViewModel(service);
                Assert(!vm.KeepRunningInBackground && !JsonSerializer.Deserialize<WindowSettings>("{}")!.KeepRunningInBackground, "Older settings must keep normal close behavior by default.");
                int events = 0; service.KeepRunningInBackgroundChanged += (_, _) => events++;
                var page = new GeneralSettingsPage(vm);
                using var host = new Host(page); host.Window.Show(); Pump();
                var toggle = (ToggleButton)page.FindName("KeepRunningInBackgroundToggle");
                toggle.IsChecked = true; Pump();
                Assert(vm.KeepRunningInBackground && service.GetSettings().KeepRunningInBackground && Settings("option").GetSettings().KeepRunningInBackground, "The actual General toggle must persist the option.");
                service.SetKeepRunningInBackground(true);
                Assert(events == 1, "An unchanged preference must not produce duplicate notifications.");
                service.SetKeepRunningInBackground(false); Pump();
                Assert(toggle.IsChecked == false && events == 2, "Service changes must update the visible setting.");
            });
            Case("disabled or failed tray uses normal close", () => {
                foreach (int mode in new[] { 0, 1, 2 })
                {
                    var settings = Settings("fallback-" + mode); settings.SetKeepRunningInBackground(mode != 0);
                    using var host = new Host(new TextBlock { Text = "normal close" });
                    using var service = new ResidentWindowService(host.Window, settings, _ => { }, _ => { }, (_, _, _) => mode == 2 ? throw new IOException("tray unavailable") : new FakeTray(false));
                    host.Window.Closing += (_, e) => { if (service.TryHide()) e.Cancel = true; };
                    bool closed = false; host.Window.Closed += (_, _) => closed = true;
                    host.Window.Show(); host.Window.Close();
                    Assert(closed && !service.IsResident, "Default mode and unavailable trays must close instead of leaving an unreachable hidden window.");
                }
            });
            Case("warm reopen reuses HWND rows selection and pauses background work", CheckWarmReopen);
            Case("split residency suspends every tab and restores the configured policy", () => {
                var settings = Settings("split"); settings.SetBackgroundTabRefreshMode(BackgroundTabRefreshMode.AlwaysUpdate);
                var owner = new ExplorerPageViewModel(new FileSystemService((_, _) => { }), windowSettingsService: settings) { IsSplitPaneEnabled = true };
                var models = Enumerable.Range(0, 3).Select(i => new Model(settings)).ToArray();
                try
                {
                    var tabs = models.Select((model, index) => {
                        model.Items.Add(new FileSystemItem { Name = "row-" + index, FullPath = Path.Combine(Root, index + ".txt") });
                        return new ExplorerTab { ViewModel = model, IsItemsLoaded = true };
                    }).ToArray();
                    owner.LeftPaneTabs.Add(tabs[0]); owner.RightPaneTabs.Add(tabs[1]); owner.RightPaneTabs.Add(tabs[2]);
                    owner.SelectedLeftPaneTab = tabs[0]; owner.SelectedRightPaneTab = tabs[1];
                    Assert(models.All(model => model.IsAutomaticRefreshEnabled), "AlwaysUpdate must apply before residency.");
                    owner.SetWindowSuspended(true);
                    foreach (var model in models) Await(model.RefreshTagsAsync());
                    Assert(models.All(model => !model.IsTabVisible && !model.IsAutomaticRefreshEnabled && model.Reads == 0), "Even both selected panes must stop automatic reads while resident.");
                    settings.SetBackgroundTabRefreshMode(BackgroundTabRefreshMode.AlwaysPause);
                    Assert(models.All(model => !model.IsAutomaticRefreshEnabled), "Changing settings while hidden must not reactivate background work.");
                    owner.SetWindowSuspended(false);
                    Until(() => models[0].Reads == 1 && models[1].Reads == 1);
                    Assert(models[0].IsTabVisible && models[1].IsTabVisible && !models[2].IsAutomaticRefreshEnabled && models[2].Reads == 0,
                        "Reopening must resume both visible panes and retain the hidden-tab policy.");
                }
                finally { foreach (var model in models) model.CleanupTabResources(); }
            });
            Case("resident folder activation navigates the active pane", () => {
                string initial = Path.Combine(Root, "navigation-initial"), target = Path.Combine(Root, "navigation-target");
                Directory.CreateDirectory(initial); Directory.CreateDirectory(target); File.WriteAllText(Path.Combine(target, "target.txt"), "target");
                var settings = Settings("navigation"); var model = new Model(settings);
                var owner = new ExplorerPageViewModel(new FileSystemService((_, _) => { }), windowSettingsService: settings);
                try
                {
                    var tab = new ExplorerTab { ViewModel = model, CurrentPath = initial, IsItemsLoaded = true };
                    owner.Tabs.Add(tab); owner.SelectedTab = tab;
                    Await(owner.OpenResidentPathAsync(target)); Await(model.PendingInitialTags);
                    Assert(model.CurrentPath == target && model.Items.Single().Name == "target.txt", "The received folder must use the real navigation pipeline.");
                }
                finally { model.CleanupTabResources(); }
            });
            Case("disable while hidden exits instead of leaving an orphan", () => {
                var settings = Settings("disable"); settings.SetKeepRunningInBackground(true);
                using var host = new Host(new TextBlock());
                var tray = new FakeTray(); using var service = new ResidentWindowService(host.Window, settings, _ => { }, _ => { }, (_, _, _) => tray);
                host.Window.Closing += (_, e) => { if (service.TryHide()) e.Cancel = true; };
                bool closed = false; host.Window.Closed += (_, _) => closed = true;
                host.Window.Show(); host.Window.Close();
                Assert(service.IsResident && !closed, "The first close must enter resident mode.");
                settings.SetKeepRunningInBackground(false);
                Assert(closed && tray.Disposed && !service.IsResident, "Disabling the option while hidden must fully close and dispose the tray.");
            });
            Case("explicit exit and session ending never hide again", () => {
                foreach (bool session in new[] { false, true })
                {
                    var settings = Settings("exit-" + session); settings.SetKeepRunningInBackground(true);
                    using var host = new Host(new TextBlock()); var tray = new FakeTray();
                    using var service = new ResidentWindowService(host.Window, settings, _ => { }, _ => { }, (_, _, _) => tray);
                    host.Window.Closing += (_, e) => { if (service.TryHide()) e.Cancel = true; };
                    bool busy = false, closed = false;
                    host.Window.Closing += (_, e) => { if (busy) e.Cancel = true; };
                    host.Window.Closed += (_, _) => closed = true;
                    host.Window.Show(); host.Window.Close();
                    if (session) { service.PrepareForExit(); host.Window.Close(); }
                    else
                    {
                        busy = true; service.RequestExit();
                        var request = ResidentActivation.TryForwardAsync([], [Environment.ProcessId]); Await(request);
                        Assert(!request.Result && !closed && !service.TryHide(), "Pending file work may defer explicit exit, but no new activation may be accepted.");
                        busy = false; host.Window.Close();
                    }
                    Assert(closed && tray.Disposed, "Explicit exit or session shutdown must close even when residency is enabled.");
                }
            });
            Case("canceled update restores resident activation and normal close", () => {
                var settings = Settings("update-cancel"); settings.SetKeepRunningInBackground(true);
                using var host = new Host(new TextBlock()); var tray = new FakeTray();
                using var service = new ResidentWindowService(host.Window, settings, _ => { }, _ => { }, (_, _, _) => tray);
                host.Window.Closing += (_, e) => { if (service.TryHide()) e.Cancel = true; };
                host.Window.Show(); host.Window.Close();
                service.SetUpdating(true);
                Assert(!service.TryHide(), "Installation must not enter residency.");
                service.Restore();
                Assert(!host.Window.IsVisible, "Tray activation must not interrupt installation.");
                var blocked = ResidentActivation.TryForwardAsync([], [Environment.ProcessId]); Await(blocked);
                Assert(!blocked.Result, "Installation must block new process activation.");
                // A canceled native session notification must not turn cancellation into permanent exit.
                SendMessage(new System.Windows.Interop.WindowInteropHelper(host.Window).Handle, 0x0016, IntPtr.Zero, new IntPtr(1));
                service.SetUpdating(false);
                var reopened = ResidentActivation.TryForwardAsync([], [Environment.ProcessId]); Await(reopened);
                Assert(reopened.Result && host.Window.IsVisible, "Canceled updates must restore resident activation.");
                host.Window.Close();
                Assert(service.IsResident && !tray.Disposed, "Normal close after update cancellation must still enter residency.");
                service.RequestExit();
            });
            Case("installation close of a visible window does not hide", () => {
                var settings = Settings("update-visible"); settings.SetKeepRunningInBackground(true);
                using var host = new Host(new TextBlock());
                using var service = new ResidentWindowService(host.Window, settings, _ => { }, _ => { }, (_, _, _) => new FakeTray());
                host.Window.Closing += (_, e) => { if (service.TryHide()) e.Cancel = true; };
                bool closed = false; host.Window.Closed += (_, _) => closed = true;
                host.Window.Show(); service.SetUpdating(true);
                SendMessage(new System.Windows.Interop.WindowInteropHelper(host.Window).Handle, 0x0010, IntPtr.Zero, IntPtr.Zero);
                Assert(closed && !service.IsResident, "Installation must close a visible window instead of creating a tray resident.");
            });
            Case("update close of a hidden window exits after pending work", () => {
                foreach (bool busyInitially in new[] { false, true })
                {
                    var settings = Settings("update-close-" + busyInitially); settings.SetKeepRunningInBackground(true);
                    using var host = new Host(new TextBlock()); var tray = new FakeTray();
                    using var service = new ResidentWindowService(host.Window, settings, _ => { }, _ => { }, (_, _, _) => tray);
                    bool busy = false, closed = false;
                    host.Window.Closing += (_, e) => {
                        if (busy) e.Cancel = true;
                        else if (service.TryHide()) e.Cancel = true;
                    };
                    host.Window.Closed += (_, _) => closed = true;
                    host.Window.Show(); host.Window.Close();
                    Assert(service.IsResident && !closed, "A normal visible close must still hide.");
                    busy = busyInitially;
                    SendMessage(new System.Windows.Interop.WindowInteropHelper(host.Window).Handle, 0x0010, IntPtr.Zero, IntPtr.Zero);
                    if (busy)
                    {
                        Assert(!closed && !service.TryHide(), "An update close must allow file work to finish without entering residency again.");
                        var request = ResidentActivation.TryForwardAsync([], [Environment.ProcessId]); Await(request);
                        Assert(!request.Result, "A process waiting to exit for an update must reject new activation.");
                        busy = false; host.Window.Close();
                    }
                    Assert(closed && tray.Disposed && !service.IsResident, "The update close must dispose the tray and release the window.");
                }
            });
            Case("explorer restart recreates the tray and retains IPC", () => {
                var settings = Settings("taskbar"); settings.SetKeepRunningInBackground(true);
                using var host = new Host(new TextBlock()); var trays = new List<FakeTray>();
                using var service = new ResidentWindowService(host.Window, settings, _ => { }, _ => { }, (_, _, _) => { var tray = new FakeTray(); trays.Add(tray); return tray; });
                host.Window.Show(); Assert(service.TryHide(), "Residency must start.");
                SendMessage(new System.Windows.Interop.WindowInteropHelper(host.Window).Handle, RegisterWindowMessage("TaskbarCreated"), IntPtr.Zero, IntPtr.Zero);
                Until(() => trays.Count == 2);
                Assert(trays[0].Disposed && trays[1].IsRegistered && service.IsResident, "A taskbar restart must replace the stale icon without losing resident mode.");
                service.RequestExit();
            });
            Case("WPF-UI tray menu opens the same window and exits", () => {
                var settings = Settings("real-tray"); settings.SetKeepRunningInBackground(true);
                using var host = new Host(new TextBlock()); app.MainWindow = host.Window;
                using var service = new ResidentWindowService(host.Window, settings, _ => { }, _ => { });
                host.Window.Closing += (_, e) => { if (service.TryHide()) e.Cancel = true; };
                host.Window.Show(); host.Window.Close();
                Assert(service.IsResident, "The real WPF-UI tray must register and keep the window alive.");
                var tray = typeof(ResidentWindowService).GetField("_tray", BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(service)!;
                var icon = tray.GetType().GetField("_icon", BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(tray)!;
                var focus = icon.GetType().GetProperty("FocusOnLeftClick")!;
                Assert(focus.DeclaringType!.Assembly.GetName().Name == "Wpf.Ui.Tray" && focus.GetValue(icon) is false,
                    "WPF-UI must let the resident callback control first display.");
                var menu = (ContextMenu)icon.GetType().GetProperty("Menu")!.GetValue(icon)!;
                ((MenuItem)tray.GetType().GetField("_open", BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(tray)!).RaiseEvent(new RoutedEventArgs(MenuItem.ClickEvent));
                Assert(host.Window.IsVisible && !service.IsResident, "The tray Open command must restore the existing window.");
                bool closed = false; host.Window.Closed += (_, _) => closed = true;
                ((MenuItem)tray.GetType().GetField("_exit", BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(tray)!).RaiseEvent(new RoutedEventArgs(MenuItem.ClickEvent));
                Assert(closed, "The tray Exit command must fully close.");
            });
            Console.WriteLine($"{cases - failures}/{cases} cases; {checks} assertions; {failures} failures.");
            return failures == 0 ? 0 : 1;
        }
        finally
        {
            app.Shutdown();
            if (Path.GetDirectoryName(Root) != Path.TrimEndingDirectorySeparator(Path.GetTempPath())) throw new InvalidOperationException("Unexpected test root.");
            Directory.Delete(Root, true);
        }
    }

    private static void CheckWarmReopen()
    {
        var settings = Settings("warm"); settings.SetKeepRunningInBackground(true);
        settings.SetBackgroundTabRefreshMode(BackgroundTabRefreshMode.AlwaysUpdate);
        string path = Path.Combine(Root, "folder"); Directory.CreateDirectory(path); File.WriteAllText(Path.Combine(path, "one.txt"), "one");
        var model = new Model(settings);
        var owner = new ExplorerPageViewModel(new FileSystemService((_, _) => { }), windowSettingsService: settings);
        var tab = new ExplorerTab { ViewModel = model, CurrentPath = path, IsItemsLoaded = true };
        owner.Tabs.Add(tab); owner.SelectedTab = tab;
        Await(model.NavigateToDirectoryAsync(path)); Await(model.PendingInitialTags);
        var grid = new DataGrid { ItemsSource = model.FilteredItemsView, AutoGenerateColumns = true, CanUserAddRows = false };
        using var host = new Host(grid); host.Window.Show(); Pump();
        var row = model.Items.Single(); grid.SelectedItem = row; model.SelectedItem = row;
        IntPtr handle = new System.Windows.Interop.WindowInteropHelper(host.Window).Handle;
        var requestedPaths = new List<string>(); var tray = new FakeTray();
        using var service = new ResidentWindowService(host.Window, settings, owner.SetWindowSuspended, requestedPaths.Add, (_, _, _) => tray);
        host.Window.Closing += (_, e) => { if (service.TryHide()) e.Cancel = true; };
        try
        {
            host.Window.Close();
            Assert(service.IsResident && !host.Window.IsVisible && !tray.Disposed, "Closing an enabled window must hide and retain its tray.");
            Assert(!model.IsTabVisible && !model.IsAutomaticRefreshEnabled, "Resident mode must suspend even AlwaysUpdate tabs.");
            int reads = model.Reads;
            Await(model.RequestAutomaticRefreshAsync()); Await(model.RefreshTagsAsync());
            Assert(model.Reads == reads, "Resident mode must not scan the hidden list or query tags.");
            foreach (var arguments in new[] { new[] { "--single-tab", path }, new[] { "--position", "10,20" }, new[] { ".\\別のフォルダー" }, new[] { "%TEMP%" } })
            {
                var special = ResidentActivation.TryForwardAsync(arguments, [Environment.ProcessId]); Await(special);
                Assert(!special.Result && service.IsResident, "Window-transfer flags and caller-relative paths must preserve an independent launch.");
            }
            // 一つの壊れた接続で、その後の起動要求を妨げない。
            var pipeName = (string)typeof(ResidentActivation).GetMethod("PipeName", BindingFlags.Static | BindingFlags.NonPublic)!.Invoke(null, [Environment.ProcessId])!;
            using (var invalid = new NamedPipeClientStream(".", pipeName, PipeDirection.InOut))
            { invalid.Connect(1000); invalid.Write(BitConverter.GetBytes(int.MaxValue)); }
            foreach (var packet in new[] { new byte[] { 2, 0 }, new byte[] { 1, 2 }, new byte[] { 1, 1, 255 } })
            {
                async Task<bool> InvalidRequest()
                {
                    using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(3));
                    using var pipe = new NamedPipeClientStream(".", pipeName, PipeDirection.InOut, PipeOptions.Asynchronous);
                    await pipe.ConnectAsync(timeout.Token);
                    await pipe.WriteAsync(BitConverter.GetBytes(packet.Length), timeout.Token);
                    await pipe.WriteAsync(packet, timeout.Token);
                    byte[] reply = new byte[1];
                    int read = await pipe.ReadAsync(reply, timeout.Token);
                    return read == 1 && reply[0] == 1;
                }
                var invalidRequest = InvalidRequest(); Await(invalidRequest);
                Assert(!invalidRequest.Result && service.IsResident, "Unknown versions, flags, and malformed UTF-8 must never activate the resident window.");
            }

            string externalPath = Path.Combine(Root, "外部からの 起動");
            string payload = Convert.ToBase64String(Encoding.UTF8.GetBytes(externalPath));
            var start = new ProcessStartInfo(Environment.ProcessPath!) { UseShellExecute = false, CreateNoWindow = true, WindowStyle = ProcessWindowStyle.Hidden, RedirectStandardOutput = true, RedirectStandardError = true };
            start.ArgumentList.Add("--client"); start.ArgumentList.Add(Environment.ProcessId.ToString()); start.ArgumentList.Add(payload);
            var timer = Stopwatch.StartNew();
            using var child = Process.Start(start)!;
            Until(() => host.Window.IsVisible);
            long restored = timer.ElapsedMilliseconds;
            var completed = child.WaitForExitAsync(); Await(completed);
            string output = child.StandardOutput.ReadToEnd(), error = child.StandardError.ReadToEnd();
            Assert(child.ExitCode == 0, "A second process must forward activation: " + output + error);
            using var result = JsonDocument.Parse(output.Trim());
            Assert(result.RootElement.GetProperty("accepted").GetBoolean() && !result.RootElement.GetProperty("wpfLoaded").GetBoolean(), "The forwarding process must finish before loading PresentationFramework.");
            Assert(requestedPaths.Single() == externalPath, "Unicode folder arguments must reach the resident window unchanged.");
            Assert(!service.IsResident && new System.Windows.Interop.WindowInteropHelper(host.Window).Handle == handle, "Warm reopening must reuse the original native window.");
            Assert(ReferenceEquals(row, model.Items.Single()) && ReferenceEquals(grid.SelectedItem, row), "Warm reopening must preserve the actual displayed row and selection.");
            Assert(model.IsTabVisible && model.IsAutomaticRefreshEnabled, "Reopening must resume selected and background policies.");
            Console.WriteLine($"WARM REOPEN: new process to existing window {restored} ms; client {result.RootElement.GetProperty("milliseconds").GetInt64()} ms; WPF loaded in client: false.");
            var visible = ResidentActivation.TryForwardAsync([], [Environment.ProcessId]); Await(visible);
            Assert(!visible.Result, "An already visible window must leave a new independent launch available.");
            Await(Task.Delay(600)); // 再表示時の保留更新を一度だけ反映する。
            Assert(model.Items.Single() == row && grid.SelectedItem == row, "The deferred refresh must preserve selection after reopening.");
            Assert(service.TryHide(), "The same window must be reusable for more than one resident cycle.");
            var competing = new[] { ResidentActivation.TryForwardAsync([], [Environment.ProcessId]), ResidentActivation.TryForwardAsync([], [Environment.ProcessId]) };
            Await(Task.WhenAll(competing));
            Assert(competing.Count(task => task.Result) == 1 && host.Window.IsVisible, "Concurrent launches must consume the hidden window at most once.");
            service.RequestExit();
            Assert(tray.Disposed, "Complete exit must release its icon.");
        }
        finally { model.CleanupTabResources(); }
    }

    private sealed class Host(FrameworkElement content) : IDisposable
    {
        internal Window Window { get; } = Create(content);
        private static Window Create(FrameworkElement element) { var window = UiChecks.Window(); window.Content = element; return window; }
        public void Dispose() { Window.Content = null; Window.Close(); }
    }
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern uint RegisterWindowMessage(string message);
    [DllImport("user32.dll")] private static extern IntPtr SendMessage(IntPtr hwnd, uint message, IntPtr wParam, IntPtr lParam);
}

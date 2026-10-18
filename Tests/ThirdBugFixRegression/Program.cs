using System.ComponentModel;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Data;
using System.Windows.Threading;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;

internal static class Program
{
    private static readonly string Root = Path.Combine(AppContext.BaseDirectory, "fixtures", Guid.NewGuid().ToString("N"));
    private static readonly List<ExplorerViewModel> Models = new();
    private static int checks;
    private static void Assert(bool value, string message) { checks++; if (!value) throw new InvalidOperationException(message); }
    private static void Run(Task task)
    {
        var watch = Stopwatch.StartNew();
        while (!task.IsCompleted) {
            if (watch.Elapsed > TimeSpan.FromSeconds(20)) throw new TimeoutException("Regression timed out.");
            Pump(); Thread.Sleep(1);
        }
        task.GetAwaiter().GetResult();
    }
    private static T Run<T>(Task<T> task) { Run((Task)task); return task.GetAwaiter().GetResult(); }
    private static void Pump()
    {
        var frame = new DispatcherFrame();
        Dispatcher.CurrentDispatcher.BeginInvoke(DispatcherPriority.ContextIdle, new Action(() => frame.Continue = false));
        Dispatcher.PushFrame(frame);
    }
    private static WindowSettingsService Settings() => new(Path.Combine(Root, Guid.NewGuid() + ".json"), new WindowSettings {
        IsNetworkPlacesWidgetEnabled = false, IsQuickAccessWidgetEnabled = false, IsRecentFilesWidgetEnabled = false
    });
    private static ExplorerViewModel Model(WindowSettingsService? settings = null)
    {
        var model = new ExplorerViewModel(new FileSystemService((_, _) => { }), windowSettingsService: settings ?? Settings());
        Models.Add(model); return model;
    }
    private static string[] Groups(ExplorerViewModel model) => model.FilteredItemsView!.Groups!.Cast<CollectionViewGroup>().Select(group => (string)group.Name).ToArray();
    private static (ExplorerPageViewModel Page, ExplorerTab First, ExplorerTab Second) Page(string firstPath, string secondPath)
    {
        var settings = Settings();
        var page = new ExplorerPageViewModel(new FileSystemService((_, _) => { }), windowSettingsService: settings);
        ExplorerTab Tab(string path) => new() { CurrentPath = path, ViewModel = Model(settings), IsItemsLoaded = true, Title = path };
        var first = Tab(firstPath); first.ViewModel.CurrentPath = firstPath;
        var second = Tab(secondPath); second.ViewModel.CurrentPath = secondPath;
        page.Tabs.Add(first); page.Tabs.Add(second); page.SelectedTab = first;
        return (page, first, second);
    }
    private static string[] Arguments(ProcessStartInfo info)
    {
        if (info.ArgumentList.Count > 0) return info.ArgumentList.ToArray();
        var argv = CommandLineToArgvW("test.exe " + info.Arguments, out int count);
        if (argv == IntPtr.Zero) throw new InvalidOperationException("Cannot parse Windows arguments.");
        try { return Enumerable.Range(1, count - 1).Select(i => Marshal.PtrToStringUni(Marshal.ReadIntPtr(argv, i * IntPtr.Size))!).ToArray(); }
        finally { LocalFree(argv); }
    }
    [DllImport("shell32.dll", CharSet = CharSet.Unicode)] private static extern IntPtr CommandLineToArgvW(string commandLine, out int count);
    [DllImport("kernel32.dll")] private static extern IntPtr LocalFree(IntPtr memory);

    [STAThread]
    private static int Main()
    {
        Directory.CreateDirectory(Root);
        var app = new Application { ShutdownMode = ShutdownMode.OnExplicitShutdown };
        SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
        string language = LocalizationHelper.CurrentLanguageCode;
        var audits = new (string Name, Action Check)[]
        {
            ("01 extensionless files are not folders", () => {
                var model = Model();
                model.Items.Add(new FileSystemItem { Name = "README", FullPath = @"C:\fixture\README", Size = 1 });
                model.Items.Add(new FileSystemItem { Name = "Folder", FullPath = @"C:\fixture\Folder", IsDirectory = true });
                model.SetGroupBy("Type");
                Assert(Groups(model).Length == 2 && Groups(model).Contains(LocalizationHelper.GetString("File")), "Type grouping must separate extensionless files from folders.");
            }),
            ("02 language changes refresh group headings", () => {
                LocalizationHelper.CurrentLanguageCode = "ja-JP";
                var model = Model(); model.Items.Add(new FileSystemItem { Name = "Folder", IsDirectory = true }); model.SetGroupBy("Type");
                var before = Groups(model).Single();
                LocalizationHelper.CurrentLanguageCode = "en-US"; Pump();
                Assert(Groups(model).Single() == LocalizationHelper.GetString("Folder") && Groups(model).Single() != before, "Existing group headings must follow the new application language.");
            }),
            ("03 non-BMP names group by Unicode character", () => {
                var model = Model(); model.Items.Add(new FileSystemItem { Name = "𠮷田.txt", Size = 1 });
                model.Items.Add(new FileSystemItem { Name = "𝟜.txt", Size = 1 }); model.SetGroupBy("Name");
                Assert(Groups(model).Contains("𠮷") && Groups(model).Contains("0-9"), "Supplementary letters and digits must not be classified as punctuation.");
            }),
            ("04 future dates are not this week", () => {
                var model = Model(); model.Items.Add(new FileSystemItem { Name = "future.txt", LastModified = DateTime.Today.AddYears(2), Size = 1 });
                model.SetGroupBy("DateModified");
                Assert(Groups(model).Single() == LocalizationHelper.GetString("FutureDateGroup"), "A timestamp years ahead must not be grouped under This Week.");
            }),
            ("05 home refresh leaves unrelated caches intact", () => {
                const string path = @"C:\cloud\file.txt";
                var cache = new CloudStatusCache(p => CloudStatusResult.FromShell(p, 0, 19, 1));
                var result = Run(cache.GetAsync(path, default))!.Value;
                using var session = new CloudStatusSession(() => Task.FromResult<IReadOnlyList<(string, string)>>([]), cache);
                session.Refresh();
                Assert(cache.IsCurrent(path, result.Version), "Refreshing an empty Home path must not invalidate every cloud cache entry.");
                int invalidations = 0; void Invalidated(string? _) => invalidations++;
                ShellOverlayCache.Shared.Invalidated += Invalidated;
                try {
                    var model = Model(); model.NavigationRedirect = (_, _) => Task.FromResult(model);
                    Run(model.Refresh());
                    Assert(invalidations == 0, "Home refresh must not globally invalidate other tabs' Shell overlays.");
                } finally { ShellOverlayCache.Shared.Invalidated -= Invalidated; }
            }),
            ("06 move-to-window acts on the requested tab", () => {
                string a = Path.Combine(Root, "a"), b = Path.Combine(Root, "b"); Directory.CreateDirectory(a); Directory.CreateDirectory(b);
                var (page, first, second) = Page(a, b); ProcessStartInfo? info = null;
                page.NewWindowLauncherOverride = launched => info = launched;
                page.MoveTabToNewWindow(second, null);
                Assert(info != null && Arguments(info).Contains(b) && page.Tabs.Contains(first) && !page.Tabs.Contains(second), "Moving a background tab must not remove or open the active neighbor.");
                Assert(page.SelectedTab == first, "Moving a background tab must preserve the selected tab.");
            }),
            ("07 moving Home preserves Home", () => {
                var (page, home, _) = Page("", Root); ProcessStartInfo? info = null;
                page.NewWindowLauncherOverride = launched => info = launched; page.MoveTabToNewWindow(home, null);
                Assert(info != null && Arguments(info).SequenceEqual(["--single-tab"]), "A moved Home tab must remain Home instead of opening the user-profile directory.");
            }),
            ("08 launch failure preserves source tab", () => {
                var (page, first, second) = Page(Root, Root); bool launched = false;
                page.NewWindowLauncherOverride = _ => { launched = true; throw new System.ComponentModel.Win32Exception("injected launch failure"); };
                page.MoveTabToNewWindow(first, null);
                Assert(launched && page.Tabs.Contains(first) && page.Tabs.Contains(second) && page.SelectedTab == first, "Failed launch must preserve the source tab, selection and view model.");
            }),
            ("09 window position uses unambiguous numbers", () => {
                var previous = CultureInfo.CurrentCulture;
                try {
                    CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("fr-FR");
                    var (page, first, _) = Page(Root, Root); ProcessStartInfo? info = null;
                    page.NewWindowLauncherOverride = launched => info = launched;
                    page.MoveTabToNewWindow(first, new Point(100.5, 200.25));
                    var args = Arguments(info!); int index = Array.IndexOf(args, "--position");
                    Assert(index >= 0 && args[index + 1] == "100.5,200.25", "Comma-decimal cultures must not produce four comma-separated coordinates.");
                    Assert(WindowLaunchPosition.TryParse(args[index + 1], out var position) && position == new Point(100.5, 200.25), "The receiver must decode invariant coordinates under the same culture.");
                    foreach (var invalid in new[] { "100,5,200,25", "NaN,100", "100,Infinity", "1e999,2", "", "1" })
                        Assert(!WindowLaunchPosition.TryParse(invalid, out _), "Invalid coordinates must not reach WPF window placement: " + invalid);
                } finally { CultureInfo.CurrentCulture = previous; }
            }),
            ("10 move-to-window retains virtual navigation paths", () => {
                const string path = "shell:RecycleBinFolder";
                var (page, first, _) = Page(path, Root); ProcessStartInfo? info = null;
                page.NewWindowLauncherOverride = launched => info = launched; page.MoveTabToNewWindow(first, null);
                Assert(info != null && Arguments(info).Contains(path), "Virtual folder paths must not be discarded by a filesystem existence check.");
            })
        };
        int failures = 0;
        try {
            foreach (var audit in audits) {
                try { audit.Check(); Console.WriteLine("PASS " + audit.Name); }
                catch (Exception ex) { failures++; Console.WriteLine("FAIL " + audit.Name + ": " + ex.Message); }
            }
            Console.WriteLine($"{audits.Length - failures}/{audits.Length} audits; {checks} assertions; {failures} failures.");
            return failures == 0 ? 0 : 1;
        } finally {
            foreach (var model in Models) model.CleanupTabResources();
            LocalizationHelper.CurrentLanguageCode = language;
            app.Shutdown(); Directory.Delete(Root, true);
        }
    }
}

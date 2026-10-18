using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Threading;
using FastExplorer.Helpers;
using FastExplorer.Helpers.Converter;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;

internal static class Program
{
    private static readonly string Root = Path.Combine(AppContext.BaseDirectory, "fixtures", Guid.NewGuid().ToString("N"));
    private static readonly List<ExplorerViewModel> Models = [];
    private static int checks;
    private static void Assert(bool condition, string message) { checks++; if (!condition) throw new InvalidOperationException(message); }
    private static T Run<T>(Task<T> task) { Run((Task)task); return task.GetAwaiter().GetResult(); }
    private static void Run(Task task)
    {
        var watch = Stopwatch.StartNew();
        while (!task.IsCompleted) {
            if (watch.Elapsed > TimeSpan.FromSeconds(30)) throw new TimeoutException("Regression timed out.");
            var frame = new DispatcherFrame();
            Dispatcher.CurrentDispatcher.BeginInvoke(DispatcherPriority.ContextIdle, new Action(() => frame.Continue = false));
            Dispatcher.PushFrame(frame); Thread.Sleep(1);
        }
        task.GetAwaiter().GetResult();
    }
    private static ExplorerViewModel Model()
    {
        var settings = new WindowSettingsService(Path.Combine(Root, Guid.NewGuid() + ".json"), new WindowSettings {
            IsNetworkPlacesWidgetEnabled = false, IsQuickAccessWidgetEnabled = false, IsRecentFilesWidgetEnabled = false
        });
        var model = new ExplorerViewModel(new FileSystemService((_, _) => { }), windowSettingsService: settings);
        Models.Add(model); return model;
    }
    private static Window Window() => new() { Width = 1100, Height = 650, ShowInTaskbar = false, ShowActivated = false };

    private static void CheckResidentActivation(Type type)
    {
        int calls = 0;
        Func<string?, CancellationToken, Task<bool>> callback = (_, _) => {
            if (Interlocked.Increment(ref calls) == 1) throw new InvalidOperationException("injected activation failure");
            return Task.FromResult(true);
        };
        using var activation = (IDisposable)type.GetConstructors(BindingFlags.Instance | BindingFlags.NonPublic).Single().Invoke([callback]);
        type.GetMethod("SetAvailable", BindingFlags.Instance | BindingFlags.NonPublic)!.Invoke(activation, [true]);
        var forward = type.GetMethod("TryForwardAsync", BindingFlags.Static | BindingFlags.NonPublic)!;
        bool Send() => Run((Task<bool>)forward.Invoke(null, [new[] { Root }, new[] { Environment.ProcessId }])!);
        bool first = Send(), second = Send();
        var completion = (Task)type.GetProperty("Completion", BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(activation)!;
        Assert(!first && second && calls == 2 && !completion.IsCompleted,
            $"One failed activation must not disable reopening. first={first}, second={second}, calls={calls}, listener={completion.Status}, error={completion.Exception?.GetBaseException().Message}");
    }

    [STAThread]
    private static int Main(string[] args)
    {
        Directory.CreateDirectory(Root);
        var app = new Application { ShutdownMode = ShutdownMode.OnExplicitShutdown };
        SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
        var culture = CultureInfo.CurrentCulture; var language = LocalizationHelper.CurrentLanguageCode;
        var audits = new (string Name, Action Check)[] {
            ("01 rename rejects names normalized to different paths", () => {
                var directory = Path.Combine(Root, "rename"); Directory.CreateDirectory(directory);
                foreach (bool folder in new[] { false, true }) {
                    var source = Path.Combine(directory, folder ? "source-folder" : "source-file.txt");
                    if (folder) Directory.CreateDirectory(source); else File.WriteAllText(source, "original");
                    int movedTags = 0; var service = new FileSystemService((_, _) => movedTags++);
                    Assert(!service.RenameItem(source, "renamed. ") && (folder ? Directory.Exists(source) : File.Exists(source)) && movedTags == 0,
                        "An invalid rename must not move the source or rewrite its tag path.");
                    Assert(service.RenameItem(source, folder ? "valid-folder" : "valid-file.txt") && movedTags == 1, "Valid renaming must remain supported.");
                }
            }),
            ("02 application dates use a stable calendar", () => {
                try {
                    LocalizationHelper.CurrentLanguageCode = "ja-JP"; CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("th-TH");
                    Assert(DateFormatHelper.FormatDate(new DateTime(2020, 2, 3), DateFormatType.App) == "2020年02月03日",
                        "Japanese application dates must not use a Buddhist year from the OS culture.");
                } finally { CultureInfo.CurrentCulture = culture; LocalizationHelper.CurrentLanguageCode = language; }
            }),
            ("03 UTC and local instants share date groups", () => {
                var local = DateTime.SpecifyKind(DateTime.Today, DateTimeKind.Local); var model = Model();
                model.Items.Add(new FileSystemItem { Name = "utc.txt", LastModified = local.ToUniversalTime(), Size = 1 });
                model.Items.Add(new FileSystemItem { Name = "local.txt", LastModified = local, Size = 1 }); model.SetGroupBy("DateModified");
                var groups = model.FilteredItemsView!.Groups!.Cast<CollectionViewGroup>().ToArray();
                Assert(groups.Length == 1 && (string)groups[0].Name == LocalizationHelper.GetString("Today"),
                    "UTC midnight offsets must not split the same local day into Today and Yesterday.");
            }),
            ("04 created-date sorting uses creation timestamps", () => {
                foreach (int count in new[] { 2, 160 }) {
                    var directory = Path.Combine(Root, "created-" + count); Directory.CreateDirectory(directory);
                    for (int i = 0; i < count; i++) {
                        var file = Path.Combine(directory, $"file-{i:D3}.txt"); File.WriteAllText(file, "data");
                        File.SetCreationTimeUtc(file, new DateTime(2010, 1, 1, 0, 0, 0, DateTimeKind.Utc).AddDays(i));
                        File.SetLastWriteTimeUtc(file, new DateTime(2020, 1, 1, 0, 0, 0, DateTimeKind.Utc).AddDays(-i));
                    }
                    var model = Model(); foreach (var item in new FileSystemService((_, _) => { }).GetItems(directory)) model.Items.Add(item);
                    model.SortByColumn("DateCreated"); Run(model.PendingSort);
                    Assert(model.Items.Select(item => item.Name).SequenceEqual(Enumerable.Range(0, count).Select(i => $"file-{i:D3}.txt")),
                        "Created-date ordering must differ from modified-date ordering for " + count + " rows.");
                    model.SortByColumn("DateCreated"); Run(model.PendingSort);
                    Assert(model.Items.First().Name == $"file-{count - 1:D3}.txt", "Created-date descending order must work too.");
                }
            }),
            ("05 invalid saved dimensions cannot crash restoration", () => {
                var window = Window();
                try {
                    MainWindowPlacement.Apply(window, new WindowSettings { Width = double.PositiveInfinity, Height = 800 }, new Rect(0, 0, 1920, 1080), 800, 600);
                    Assert(double.IsFinite(window.Width) && window.Width >= 800 && window.Height == 800, "A corrupt width must not prevent a valid height from restoring.");
                } finally { window.Close(); }
            }),
            ("06 restored positions include negative monitor coordinates", () => {
                var window = Window();
                try {
                    MainWindowPlacement.Apply(window, new WindowSettings { Left = -900, Top = 50, Width = 900, Height = 650 },
                        new Rect(-1920, 0, 3840, 1080), 800, 600);
                    Assert(window.WindowStartupLocation == WindowStartupLocation.Manual && window.Left == -900 && window.Top == 50,
                        "A valid saved position on a monitor left of the primary display must be retained.");
                } finally { window.Close(); }
            }),
            ("07 resident activation survives a failed callback", () => CheckResidentActivation(typeof(ResidentActivation))),
            ("08 opening the sorting dialog does not create folders", () => {
                var desktop = Path.Combine(Root, "desktop"); Directory.CreateDirectory(desktop);
                var model = new FileSortDialogViewModel(new FileSystemService((_, _) => { }), null, desktop, Path.Combine(Root, "no-documents"));
                Assert(!Directory.EnumerateFileSystemEntries(desktop).Any(), "Opening and canceling the dialog must leave the desktop unchanged.");
                var today = model.SortFolders.Single(item => item.Path.StartsWith(desktop + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase));
                var source = Path.Combine(Root, "sort-me.txt"); File.WriteAllText(source, "data"); model.SourceFilePath = source; model.SelectedFolder = today;
                Run(model.MoveToSelectedFolderCommand.ExecuteAsync(null));
                Assert(!File.Exists(source) && File.ReadAllText(Path.Combine(today.Path, "sort-me.txt")) == "data", "Choosing Today must still create its destination and move the file.");
            }),
            ("09 selection wildcard casing is culture-independent", () => {
                try {
                    CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("tr-TR");
                    var match = typeof(ExplorerPage).GetMethod("MatchWildcard", BindingFlags.NonPublic | BindingFlags.Static)!;
                    Assert((bool)match.Invoke(null, ["FILE.TXT", "file.*"])!, "Selection must use the same case rules as Windows filename filtering under Turkish culture.");
                    Assert((bool)match.Invoke(null, ["file.txt", "f?le.*"])! && !(bool)match.Invoke(null, ["file.txt", "*.png"])!, "Wildcard matching must retain ? and non-match behavior.");
                } finally { CultureInfo.CurrentCulture = culture; }
            }),
            ("10 view-mode radio bindings support reverse updates", () => {
                var converter = new ViewModeToBooleanConverter();
                Assert((ViewMode)converter.ConvertBack(true, typeof(ViewMode), ViewMode.List, CultureInfo.InvariantCulture) == ViewMode.List,
                    "A checked view-mode indicator must update its bound mode without throwing.");
                Assert(ReferenceEquals(converter.ConvertBack(false, typeof(ViewMode), ViewMode.List, CultureInfo.InvariantCulture), Binding.DoNothing), "Unchecking a previous mode must not overwrite the newly selected mode.");
                var model = Model(); model.ViewMode = ViewMode.Details;
                var radio = new RadioButton(); radio.SetBinding(RadioButton.IsCheckedProperty, new Binding(nameof(model.ViewMode)) {
                    Source = model, Converter = converter, ConverterParameter = ViewMode.List, Mode = BindingMode.TwoWay
                });
                radio.SetCurrentValue(RadioButton.IsCheckedProperty, true);
                Assert(model.ViewMode == ViewMode.List, "The real TwoWay radio binding must propagate a user check.");
                radio.SetCurrentValue(RadioButton.IsCheckedProperty, false);
                Assert(model.ViewMode == ViewMode.List, "A false radio update must leave the chosen mode intact.");
            })
        };
        if (args is ["--resident-baseline", var assemblyPath])
        {
            var context = new System.Runtime.Loader.AssemblyLoadContext("resident-baseline", isCollectible: true);
            var assembly = context.LoadFromAssemblyPath(Path.GetFullPath(assemblyPath));
            audits = [("07 resident activation against saved baseline", () => CheckResidentActivation(assembly.GetType("FastExplorer.Services.ResidentActivation")!))];
        }
        int failures = 0;
        try {
            foreach (var audit in audits) {
                try { audit.Check(); Console.WriteLine("PASS " + audit.Name); }
                catch (Exception ex) { failures++; Console.WriteLine("FAIL " + audit.Name + ": " + (ex.InnerException ?? ex).Message); }
            }
            Console.WriteLine($"{audits.Length - failures}/{audits.Length} audits; {checks} assertions; {failures} failures.");
            return failures == 0 ? 0 : 1;
        } finally {
            foreach (var model in Models) model.CleanupTabResources();
            CultureInfo.CurrentCulture = culture; LocalizationHelper.CurrentLanguageCode = language;
            app.Shutdown(); Directory.Delete(Root, true);
        }
    }
}

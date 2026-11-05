using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Windows;
using System.Windows.Threading;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.ViewModels.Windows;

internal static partial class Program
{
    private const BindingFlags Private = BindingFlags.Instance | BindingFlags.NonPublic;
    private static readonly string Root = Path.Combine(Path.GetTempPath(), "FastExplorer-file-io-" + Guid.NewGuid());
    private static readonly List<ExplorerViewModel> Models = new();
    private static int checks;
    private static void Assert(bool value, string message) { checks++; if (!value) throw new InvalidOperationException(message); }
    private static void Run(Task task)
    {
        var timer = Stopwatch.StartNew();
        while (!task.IsCompleted) {
            if (timer.Elapsed > TimeSpan.FromSeconds(60)) throw new TimeoutException("File I/O timed out.");
            var frame = new DispatcherFrame();
            Dispatcher.CurrentDispatcher.BeginInvoke(DispatcherPriority.Background, new Action(() => frame.Continue = false));
            Dispatcher.PushFrame(frame); Thread.Sleep(1);
        }
        task.GetAwaiter().GetResult();
    }
    private static bool InputGate()
    {
        using var gate = new ManualResetEventSlim();
        var input = Application.Current.Dispatcher.InvokeAsync(() => gate.Set(), DispatcherPriority.Input);
        bool replied = gate.Wait(TimeSpan.FromSeconds(3)); if (!replied) input.Abort(); return replied;
    }
    private sealed class ConfirmingService : FileSystemService
    {
        public int ConfirmationThread;
        public bool InputReplied;
        public ConfirmingService() : base((_, _) => { }) { }
        protected override Task<string> ConfirmOverwriteAsync(string from, string to)
        {
            ConfirmationThread = Environment.CurrentManagedThreadId;
            InputReplied = InputGate(); return Task.FromResult("Yes");
        }
    }
    private static ExplorerViewModel Model(string parent)
    {
        var settings = (WindowSettingsService)Activator.CreateInstance(typeof(WindowSettingsService), Private, null,
            [Path.Combine(Root, Guid.NewGuid() + ".json"), null], null)!;
        var model = new MetadataFreeModel(settings)
            { CurrentPath = parent, IsHomePage = false };
        Models.Add(model); return model;
    }
    private sealed class MetadataFreeModel(WindowSettingsService settings)
        : ExplorerViewModel(new FileSystemService((_, _) => { }), windowSettingsService: settings)
    {
        protected override Task LoadTagsForItemsAsync(List<FileSystemItem> items, CancellationToken ct) => Task.CompletedTask;
    }
    [STAThread]
    private static int Main(string[] args)
    {
        Directory.CreateDirectory(Root);
        var app = new Application { ShutdownMode = ShutdownMode.OnExplicitShutdown };
        SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
        int ui = Environment.CurrentManagedThreadId, audits = 0, failures = 0;
        // Navigation commands can resolve the shared service as well as the per-model service.
        var shared = (WindowSettingsService)FastExplorer.App.Services.GetService(typeof(WindowSettingsService))!;
        var field = typeof(WindowSettingsService).GetField("_settingsFilePath", Private)!;
        var userPath = (string)field.GetValue(shared)!;
        var userBytes = File.Exists(userPath) ? File.ReadAllBytes(userPath) : null;
        var userTime = File.Exists(userPath) ? File.GetLastWriteTimeUtc(userPath) : DateTime.MinValue;
        field.SetValue(shared, Path.Combine(Root, "shared-settings.json"));
        typeof(WindowSettingsService).GetField("_settings", Private)!.SetValue(shared, new WindowSettings());
        typeof(WindowSettingsService).GetField("_preserveUnreadSettings", Private)!.SetValue(shared, false);
        void Audit(string name, Action action) {
            audits++; try { action(); Console.WriteLine("PASS " + name); }
            catch (Exception ex) { failures++; Console.WriteLine("FAIL " + name + ": " + (ex.InnerException ?? ex).Message); }
        }
        var tracker = typeof(FileSystemService).Assembly.GetType("FastExplorer.Services.BackgroundFileWork")!;
        bool FileWorkIsRunning() => (bool)tracker.GetProperty("IsRunning", BindingFlags.Static | BindingFlags.NonPublic)!.GetValue(null)!;
        Task DrainFileWork() => (Task)tracker.GetMethod("WaitForCompletionAsync", BindingFlags.Static | BindingFlags.NonPublic)!.Invoke(null, null)!;
        string FileAt(string name, string content) { var p = Path.Combine(Root, name); Directory.CreateDirectory(Path.GetDirectoryName(p)!); File.WriteAllText(p, content); return p; }
        try {
            if (args.Contains("--file-open-only"))
            {
                Audit("failed Shell open does not throw or record a recent file", () =>
                {
                    var model = Model(Root);
                    int launchExceptions = 0, recentReads = 0;
                    typeof(ExplorerViewModel).GetProperty("RecentFileMetadataReader", Private)!.SetValue(model,
                        (Func<string, FileSystemItem>)(_ => { Interlocked.Increment(ref recentReads); return new(); }));
                    EventHandler<System.Runtime.ExceptionServices.FirstChanceExceptionEventArgs> observe = (_, e) =>
                    {
                        if (e.Exception is System.ComponentModel.Win32Exception)
                            Interlocked.Increment(ref launchExceptions);
                    };
                    AppDomain.CurrentDomain.FirstChanceException += observe;
                    try
                    {
                        Run(model.NavigateToItemCommand.ExecuteAsync(new FileSystemItem
                            { Name = "missing.zip", FullPath = Path.Combine(Root, "missing.zip") }));
                    }
                    finally { AppDomain.CurrentDomain.FirstChanceException -= observe; }
                    Assert(launchExceptions == 0, "The Shell failure must not throw a managed Win32Exception.");
                    Assert(recentReads == 0, "An unsuccessful launch must not record a recent file.");
                });
                Console.WriteLine($"File open checks: {checks}, failures: {failures}");
                return failures == 0 ? 0 : 1;
            }
            if (args.Contains("--rename-baseline"))
            {
                CheckRenameBaseline();
                return 0;
            }
            if (args.Contains("--rename-only"))
            {
                Audit("rename native errors, metadata binding, retry and history", CheckRenameSafety);
#if DEBUG
                Audit("blocked native/provider stage leaves Dispatcher responsive", CheckRenameProviderWait);
#endif
                Audit("slow rename duplicate/history safety", CheckAsyncRename);
                Console.WriteLine($"Rename checks: {checks}, failures: {failures}");
                return failures == 0 ? 0 : 1;
            }
            if (args.Contains("--one-drive-rename"))
            {
                var index = Array.IndexOf(args, "--one-drive-rename");
                var existing = args.Length > index + 1 ? args[index + 1] : null;
                Audit("dedicated OneDrive local file rename", () => CheckOneDriveRename(existing));
                Console.WriteLine($"OneDrive rename checks: {checks}, failures: {failures}");
                return failures == 0 ? 0 : 1;
            }
            Audit("SMB rename releases UI, rejects duplicates and preserves history/errors", CheckAsyncRename);
            Audit("rename native errors, metadata binding, retry and history", CheckRenameSafety);
#if DEBUG
            Audit("blocked native/provider stage leaves Dispatcher responsive", CheckRenameProviderWait);
#endif
            Audit("copy/delete results reconcile without watchers across tabs and navigation", CheckOperationChanges);
            Audit("copy overwrite confirmation resumes off UI", () => {
                var from = FileAt("copy/source.txt", "new content"); var to = FileAt("copy/target/source.txt", "old content");
                var service = new ConfirmingService(); var task = service.CopyItemAsync(from, Path.GetDirectoryName(to)!); Run(task);
                Assert(task.Result && File.ReadAllText(to) == "new content", "Copy must complete with consent.");
                Assert(service.ConfirmationThread != ui && service.InputReplied, "Copy must release UI even after metadata capture and before confirmation.");
                Assert(File.ReadAllText(from) == "new content", "Copy must preserve its source.");
            });
            Audit("history copy releases UI and preserves undo eligibility", () => {
                var from = FileAt("history/source.txt", "new content"); var to = FileAt("history/target/source.txt", "old content");
                var service = new ConfirmingService();
                var task = (Task<(bool Success, CopyOperation? History)>)typeof(FileSystemService).GetMethod("CopyItemWithHistoryAsync", Private)!.Invoke(service, [from, Path.GetDirectoryName(to)!, false])!;
                Run(task); Assert(task.Result.Success && task.Result.History == null && service.InputReplied && service.ConfirmationThread != ui, "History copies must run outside UI and exclude overwrites from undo.");
                var fresh = Path.Combine(Root, "history/fresh");
                task = (Task<(bool Success, CopyOperation? History)>)typeof(FileSystemService).GetMethod("CopyItemWithHistoryAsync", Private)!.Invoke(service, [from, fresh, false])!;
                Run(task); Assert(task.Result.Success && task.Result.History != null, "New copies must still record history.");
                var history = new UndoRedoService(); history.AddOperation(task.Result.History!); Run(history.UndoAsync());
                Assert(!File.Exists(Path.Combine(fresh, "source.txt")) && File.ReadAllText(from) == "new content" && File.ReadAllText(to) == "new content", "Undo must remove only the new copy and preserve unrelated destinations.");
            });
            Audit("move native work and tag updates release UI", () => {
                var from = FileAt("move/source.txt", "move content"); var parent = Path.Combine(Root, "move/target");
                int thread = ui; bool input = false;
                var service = new FileSystemService((_, _) => { thread = Environment.CurrentManagedThreadId; input = InputGate(); });
                var task = service.MoveItemAsync(from, parent); Run(task);
                Assert(task.Result && !File.Exists(from) && File.ReadAllText(Path.Combine(parent, "source.txt")) == "move content", "Move must preserve contents.");
                Assert(thread != ui && input, "Native move and tag callbacks must not occupy the UI thread.");
            });
            Audit("shutdown waits for outstanding file mutations", () => {
                var from = FileAt("shutdown/source.txt", "finish me");
                using var entered = new ManualResetEventSlim(); using var release = new ManualResetEventSlim();
                var service = new FileSystemService((_, _) => { entered.Set(); if (!release.Wait(TimeSpan.FromSeconds(10))) throw new TimeoutException(); });
                var task = service.MoveItemAsync(from, Path.Combine(Root, "shutdown/target"));
                try {
                    Assert(entered.Wait(TimeSpan.FromSeconds(3)), "Move must reach its background stage.");
                    var drain = DrainFileWork();
                    Assert(FileWorkIsRunning() && !drain.IsCompleted, "Closing must wait until the mutation really finishes.");
                    var input = app.Dispatcher.InvokeAsync(() => { }, DispatcherPriority.Input); Run(input.Task);
                    Assert(!task.IsCompleted, "The wait must leave UI responsive while native work is pending.");
                    release.Set(); Run(drain); Run(task);
                    Assert(task.Result && !FileWorkIsRunning(), "Completed work must not prevent a later close.");
                } finally { release.Set(); Run(task); }
            });
            Audit("directory copy returns while input is queued", () => {
                var source = Path.Combine(Root, "tree/source"); Directory.CreateDirectory(source);
                for (int i = 0; i < 500; i++) File.WriteAllText(Path.Combine(source, i + ".txt"), "payload " + i);
                bool input = false; app.Dispatcher.BeginInvoke(DispatcherPriority.Input, new Action(() => input = true));
                var task = new FileSystemService((_, _) => { }).CopyItemAsync(source, Path.Combine(Root, "tree/target"));
                Assert(!task.IsCompleted, "A large copy must return before all synchronous file I/O finishes.");
                Run(task); Assert(task.Result && input, "Input must be processed during directory copying.");
                Assert(Directory.GetFiles(Path.Combine(Root, "tree/target/source")).Length == 500, "Every file must be copied.");
            });
            Audit("async properties keep metadata and reject replaced targets", () => {
                var path = FileAt("properties.txt", "metadata");
                var task = PropertiesDialogViewModel.LoadAsync(path); Run(task); var model = task.Result;
                Assert(model.FileSize == 8 && model.ItemName == "properties.txt" && model.SecurityInfo.Count > 0, "Background metadata and ACL loading must remain complete.");
                File.Move(path, path + ".original"); File.WriteAllText(path, "replacement"); var before = File.GetAttributes(path);
                int publishedOn = 0; model.PropertyChanged += (_, e) => { if (e.PropertyName == nameof(model.ErrorMessage)) publishedOn = Environment.CurrentManagedThreadId; };
                model.IsHidden = true; Run(model.SaveAttributesCommand.ExecuteAsync(null));
                Assert(File.GetAttributes(path) == before && model.ErrorMessage.Length > 0, "Async saving must reject replacement files.");
                Assert(publishedOn == ui, "Attribute error publication must stay on the UI thread.");
                File.Delete(path); File.Move(path + ".original", path); Run(model.SaveAttributesCommand.ExecuteAsync(null));
                Assert(File.GetAttributes(path).HasFlag(FileAttributes.Hidden) && model.ErrorMessage.Length == 0, "The original target must remain retryable.");
                File.SetAttributes(path, FileAttributes.Normal);
            });
            var gate = (SemaphoreSlim)typeof(ExplorerViewModel).GetField("NewItemWorker", BindingFlags.Static | BindingFlags.NonPublic)!.GetValue(null)!;
            foreach (bool folder in new[] { true, false }) Audit("new " + (folder ? "folder" : "text") + " captures destination and suppresses late rename", () => {
                var parent = Path.Combine(Root, folder ? "folder-create" : "text-create"); var other = parent + "-other";
                Directory.CreateDirectory(parent); Directory.CreateDirectory(other); var model = Model(parent); int notifications = 0;
                model.NewItemCreated += (_, _) => notifications++;
                gate.Wait(); Task<string?> task;
                try {
                    task = folder ? model.CreateNewFolderAsync() : model.CreateNewTextFileAsync();
                    Assert(!task.IsCompleted, "Creation must yield while another creation is pending.");
                    Assert(FileWorkIsRunning() && !DrainFileWork().IsCompleted, "Queued creation must also be tracked for shutdown.");
                    var input = app.Dispatcher.InvokeAsync(() => model.CurrentPath = other, DispatcherPriority.Input); Run(input.Task);
                } finally { gate.Release(); }
                Run(task); Assert(task.Result == null && notifications == 0, "A late result must not rename in the newly opened folder.");
                Assert(Directory.GetFileSystemEntries(parent).Length == 1 && Directory.GetFileSystemEntries(other).Length == 0, "Create in the originally requested folder only.");
            });
            Audit("concurrent tabs create different names and notify on UI", () => {
                var parent = Path.Combine(Root, "parallel"); Directory.CreateDirectory(parent);
                var one = Model(parent); var two = Model(parent); var threads = new List<int>();
                one.NewItemCreated += (_, _) => threads.Add(Environment.CurrentManagedThreadId);
                two.NewItemCreated += (_, _) => threads.Add(Environment.CurrentManagedThreadId);
                var tasks = new[] { one.CreateNewFolderAsync(), two.CreateNewFolderAsync(), one.CreateNewTextFileAsync(), two.CreateNewTextFileAsync() };
                Run(Task.WhenAll(tasks)); Assert(tasks.All(t => t.Result != null) && tasks.Select(t => t.Result).Distinct().Count() == 4, "Concurrent requests must not reuse names.");
                Assert(threads.Count == 4 && threads.All(t => t == ui), "New-item notifications must return to UI.");
            });
            foreach (bool folder in new[] { true, false }) Audit("new-item command refresh retains its own rename notification: " + folder, () => {
                var parent = Path.Combine(Root, "command-" + folder); Directory.CreateDirectory(parent); var model = Model(parent);
                string? created = null; int publishedOn = 0;
                model.NewItemCreated += (_, path) => { created = path; publishedOn = Environment.CurrentManagedThreadId; };
                Run(folder ? model.CreateNewFolderCommand.ExecuteAsync(null) : model.CreateNewFileCommand.ExecuteAsync(null));
                Assert(created != null && model.Items.Any(i => i.FullPath == created), "The command's own refresh must not suppress its new-item notification.");
                Assert(publishedOn == ui && model.CurrentPath == parent, "Command notification must remain on UI in the requested folder.");
            });
        } finally {
            foreach (var model in Models) typeof(ExplorerViewModel).GetMethod("CleanupTabResources", Private)!.Invoke(model, null);
            Assert(userBytes == null ? !File.Exists(userPath) : File.ReadAllBytes(userPath).SequenceEqual(userBytes) && File.GetLastWriteTimeUtc(userPath) == userTime, "User settings must remain unchanged.");
            app.Shutdown();
            var resolved = Path.GetFullPath(Root);
            if (Path.GetDirectoryName(resolved) == Path.TrimEndingDirectorySeparator(Path.GetFullPath(Path.GetTempPath())) && Path.GetFileName(resolved).StartsWith("FastExplorer-file-io-")) Directory.Delete(resolved, true);
        }
        Console.WriteLine($"{audits} audits, {checks} assertions, {failures} failures."); return failures == 0 ? 0 : 1;
    }
}

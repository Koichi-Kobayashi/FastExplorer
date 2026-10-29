using System.Collections.Concurrent;
using System.ComponentModel;
using System.Diagnostics.Tracing;
using System.IO;
using System.Reflection;
using System.Windows.Controls;
using System.Windows.Data;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;

internal static partial class Program
{
    private static Task StartRename(FileSystemService service, string path, string name) =>
        (Task)typeof(FileSystemService).GetMethod("RenameItemWithHistoryAsync", Private)!.Invoke(service, [path, name])!;
    private static object RenameResult(Task task) => task.GetType().GetProperty("Result")!.GetValue(task)!;
    private static T RenameProperty<T>(object result, string name) => (T)result.GetType().GetProperty(name)!.GetValue(result)!;

    private static void CheckRenameBaseline()
    {
        var path = Path.Combine(Root, "baseline-in-use.txt"); File.WriteAllText(path, "baseline content");
        using var held = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
        var task = StartRename(new FileSystemService((_, _) => { }), path, "changed.txt"); Run(task);
        var result = RenameResult(task);
        Console.WriteLine("Baseline sharing violation message: " + RenameProperty<string>(result, "Error"));
        Assert(!RenameProperty<bool>(result, "Success") && File.Exists(path), "Baseline must retain the locked original.");
    }

    private static void CheckRenameSafety()
    {
        LocalizationHelper.CurrentLanguageCode = "ja-JP";
        var format = typeof(FileSystemService).Assembly.GetType("FastExplorer.Services.RenameErrors")!.GetMethod("Message", BindingFlags.Static | BindingFlags.NonPublic)!;
        foreach (var (code, key) in new[] { (32,"RenameErrorInUse"), (33,"RenameErrorInUse"), (5,"RenameErrorAccessDenied"),
            (80,"RenameErrorAlreadyExists"), (183,"RenameErrorAlreadyExists"), (2,"RenameErrorNotFound"), (3,"RenameErrorNotFound"), (206,"RenameErrorPathTooLong") })
        {
            var wrapped = new IOException("移動する対象を保護できませんでした。", new Win32Exception(code));
            Assert((string)format.Invoke(null, [wrapped])! == LocalizationHelper.GetString(key), "Native cause survives move/lease wrapper: " + code);
            var hresult = new IOException("internal error", unchecked((int)(0x80070000u | (uint)code)));
            Assert((string)format.Invoke(null, [hresult])! == LocalizationHelper.GetString(key), "HRESULT cause: " + code);
        }
        Assert((string)format.Invoke(null, [new IOException("open file, cause unknown")])! == LocalizationHelper.GetString("RenameErrorFailed"), "Unknown failures must not claim that a file is in use");
        var parent = Path.Combine(Root, "rename-safety"); Directory.CreateDirectory(parent);
        var service = new FileSystemService((_, _) => { });
        foreach (bool directory in new[] { false, true })
        {
            var original = Path.Combine(parent, directory ? "元のフォルダー" : "元のファイル.txt");
            var name = directory ? "変更後 フォルダー" : "変更後 ファイル.csv";
            if (directory) Directory.CreateDirectory(original); else File.WriteAllText(original, "original data");
            var task = StartRename(service, original, name); Run(task); var result = RenameResult(task);
            Assert(RenameProperty<bool>(result, "Success"), "Japanese/spaced file and folder rename succeeds");
            var destination = Path.Combine(parent, name);
            var history = new UndoRedoService(); history.AddOperation(RenameProperty<RenameOperation>(result, "History"));
            var undo = history.UndoAsync(); Run(undo); Assert(undo.Result && (File.Exists(original) || Directory.Exists(original)), "Rename Undo succeeds through the dedicated STA history worker");
            var redo = history.RedoAsync(); Run(redo); Assert(redo.Result && (File.Exists(destination) || Directory.Exists(destination)), "Rename Redo succeeds");
            if (!directory) Assert(File.ReadAllText(destination) == "original data" && RenameProperty<long?>(result, "Size") == new FileInfo(destination).Length, "Rename retains contents and returns worker size metadata");
        }
        var locked = Path.Combine(parent, "locked.txt"); File.WriteAllText(locked, "keep locked content");
        using (var held = new FileStream(locked, FileMode.Open, FileAccess.Read, FileShare.Read))
        {
            var task = StartRename(service, locked, "unlocked.txt"); Run(task); var result = RenameResult(task);
            Assert(!RenameProperty<bool>(result, "Success") && RenameProperty<string>(result, "Error") == LocalizationHelper.GetString("RenameErrorInUse"), "Actual sharing violation gets a rename-specific message");
            Assert(result.GetType().GetProperty("History")!.GetValue(result) == null && File.ReadAllText(locked) == "keep locked content", "Failed rename retains content and has no undo entry");
        }
        var retry = StartRename(service, locked, "unlocked.txt"); Run(retry);
        Assert(RenameProperty<bool>(RenameResult(retry), "Success"), "Retry succeeds after the original handle closes");
        var shared = Path.Combine(parent, "delete-shared.txt"); File.WriteAllText(shared, "share delete");
        using (var held = new FileStream(shared, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
        {
            var task = StartRename(service, shared, "delete-shared-renamed.txt"); Run(task);
            Assert(RenameProperty<bool>(RenameResult(task), "Success"), "An open file may be renamed when its actual share mode permits it");
        }
        var collision = StartRename(service, Path.Combine(parent, "unlocked.txt"), "delete-shared-renamed.txt"); Run(collision);
        Assert(RenameProperty<string>(RenameResult(collision), "Error") == LocalizationHelper.GetString("RenameErrorAlreadyExists"), "Existing destination is distinguished from sharing violation");
        var missing = StartRename(service, Path.Combine(parent, "missing.txt"), "new.txt"); Run(missing);
        Assert(RenameProperty<string>(RenameResult(missing), "Error") == LocalizationHelper.GetString("RenameErrorNotFound"), "Missing source is reported accurately");
        var tagsFail = Path.Combine(parent, "tag-failure.txt"); File.WriteAllText(tagsFail, "tag failure content");
        var tagsTask = StartRename(new FileSystemService((_, _) => throw new IOException("injected tag DB failure")), tagsFail, "tag-failure-renamed.txt"); Run(tagsTask);
        var tagsResult = RenameResult(tagsTask);
        Assert(RenameProperty<bool>(tagsResult, "Success") && RenameProperty<RenameOperation>(tagsResult, "History") != null, "A post-commit tag failure must not misreport a completed native rename or lose history");

        var model = Model(parent);
        var old = Path.Combine(parent, "cached-before.txt");
        var item = new FileSystemItem { Name = "cached-before.txt", FullPath = old, Size = 123, Extension = ".txt" };
        model.Items.Add(item);
        var bound = new TextBlock(); BindingOperations.SetBinding(bound, TextBlock.TextProperty, new Binding(nameof(FileSystemItem.FormattedSize)) { Source = item });
        model.UpdateRenamedItem(old, Path.Combine(parent, "does-not-exist.csv"));
        Assert(item.Size == 123 && item.Extension == ".csv", "UI rename retains cached size; a nonexistent destination cannot cause a synchronous metadata re-probe");
        model.UpdateRenamedItem(item.FullPath, Path.Combine(parent, "still-does-not-exist.csv"), 456);
        Assert(item.Size == 456 && !string.IsNullOrEmpty(bound.Text), "Worker metadata is installed before WPF receives rename notifications");
        model.UpdatePathsAfterRename(parent, parent + "-renamed");
        Assert(item.Size == 456 && item.FullPath.StartsWith(parent + "-renamed") && item.Name == "still-does-not-exist.csv",
            "A parent folder rename also preserves child metadata without probing from UI");
    }

#if DEBUG
    private sealed class RenameEvents : EventListener
    {
        internal readonly ConcurrentQueue<(string Stage, string Phase, long Elapsed, int Thread, string Apartment)> Events = new();
        internal readonly ManualResetEventSlim Entered = new(), Release = new();
        internal string? BlockStage;
        protected override void OnEventSourceCreated(EventSource source)
        {
            if (source.Name == "FastExplorer-Rename") EnableEvents(source, EventLevel.Informational);
        }
        protected override void OnEventWritten(EventWrittenEventArgs e)
        {
            if (e.EventId != 1 || e.Payload == null) return;
            var payload = e.Payload;
            var stage = (string)payload[1]!; var phase = (string)payload[2]!;
            Events.Enqueue((stage, phase, (long)payload[3]!, (int)payload[4]!, (string)payload[5]!));
            if (stage == BlockStage && phase == "begin")
            {
                Entered.Set();
                if (!Release.Wait(TimeSpan.FromSeconds(10))) throw new TimeoutException("Provider-wait simulation was not released.");
            }
        }
    }

    private static void CheckRenameProviderWait()
    {
        foreach (var stage in new[] { "native.rename.provider-ack", "metadata.after-rename" })
            CheckRenameStageWait(stage);
    }

    private static void CheckRenameStageWait(string stage)
    {
        using var events = new RenameEvents { BlockStage = stage };
        var source = Path.Combine(Root, stage + ".txt"); File.WriteAllText(source, "metadata only rename");
        var newName = stage + "-renamed.txt";
        int ui = Environment.CurrentManagedThreadId;
        var task = StartRename(new FileSystemService((_, _) => { }), source, newName);
        try
        {
            Run(Task.Run(() => Assert(events.Entered.Wait(TimeSpan.FromSeconds(5)), "Native stage did not start")));
            Assert(!task.IsCompleted && InputGateFromWorker(), "Provider-wait simulation must keep Dispatcher input responsive and must not pretend to cancel");
            if (stage == "metadata.after-rename") Assert(File.Exists(Path.Combine(Root, newName)), "Delayed metadata must not report a committed native rename as cancelled");
        }
        finally { events.Release.Set(); }
        Run(task);
        Assert(RenameProperty<bool>(RenameResult(task), "Success"), "Native rename completes after the simulated provider releases it");
        var completed = events.Events.Where(e => e.Phase == "end").ToArray();
        Assert(completed.Any(e => e.Stage == "native.rename.provider-ack") && completed.Any(e => e.Stage == "history.capture") && completed.Any(e => e.Stage == "metadata.after-rename"), "Each rename phase records elapsed time");
        Assert(completed.All(e => e.Thread != ui), "All measured native/metadata rename work stays off the UI thread");
        foreach (var e in completed) Console.WriteLine($"Rename timing: {e.Stage} {e.Elapsed} ms, thread={e.Thread}, apartment={e.Apartment}");
    }

    private static bool InputGateFromWorker()
    {
        var task = Task.Run(InputGate); Run(task); return task.Result;
    }

#endif

    private static void CheckOneDriveRename(string? existing = null)
    {
        var root = Environment.GetEnvironmentVariable("OneDrive");
        if (string.IsNullOrEmpty(root) || !Directory.Exists(root)) throw new InvalidOperationException("OneDrive root is unavailable");
        // Explicit opt-in only. Touch newly created test data; keep it for GUI inspection.
        var parent = existing ?? Path.Combine(root, "FastExplorer-Rename-Verification-" + Guid.NewGuid().ToString("N"));
        parent = Path.TrimEndingDirectorySeparator(Path.GetFullPath(parent));
        if (Path.GetDirectoryName(parent) != Path.TrimEndingDirectorySeparator(Path.GetFullPath(root)) ||
            !Path.GetFileName(parent).StartsWith("FastExplorer-Rename-Verification-", StringComparison.Ordinal) ||
            !Guid.TryParseExact(Path.GetFileName(parent)["FastExplorer-Rename-Verification-".Length..], "N", out _))
            throw new InvalidOperationException("Only a dedicated GUID verification folder directly inside OneDrive is allowed");
        if (existing == null) Directory.CreateDirectory(parent);
        Console.WriteLine("Dedicated OneDrive verification folder: " + parent);
        var source = Path.Combine(parent, existing == null ? "名前変更前 テスト.txt" : "名前変更後 テスト.txt");
        const string content = "FastExplorer dedicated rename verification. Generated test data only.";
        if (existing == null) File.WriteAllText(source, content);
        var attributes = File.GetAttributes(source);
        if (existing != null && ((uint)attributes & (0x1000u | 0x40000u | 0x400000u)) != 0)
            throw new InvalidOperationException("Online-only/recall attributes detected; local-file verification will not read or hydrate this item");
        Console.WriteLine("Verification file attributes: " + attributes);
#if DEBUG
        using var events = new RenameEvents();
#endif
        var destinationName = existing == null ? "名前変更後 テスト.txt" : "同期後 名前変更テスト.txt";
        var task = StartRename(new FileSystemService((_, _) => { }), source, destinationName); Run(task);
        var result = RenameResult(task);
        Assert(RenameProperty<bool>(result, "Success"), "OneDrive local file rename failed: " + RenameProperty<string?>(result, "Error"));
        var destination = Path.Combine(parent, destinationName);
        Assert(File.Exists(destination) && !File.Exists(source), "OneDrive file name must match the completed result");
        // This is the local data just created by this test, never a pre-existing online-only file.
        Assert(File.ReadAllText(destination) == content, "Generated OneDrive verification data remains unchanged");
        var history = new UndoRedoService(); history.AddOperation(RenameProperty<RenameOperation>(result, "History"));
        var undo = history.UndoAsync(); Run(undo); Assert(undo.Result && File.Exists(source), "OneDrive rename Undo");
        var redo = history.RedoAsync(); Run(redo); Assert(redo.Result && File.Exists(destination), "OneDrive rename Redo");
#if DEBUG
        foreach (var e in events.Events.Where(e => e.Phase == "end"))
            Console.WriteLine($"OneDrive rename timing: {e.Stage} {e.Elapsed} ms, thread={e.Thread}, apartment={e.Apartment}");
#endif
    }
}

using System.Collections.Concurrent;
using System.ComponentModel;
using System.Diagnostics.Tracing;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.AccessControl;
using System.Security.Principal;
using System.Windows.Controls;
using System.Windows.Data;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;
using Microsoft.Win32.SafeHandles;

internal static partial class Program
{
    private static Task StartRename(FileSystemService service, string path, string name) =>
        (Task)typeof(FileSystemService).GetMethod("RenameItemWithHistoryAsync", Private)!.Invoke(service, [path, name])!;
    private static object RenameResult(Task task) => task.GetType().GetProperty("Result")!.GetValue(task)!;
    private static T RenameProperty<T>(object result, string name) => (T)result.GetType().GetProperty(name)!.GetValue(result)!;
    private static object RunRename(Task task) { Run(task); return RenameResult(task); }
    private static Func<Task>? RetryRename(object result) =>
        RenameProperty<Delegate?>(result, "Retry") is { } retry ? () => (Task)retry.DynamicInvoke()! : null;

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
        var format = typeof(FileSystemService).Assembly.GetType("FastExplorer.Services.RenameErrors")!.GetMethod("Describe", BindingFlags.Static | BindingFlags.NonPublic)!;
        (string Message, bool CanRetry) Describe(Exception error, bool directory = false) =>
            ((string, bool))format.Invoke(null, [error, directory])!;
        foreach (var (code, key) in new[] { (32,"RenameErrorInUse"), (33,"RenameErrorLocked"), (5,"RenameErrorAccessDenied"),
            (80,"RenameErrorAlreadyExists"), (183,"RenameErrorAlreadyExists"), (2,"RenameErrorNotFound"), (3,"RenameErrorNotFound"),
            (206,"RenameErrorPathTooLong"), (123,"RenameErrorInvalidPath") })
        {
            var wrapped = new IOException("移動する対象を保護できませんでした。", new Win32Exception(code));
            var hresult = new IOException("internal error", unchecked((int)(0x80070000u | (uint)code)));
            var expected = (LocalizationHelper.GetString(key), code is 32 or 33);
            Assert(Describe(wrapped) == expected && Describe(hresult) == expected, "Native and HRESULT causes: " + code);
        }
        var directoryDenied = Describe(new Win32Exception(5), directory: true);
        Assert(directoryDenied == (LocalizationHelper.GetString("RenameErrorDirectoryAccessDenied"), true), "Directory access denied retains the ambiguity and can be retried");
        var unknown = Describe(new IOException("unknown failure", unchecked((int)0x80040020)));
        Assert(!unknown.CanRetry && unknown.Message.Contains("unknown failure (HRESULT 0x80040020)"), "Non-Win32 HRESULT must not be classified by its low bits");
        var network = Describe(new Win32Exception(53));
        Assert(!network.CanRetry && network.Message.StartsWith(LocalizationHelper.GetString("RenameErrorNetwork")) &&
            network.Message.Contains("Win32 53"), "Network failures retain their native code");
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
        Func<Task> retry;
        using (var held = new FileStream(locked, FileMode.Open, FileAccess.Read, FileShare.Read))
        {
            var result = RunRename(StartRename(service, locked, "unlocked.txt"));
            Assert(!RenameProperty<bool>(result, "Success") && RenameProperty<string>(result, "Error") == LocalizationHelper.GetString("RenameErrorInUse"), "Actual sharing violation gets a rename-specific message");
            var failedRetry = RunRename(RetryRename(result)!());
            Assert(!RenameProperty<bool>(failedRetry, "Success") && RenameProperty<string>(failedRetry, "Error") == LocalizationHelper.GetString("RenameErrorInUse"), "Retry while still in use reports the same failure");
            Assert(RenameProperty<RenameOperation?>(failedRetry, "History") == null && File.ReadAllText(locked) == "keep locked content", "Failed rename retains content and has no undo entry");
            retry = RetryRename(failedRetry)!;
        }
        Assert(RenameProperty<bool>(RunRename(retry()), "Success"), "Retry succeeds after the original handle closes");
        CheckRenameRetrySafety(parent, service);
        CheckDirectoryLocks(parent, service);
        CheckRenameAccessDenied(parent, service);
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
        var invalidName = RunRename(StartRename(service, Path.Combine(parent, "unlocked.txt"), "bad:name"));
        Assert(RenameProperty<string>(invalidName, "Error") == LocalizationHelper.GetString("InvalidFileNameCharacters"), "Invalid names are rejected before file I/O");
        var invalidPath = RunRename(StartRename(service, "invalid\0path", "new.txt"));
        Assert(RenameProperty<string>(invalidPath, "Error") == LocalizationHelper.GetString("RenameErrorInvalidPath"), "Invalid source paths get a path-specific message");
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

    private static void CheckRenameRetrySafety(string parent, FileSystemService service)
    {
        foreach (var scenario in new[] { "cancel", "deleted", "replaced", "collision" })
        {
            var source = Path.Combine(parent, scenario + ".txt");
            var name = scenario + "-target.txt";
            var destination = Path.Combine(parent, name);
            File.WriteAllText(source, "original");
            object failed;
            using (File.Open(source, FileMode.Open, FileAccess.Read, FileShare.Read))
                failed = RunRename(StartRename(service, source, name));
            var retry = RetryRename(failed);
            Assert(retry != null && RenameProperty<RenameOperation?>(failed, "History") == null, "In-use results must offer retry without history");

            if (scenario == "cancel")
            {
                Assert(File.ReadAllText(source) == "original" && !File.Exists(destination), "Closing the handle after Cancel cannot trigger an automatic retry");
                continue;
            }
            if (scenario == "deleted") File.Delete(source);
            if (scenario == "replaced")
            {
                File.Move(source, source + ".saved"); // Keep the original ID allocated.
                File.WriteAllText(source, "replacement");
            }
            if (scenario == "collision") File.WriteAllText(destination, "existing destination");
            var rejected = RunRename(retry!());
            Assert(!RenameProperty<bool>(rejected, "Success") && RetryRename(rejected) == null &&
                RenameProperty<RenameOperation?>(rejected, "History") == null, "Retry must stop after deletion, replacement, or collision");
            if (scenario == "deleted")
                Assert(RenameProperty<string>(rejected, "Error") == LocalizationHelper.GetString("RenameErrorNotFound") && !File.Exists(destination), "Retry reports a disappeared source");
            if (scenario == "replaced")
                Assert(File.ReadAllText(source) == "replacement" && !File.Exists(destination), "Retry cannot rename a replacement item");
            if (scenario == "collision")
                Assert(RenameProperty<string>(rejected, "Error") == LocalizationHelper.GetString("RenameErrorAlreadyExists") &&
                    File.ReadAllText(source) == "original" && File.ReadAllText(destination) == "existing destination", "Retry cannot replace a newly created destination");
        }
    }

    private static void CheckDirectoryLocks(string parent, FileSystemService service)
    {
        foreach (bool childLock in new[] { false, true })
        {
            var source = Path.Combine(parent, childLock ? "child-in-use" : "directory-in-use");
            Directory.CreateDirectory(source);
            var child = Path.Combine(source, "child.txt");
            File.WriteAllText(child, "child data");
            object failed;
#if DEBUG
            using var events = new RenameEvents();
#endif
            using (var handle = OpenRenameFixture(childLock ? child : source, 0x80000000, 1,
                       IntPtr.Zero, 3, 0x02000000, IntPtr.Zero))
            {
                Assert(!handle.IsInvalid, "Could not open the test lock");
                failed = RunRename(StartRename(service, source, Path.GetFileName(source) + "-renamed"));
                var expected = LocalizationHelper.GetString(childLock ? "RenameErrorDirectoryAccessDenied" : "RenameErrorInUse");
                Assert(!RenameProperty<bool>(failed, "Success") && RenameProperty<string>(failed, "Error") == expected &&
                    File.ReadAllText(child) == "child data", "Directory or child-file lock is classified by the actual native error");
            }
#if DEBUG
            var native = events.Failures.Single(e => e.Type == typeof(Win32Exception).FullName);
            Assert(native.Code == (childLock ? 5 : 32), "DEBUG diagnostics preserve the actual Win32 cause");
            Console.WriteLine($"Directory lock (child={childLock}): {native.Type}, HRESULT=0x{native.HResult:X8}, Win32={native.Code}");
#endif
            var success = RunRename(RetryRename(failed)!());
            Assert(RenameProperty<bool>(success, "Success") && !Directory.Exists(source) &&
                File.ReadAllText(Path.Combine(source + "-renamed", "child.txt")) == "child data", "Directory retry keeps the contents");
        }
    }

    [DllImport("kernel32.dll", EntryPoint = "CreateFileW", CharSet = CharSet.Unicode, ExactSpelling = true, SetLastError = true)]
    private static extern SafeFileHandle OpenRenameFixture(string path, uint access, uint share,
        IntPtr security, uint creation, uint flags, IntPtr template);

    private static void CheckRenameAccessDenied(string parent, FileSystemService service)
    {
        var folder = Directory.CreateDirectory(Path.Combine(parent, "acl-fixture"));
        var file = new FileInfo(Path.Combine(folder.FullName, "original.txt"));
        File.WriteAllText(file.FullName, "ACL fixture");
        using var user = WindowsIdentity.GetCurrent();
        var folderAcl = folder.GetAccessControl(AccessControlSections.Access);
        var fileAcl = file.GetAccessControl(AccessControlSections.Access);
        var originalFolder = folderAcl.GetSecurityDescriptorBinaryForm();
        var originalFile = fileAcl.GetSecurityDescriptorBinaryForm();
        folderAcl.AddAccessRule(new FileSystemAccessRule(user.User!, FileSystemRights.DeleteSubdirectoriesAndFiles, AccessControlType.Deny));
        fileAcl.AddAccessRule(new FileSystemAccessRule(user.User!, FileSystemRights.Delete, AccessControlType.Deny));
        try
        {
            folder.SetAccessControl(folderAcl);
            file.SetAccessControl(fileAcl);
            var denied = RunRename(StartRename(service, file.FullName, "target.txt"));
            Assert(RenameProperty<string>(denied, "Error") == LocalizationHelper.GetString("RenameErrorAccessDenied") &&
                RetryRename(denied) == null && RenameProperty<RenameOperation?>(denied, "History") == null &&
                File.ReadAllText(file.FullName) == "ACL fixture", "A real ACL denial keeps the original and reports access denied");
        }
        finally
        {
            fileAcl.SetSecurityDescriptorBinaryForm(originalFile, AccessControlSections.Access);
            file.SetAccessControl(fileAcl);
            folderAcl.SetSecurityDescriptorBinaryForm(originalFolder, AccessControlSections.Access);
            folder.SetAccessControl(folderAcl);
        }
    }

#if DEBUG
    private sealed class RenameEvents : EventListener
    {
        internal readonly ConcurrentQueue<(string Stage, string Phase, long Elapsed, int Thread, string Apartment)> Events = new();
        internal readonly ConcurrentQueue<(string Type, int HResult, int Code)> Failures = new();
        internal readonly ManualResetEventSlim Entered = new(), Release = new();
        internal string? BlockStage;
        protected override void OnEventSourceCreated(EventSource source)
        {
            if (source.Name == "FastExplorer-Rename") EnableEvents(source, EventLevel.Informational);
        }
        protected override void OnEventWritten(EventWrittenEventArgs e)
        {
            if (e.EventId == 2 && e.Payload is { } failure)
            {
                Failures.Enqueue(((string)failure[1]!, (int)failure[2]!, (int)failure[3]!));
                return;
            }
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

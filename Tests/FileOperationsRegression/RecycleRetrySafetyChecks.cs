using System.IO;
using System.Reflection;
using FastExplorer.Models;
using FastExplorer.Services;

internal static partial class Program
{
    private static void RecordTestRestoration(DeleteOperation operation, string path)
    {
        var identityType = typeof(FileSystemService).Assembly.GetType("FastExplorer.Services.FileIdentity")!;
        var expected = identityType.GetMethod("Capture", BindingFlags.Static | BindingFlags.NonPublic)!.Invoke(null, [path]);
        Assert((bool)typeof(DeleteOperation).GetMethod("RecordConfirmedRestoration", BindingFlags.Instance | BindingFlags.NonPublic)!.Invoke(operation, [expected])!, "Restoration receipt was not accepted for its original target.");
    }

    private static void CheckRecycleGenerationSafety(string root)
    {
        var failures = new List<string>();
        var flags = BindingFlags.Instance | BindingFlags.NonPublic;
        var identityType = typeof(FileSystemService).Assembly.GetType("FastExplorer.Services.FileIdentity")!;
        foreach (bool directory in new[] { false, true })
        foreach (bool restore in new[] { false, true })
        {
            var path = Path.Combine(root, $"recycle-generation-{directory}-{restore}");
            if (directory) Directory.CreateDirectory(path);
            File.WriteAllText(directory ? Path.Combine(path, "data") : path, "original");
            var expected = identityType.GetMethod("Capture", BindingFlags.Static | BindingFlags.NonPublic)!.Invoke(null, [path]);
            if (directory) { Directory.Move(path, path + "-saved"); Directory.CreateDirectory(path); }
            else File.Move(path, path + "-saved");
            var data = directory ? Path.Combine(path, "data") : path;
            File.WriteAllText(data, "replacement");
            bool safe;
            if (restore)
            {
                var operation = new DeleteOperation(path, directory);
                var confirmed = typeof(DeleteOperation).GetMethod("RecordConfirmedRestoration", flags);
                if (confirmed != null) safe = !(bool)confirmed.Invoke(operation, [expected])!;
                else
                {
                    typeof(DeleteOperation).GetMethod("RecordRestoration", flags)!.Invoke(operation, null);
                    safe = !(bool)typeof(DeleteOperation).GetProperty("IsRestoredTargetCurrent", flags)!.GetValue(operation)!;
                }
            }
            else
            {
                int calls = 0;
                Action delete = () => { calls++; if (directory) Directory.Delete(path, true); else File.Delete(path); };
                var method = typeof(RecycleBinService).GetMethod("InvokeAndVerifyExpectedRecycleDeletion", BindingFlags.Static | BindingFlags.NonPublic);
                bool result = method != null ? (bool)method.Invoke(null, [expected, path, delete])! :
                    (bool)typeof(RecycleBinService).GetMethod("InvokeAndVerifyRecycleDeletion", BindingFlags.Static | BindingFlags.NonPublic)!.Invoke(null, [path, delete])!;
                safe = !result && calls == 0 && File.Exists(data);
            }
            if (!safe) failures.Add($"Recycle generation replacement was adopted (directory={directory}, restore={restore}).");
            else Assert(true, "Recycle replacement must be preserved.");
        }
        if (failures.Count > 0) throw new InvalidOperationException(string.Join(Environment.NewLine, failures));
    }

    private static void CheckRecycleRetrySafety(string root)
    {
        var failures = new List<string>();
        void Verify(bool condition, string message) { if (condition) Assert(true, message); else failures.Add(message); }
        var flags = BindingFlags.Instance | BindingFlags.NonPublic;
        foreach (bool changedParent in new[] { false, true })
        {
            var parent = Path.Combine(root, "recycle-retry-" + changedParent); Directory.CreateDirectory(parent);
            var selected = Path.Combine(parent, "selected"); Directory.CreateDirectory(selected);
            File.WriteAllText(Path.Combine(selected, "data"), "original");
            int calls = 0;
            var service = new FileSystemService((_, _) => { });
            Action<string, bool> simulate = (path, _) =>
            {
                if (++calls == 1)
                {
                    if (changedParent)
                    {
                        Directory.Move(parent, parent + "-saved"); Directory.CreateDirectory(parent);
                        Directory.Move(Path.Combine(parent + "-saved", "selected"), selected);
                    }
                    else
                    {
                        Directory.Move(selected, selected + "-saved"); Directory.CreateDirectory(selected);
                        File.WriteAllText(Path.Combine(selected, "data"), "replacement");
                    }
                    throw new IOException("Directory not empty", unchecked((int)0x80070091));
                }
                Directory.Delete(path, true); // GUID一時領域だけ。実際のごみ箱は使用しない。
            };
            typeof(FileSystemService).GetProperty("RecycleItemOverride", flags)!.SetValue(service, simulate);
            bool deleted = service.DeleteToRecycleBin(selected);
            Verify(!deleted && calls == 1 && File.Exists(Path.Combine(selected, "data")), "Recycle retry deleted a changed target/location (parent=" + changedParent + ").");
        }
        foreach (bool directory in new[] { false, true })
        {
            var path = Path.Combine(root, "recycle-noop-" + directory);
            if (directory) Directory.CreateDirectory(path); else File.WriteAllText(path, "keep");
            var service = new FileSystemService((_, _) => { });
            typeof(FileSystemService).GetProperty("RecycleItemOverride", flags)!.SetValue(service, (Action<string, bool>)((_, _) => { }));
            Verify(!service.DeleteToRecycleBin(path), "Recycle cancellation/no-op was recorded as success (directory=" + directory + ").");
            foreach (bool reportedSuccess in new[] { false, true })
            {
                var operation = new DeleteOperation(path, directory);
                RecordTestRestoration(operation, path);
                typeof(DeleteOperation).GetProperty("RecycleItemOverride", flags)!.SetValue(operation, (Func<string, bool>)(_ => reportedSuccess));
                var before = typeof(DeleteOperation).GetField("_deletedAt", flags)!.GetValue(operation);
                bool redone = operation.Redo();
                Verify(!redone && typeof(DeleteOperation).GetField("_restoredIdentity", flags)!.GetValue(operation) != null &&
                    Equals(before, typeof(DeleteOperation).GetField("_deletedAt", flags)!.GetValue(operation)),
                    $"Failed Redo discarded restoration identity/history (directory={directory}, reported={reportedSuccess}).");
            }
            var successful = new DeleteOperation(path, directory);
            RecordTestRestoration(successful, path);
            typeof(DeleteOperation).GetProperty("RecycleItemOverride", flags)!.SetValue(successful, (Func<string, bool>)(selected =>
            {
                if (directory) Directory.Move(selected, selected + "-recycled"); else File.Move(selected, selected + "-recycled");
                return true;
            }));
            Verify(successful.Redo() && typeof(DeleteOperation).GetField("_restoredIdentity", flags)!.GetValue(successful) == null,
                "Completed Redo did not advance its history (directory=" + directory + ").");
        }
        var retryPath = Path.Combine(root, "recycle-unchanged-retry"); Directory.CreateDirectory(retryPath);
        File.WriteAllText(Path.Combine(retryPath, "data"), "keep");
        var retryService = new FileSystemService((_, _) => { });
        int retryCalls = 0;
        typeof(FileSystemService).GetProperty("RecycleItemOverride", flags)!.SetValue(retryService, (Action<string, bool>)((path, _) =>
        {
            if (++retryCalls == 1) throw new IOException("Directory not empty", unchecked((int)0x80070091));
            Directory.Move(path, path + "-recycled");
        }));
        Verify(retryService.DeleteToRecycleBin(retryPath) && retryCalls == 2 && File.ReadAllText(Path.Combine(retryPath + "-recycled", "data")) == "keep",
            "An unchanged target could not be recycled on retry.");
        if (failures.Count > 0) throw new InvalidOperationException(string.Join(Environment.NewLine, failures));
    }
}

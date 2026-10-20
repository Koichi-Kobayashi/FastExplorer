using System.IO;
using System.Reflection;
using FastExplorer.Models;
using FastExplorer.Services;

internal static partial class Program
{
    private static void CheckRecycleRestorationIdentity(string root)
    {
        var identity = typeof(RecycleBinService).Assembly.GetType("FastExplorer.Services.FileIdentity")!
            .GetMethod("Capture", BindingFlags.Static | BindingFlags.NonPublic)!;
        var restore = typeof(RecycleBinService).GetMethod("InvokeAndVerifyRecycleRestoration", BindingFlags.Static | BindingFlags.NonPublic)!;
        foreach (var mode in new[] { "cancel", "success", "target-before", "target-during", "source-replaced" })
        {
            var folder = Path.Combine(root, "recycle-restore-identity-" + mode); Directory.CreateDirectory(folder);
            var source = Path.Combine(folder, "recycled.txt"); var target = Path.Combine(folder, "restored.txt");
            File.WriteAllText(source, "deleted original"); var expected = identity.Invoke(null, [source])!;
            if (mode == "target-before") File.WriteAllText(target, "unrelated data");
            if (mode == "source-replaced") { File.Move(source, source + ".original"); File.WriteAllText(source, "another recycled file"); }
            int calls = 0;
            Action action = () =>
            {
                calls++;
                if (mode == "success") File.Move(source, target);
                if (mode == "target-during") File.WriteAllText(target, "unrelated data");
            };
            bool result = (bool)restore.Invoke(null, [expected, source, target, action])!;
            Assert(result == (mode == "success"), "Recycle restore accepted an unrelated file or failed the real restoration: " + mode);
            Assert(calls == (mode is "target-before" or "source-replaced" ? 0 : 1), "Recycle restore retried/called an unsafe operation: " + mode);
            Assert(mode == "success" ? File.ReadAllText(target) == "deleted original" : File.Exists(source), "Recycle restore lost its original data.");
            if (mode is "target-before" or "target-during") Assert(File.ReadAllText(target) == "unrelated data", "Recycle restore overwrote unrelated data.");
        }
    }

    private static void CheckRecycleCancellation(string root)
    {
        var method = typeof(RecycleBinService).GetMethod("InvokeAndVerifyRecycleDeletion", BindingFlags.Static | BindingFlags.NonPublic)!;
        foreach (bool directory in new[] { false, true })
        {
            var path = Path.Combine(root, "recycle-deletion-result-" + directory);
            if (directory) Directory.CreateDirectory(path); else File.WriteAllText(path, "recyclable data");
            int calls = 0;
            Assert(!(bool)method.Invoke(null, [path, (Action)(() => calls++)])!, "Canceled recycle deletion reported success.");
            Assert(calls == 1 && (directory ? Directory.Exists(path) : File.ReadAllText(path) == "recyclable data"), "Cancel caused a second deletion or damaged data.");
            Action delete = () => { calls++; if (directory) Directory.Delete(path); else File.Delete(path); };
            int missingExceptions = 0;
            EventHandler<System.Runtime.ExceptionServices.FirstChanceExceptionEventArgs> onException = (_, args) =>
            {
                if (args.Exception is FileNotFoundException or DirectoryNotFoundException)
                    Interlocked.Increment(ref missingExceptions);
            };
            AppDomain.CurrentDomain.FirstChanceException += onException;
            try
            {
                Assert((bool)method.Invoke(null, [path, delete])! && calls == 2, "Completed recycle deletion was not detected.");
            }
            finally { AppDomain.CurrentDomain.FirstChanceException -= onException; }
            Assert(missingExceptions == 0, "Successful recycle deletion threw a missing-file exception while checking completion.");
            Assert(!(bool)method.Invoke(null, [path, (Action)(() => calls++)])! && calls == 2, "Missing recycle item invoked a deletion command.");
        }
        int unknownCalls = 0;
        Assert(!(bool)method.Invoke(null, [null, (Action)(() => unknownCalls++)])! && unknownCalls == 0, "Unobservable recycle item was deleted/reported successful.");
    }

    private static void CheckPendingRecycleTargets(string root)
    {
        var method = typeof(FastExplorer.Views.Pages.ExplorerPage).GetMethod("ProcessRecycleBinItemsAsync", BindingFlags.Static | BindingFlags.NonPublic)!;
        foreach (bool changeList in new[] { false, true })
        {
            var date = new DateTime(2026, 1, 1);
            var first = new FileSystemItem { FullPath = Path.Combine(root, "recycle-first"), DeletedDate = date };
            var second = new FileSystemItem { FullPath = Path.Combine(root, "recycle-second"), DeletedDate = date.AddDays(1) };
            var unselected = new FileSystemItem { FullPath = Path.Combine(root, "recycle-unselected"), DeletedDate = date.AddDays(2) };
            var originalFirst = first.FullPath; var originalSecond = second.FullPath;
            var selected = new List<FileSystemItem> { first, second };
            var vm = new PreviewTagViewModel(); vm.Items.Add(first); vm.Items.Add(second); vm.Items.Add(unselected);
            var calls = new List<(string Path, DateTime? Date)>(); var after = new List<string>();
            Func<string, DateTime?, Task<bool>> operation = (path, when) =>
            {
                calls.Add((path, when));
                if (calls.Count == 1)
                {
                    first.FullPath = unselected.FullPath; first.DeletedDate = unselected.DeletedDate;
                    second.FullPath = unselected.FullPath; second.DeletedDate = unselected.DeletedDate;
                    if (changeList) { selected.Clear(); selected.Add(unselected); }
                }
                return Task.FromResult(true);
            };
            Func<string, Task> followUp = path => { after.Add(path); return Task.CompletedTask; };
            ((Task)method.Invoke(null, [selected, vm, operation, followUp])!).GetAwaiter().GetResult();
            Assert(calls.SequenceEqual(new[] { (originalFirst, (DateTime?)date), (originalSecond, (DateTime?)date.AddDays(1)) }), "Recycle operation followed a changed path/date or selection list.");
            Assert(vm.Items.Count == 3 && vm.Items.Contains(unselected), "Recycle operation removed a reused view item or an unselected item.");
            Assert(after.SequenceEqual(new[] { originalFirst, originalSecond }), "Post-restore move followed a mutated recycle target.");
        }
    }
}

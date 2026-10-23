using System.Diagnostics;
using System.IO;
using System.Reflection;
using FastExplorer.Models;
using FastExplorer.Services;

internal static partial class Program
{
    private sealed class SlowRenameService : FileSystemService
    {
        internal readonly ManualResetEventSlim Entered = new(), Release = new();
        internal bool Fail, InputReplied;
        internal int Calls, WorkerThread;
        internal SlowRenameService() : base((_, _) => { }) { }
        protected override bool RenameItemCore(string path, string name)
        {
            Interlocked.Increment(ref Calls); WorkerThread = Environment.CurrentManagedThreadId;
            InputReplied = InputGate(); Entered.Set();
            if (!Release.Wait(TimeSpan.FromSeconds(10))) throw new TimeoutException("Rename test did not release I/O.");
            if (Fail) throw new IOException("injected SMB sharing violation");
            return base.RenameItemCore(path, name);
        }
    }
    private static void CheckAsyncRename()
    {
        var method = typeof(FileSystemService).GetMethod("RenameItemWithHistoryAsync", Private)!;
        Task Start(FileSystemService service, string path, string name) => (Task)method.Invoke(service, [path, name])!;
        object Result(Task task) => task.GetType().GetProperty("Result")!.GetValue(task)!;
        T Property<T>(object result, string name) => (T)result.GetType().GetProperty(name)!.GetValue(result)!;
        int ui = Environment.CurrentManagedThreadId;
        foreach (bool directory in new[] { false, true })
        foreach (bool fail in new[] { false, true })
        {
            var parent = Path.Combine(Root, "async-rename-" + directory + fail); Directory.CreateDirectory(parent);
            var old = Path.Combine(parent, "old"); var destination = Path.Combine(parent, "new");
            if (directory) Directory.CreateDirectory(old); else File.WriteAllText(old, "original");
            var service = new SlowRenameService { Fail = fail };
            var watch = Stopwatch.StartNew(); var task = Start(service, old, "new");
            Assert(watch.ElapsedMilliseconds < 500, "Starting slow SMB rename blocks UI.");
            try
            {
                Run(Task.Run(() => Assert(service.Entered.Wait(TimeSpan.FromSeconds(5)), "Rename worker did not enter.")));
                Assert(service.WorkerThread != ui && service.InputReplied && !task.IsCompleted, "SMB wait does not keep UI input available.");
                var duplicate = Start(service, old, "new"); Run(duplicate);
                Assert(!Property<bool>(Result(duplicate), "Success") && service.Calls == 1, "Duplicate rename reached the file system.");
            }
            finally { service.Release.Set(); }
            Run(task); var result = Result(task);
            Assert(Property<bool>(result, "Success") == !fail, "Rename success/failure result is wrong.");
            if (fail)
            {
                Assert(Property<string>(result, "Error") == FastExplorer.Helpers.LocalizationHelper.GetString("RenameErrorFailed") &&
                    (File.Exists(old) || Directory.Exists(old)), "Unknown I/O failures must keep data and use a neutral rename error.");
                Assert(result.GetType().GetProperty("History")!.GetValue(result) == null, "Failed rename registered undo history.");
            }
            else
            {
                Assert(File.Exists(destination) || Directory.Exists(destination), "Successful rename did not move the item.");
                var history = Property<RenameOperation>(result, "History");
                var undo = Task.Run(history.Undo); Run(undo); Assert(undo.Result, "Async rename Undo failed.");
                var redo = Task.Run(history.Redo); Run(redo); Assert(redo.Result, "Async rename Redo failed.");
            }
        }
    }
}

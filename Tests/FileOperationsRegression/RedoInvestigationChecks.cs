using System.Diagnostics.Tracing;
using System.IO;
using System.Runtime.InteropServices;
using Microsoft.Win32.SafeHandles;
using FastExplorer.Models;
using FastExplorer.Services;

internal static partial class Program
{
#if DEBUG
    private sealed class HistoryEvents : EventListener
    {
        internal readonly List<object?[]> Entries = new();
        internal HistoryEvents() => EnableEvents(HistoryDiagnostics.Log, EventLevel.Informational);
        protected override void OnEventWritten(EventWrittenEventArgs args)
        {
            if (args.EventSource.Name == "FastExplorer-History" && args.EventId == 1)
                lock (Entries) Entries.Add(args.Payload!.ToArray());
        }
        internal object?[][] Snapshot() { lock (Entries) return Entries.ToArray(); }
    }

#endif

    [DllImport("kernel32.dll", EntryPoint = "CreateFileW", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern SafeFileHandle OpenObservedDirectory(string path, uint access, uint share, IntPtr security, uint creation, uint flags, IntPtr template);

    private sealed class GatedRedo(CopyOperation copy, ManualResetEventSlim entered, ManualResetEventSlim release) : IUndoableOperation
    {
        public string Description => "gated test copy";
        public bool Undo() => copy.Undo();
        public bool Redo()
        {
            entered.Set();
            if (!release.Wait(TimeSpan.FromSeconds(5))) throw new TimeoutException("Test Redo gate was not released.");
            return copy.Redo();
        }
    }

    private static void CheckRedoInvestigation(string root)
    {
        var assembly = typeof(CopyOperation).Assembly;
#if DEBUG
        Assert(assembly.GetType("FastExplorer.Services.HistoryDiagnostics") != null &&
            assembly.GetType("FastExplorer.Services.RenameDiagnostics") != null, "Debug diagnostics must be available.");
        using var events = new HistoryEvents();
#else
        Assert(assembly.GetType("FastExplorer.Services.HistoryDiagnostics") == null &&
            assembly.GetType("FastExplorer.Services.RenameDiagnostics") == null &&
            typeof(CopyOperation).GetField("_diagnosticId", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance) == null,
            "Release must exclude diagnostic providers and per-copy diagnostic IDs.");
#endif
        string sample = Path.Combine(root, "redo-locked-source");
        string source = Path.Combine(sample, "source"), target = Path.Combine(sample, "target");
        Directory.CreateDirectory(source); Directory.CreateDirectory(target);
        var operations = new List<IUndoableOperation>();
        foreach (string name in new[] { "a.txt", "b.txt" })
        {
            File.WriteAllText(Path.Combine(source, name), name);
            operations.Add(FileTransfer.CopyFileWithHistory(Path.Combine(source, name), Path.Combine(target, name), false)
                ?? throw new InvalidOperationException("The test copy did not create history."));
        }
        string folder = Path.Combine(source, "folder"); Directory.CreateDirectory(folder);
        string data = Path.Combine(folder, "data.txt"); File.WriteAllText(data, "folder data");
        operations.Add(FileTransfer.CopyNewDirectoryWithHistory(folder, Path.Combine(target, "folder")));
        var history = new UndoRedoService(); history.AddOperation(new BatchOperation(operations, "real copy retry"));
        Assert(history.Undo() && !Directory.EnumerateFileSystemEntries(target).Any(), "Redo test setup did not remove the copies.");
        using (var locked = new FileStream(data, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
        {
            Assert(!history.Redo(), "Redo must fail if a source file cannot be read.");
            Assert(history.CanRedo && !history.CanUndo && !history.IsExecuting, "Failed Redo consumed the original history or remained busy.");
            Assert(File.Exists(Path.Combine(target, "a.txt")) && File.Exists(Path.Combine(target, "b.txt")) &&
                !Directory.Exists(Path.Combine(target, "folder")), "The real partial Redo filesystem state is wrong.");
            Assert(!Directory.EnumerateFileSystemEntries(target, "*.redo-*").Any(), "Failed Redo left its staging folder.");
#if DEBUG
            var failed = events.Snapshot().Last(entry => Equals(entry[2], "copy.redo.failed"));
            Assert(Equals(failed[5], "copy.contents") && (int)failed[6]! == unchecked((int)0x80070020), "The source sharing violation did not identify the failure stage and HRESULT.");
            Console.WriteLine($"REDO controlled source lock: stage={failed[5]}; HRESULT=0x{(int)failed[6]!:X8}; actual=2 files, folder absent; canRedo={history.CanRedo}\n{failed[7]}");
#endif
        }
        Assert(history.Redo() && Directory.Exists(Path.Combine(target, "folder")) &&
            File.ReadAllText(Path.Combine(target, "folder", "data.txt")) == "folder data", "Retry did not restore the previously failed folder.");
#if DEBUG
        foreach (string name in new[] { "a.txt", "b.txt" })
            Assert(events.Snapshot().Count(entry => Equals(entry[2], "copy.redo.begin") && Equals(entry[4], Path.Combine(target, name))) == 1,
                "Retry replayed an already successful child copy.");
#endif
        Assert(history.CanUndo && !history.CanRedo && history.Undo(), "Successful retry did not move the same history back to Undo.");

        // A read-only external observer can keep a deleted directory pending until
        // its handle closes. No sleeps: the test explicitly controls that lifetime.
        sample = Path.Combine(root, "redo-delete-pending");
        source = Path.Combine(sample, "source"); target = Path.Combine(sample, "target");
        Directory.CreateDirectory(source);
        File.WriteAllText(Path.Combine(source, "data.txt"), "retained data");
        var pending = FileTransfer.CopyNewDirectoryWithHistory(source, target);
        using (var observer = OpenObservedDirectory(FileIdentity.NativePath(target), 0x80, 7, IntPtr.Zero, 3, 0x02200000, IntPtr.Zero))
        {
            Assert(!observer.IsInvalid, "Could not open the test observer handle.");
            Assert(pending.Undo(), "A share-delete observer must not prevent the logical Undo.");
            Assert(!pending.Redo(), "Redo must not replace a destination still pending deletion.");
#if DEBUG
            var last = events.Snapshot().Last(entry => Equals(entry[4], target));
            Console.WriteLine($"REDO controlled delete-pending: stage={last[2]}; detail={last[5]}; HRESULT=0x{(int)last[6]!:X8}; Exists={Directory.Exists(target)}\n{last[7]}");
#endif
        }
        Assert(pending.Redo() && File.ReadAllText(Path.Combine(target, "data.txt")) == "retained data", "Closing the observer must allow safe Redo retry.");

        sample = Path.Combine(root, "redo-command-busy"); Directory.CreateDirectory(sample);
        string original = Path.Combine(sample, "source.txt"), copied = Path.Combine(sample, "copy.txt");
        File.WriteAllText(original, "one copy only");
        var gateCopy = FileTransfer.CopyFileWithHistory(original, copied, false)!;
        using (var entered = new ManualResetEventSlim())
        using (var release = new ManualResetEventSlim())
        {
            history = new(); history.AddOperation(new GatedRedo(gateCopy, entered, release));
            Assert(history.Undo(), "Busy test setup Undo failed.");
            var running = history.RedoAsync();
            try
            {
                Assert(entered.Wait(5000), "The accepted Redo never started.");
                var duplicate = history.RedoAsync();
                Assert(duplicate.IsCompletedSuccessfully && !duplicate.Result && history.IsExecuting, "A duplicate command was executed while Redo was in flight.");
            }
            finally { release.Set(); }
            PumpTransfer(running);
            Assert(running.Result && File.ReadAllText(copied) == "one copy only" && history.CanUndo && !history.CanRedo,
                "The accepted Redo did not complete exactly once.");
        }

        int restored = 0;
        foreach (string kind in new[] { "file", "empty-folder", "populated-folder", "files", "folders" })
        {
            for (int iteration = 0; iteration < 10; iteration++)
            {
                sample = Path.Combine(root, $"redo-cycle-{kind}-{iteration}");
                source = Path.Combine(sample, "source"); target = Path.Combine(sample, "target");
                Directory.CreateDirectory(source); Directory.CreateDirectory(target);
                operations = new();
                int count = kind is "files" or "folders" ? 3 : 1;
                bool directory = kind is not ("file" or "files");
                for (int i = 0; i < count; i++)
                {
                    string from = Path.Combine(source, "item-" + i), to = Path.Combine(target, "item-" + i);
                    if (directory)
                    {
                        Directory.CreateDirectory(from);
                        if (kind != "empty-folder") File.WriteAllText(Path.Combine(from, "data.txt"), "payload " + i);
                        operations.Add(FileTransfer.CopyNewDirectoryWithHistory(from, to));
                    }
                    else { File.WriteAllText(from, "payload " + i); operations.Add(FileTransfer.CopyFileWithHistory(from, to, false)
                        ?? throw new InvalidOperationException("The test copy did not create history.")); }
                }
                history = new(); history.AddOperation(new BatchOperation(operations, kind));
                var undone = history.UndoAsync(); PumpTransfer(undone);
                Assert(undone.Result && !Directory.EnumerateFileSystemEntries(target).Any(), "Awaited Undo left actual filesystem entries.");
                var redone = history.RedoAsync(); PumpTransfer(redone);
                Assert(redone.Result && Directory.EnumerateFileSystemEntries(target).Count() == count && history.CanUndo && !history.CanRedo,
                    "Awaited Redo lost files/folders or history state: " + kind);
                for (int i = 0; i < count; i++)
                {
                    string path = Path.Combine(target, "item-" + i);
                    if (kind != "empty-folder") Assert(File.ReadAllText(directory ? Path.Combine(path, "data.txt") : path) == "payload " + i, "Redo restored wrong contents.");
                    else Assert(Directory.Exists(path) && !Directory.EnumerateFileSystemEntries(path).Any(), "Empty folder was not restored.");
                }
                restored++;
            }
        }
#if DEBUG
        Assert(events.Snapshot().All(entry => !Equals(entry[2], "history.accepted") || !string.IsNullOrEmpty((string?)entry[0])), "Accepted requests lost their diagnostic correlation ID.");
#endif
        Console.WriteLine($"REDO normal cycles: {restored}/50 complete with actual filesystem and history verification.");
    }
}

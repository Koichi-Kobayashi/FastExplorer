using System.Collections;
using System.IO;
using System.Reflection;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;

internal static partial class Program
{
    // Production deletion/history path, with only the Shell boundary replaced by fixture moves.
    private static void CheckGroupedDeletion(string root)
    {
        var flags = BindingFlags.Instance | BindingFlags.NonPublic;
        var capture = typeof(FileSystemService).Assembly.GetType("FastExplorer.Services.DeleteTarget")!
            .GetMethod("Capture", BindingFlags.Static | BindingFlags.NonPublic)!;
        var delete = typeof(ExplorerViewModel).GetMethod("DeleteTargetsToRecycleBin", flags)!;
        foreach (string mode in new[] { "single", "six", "partial-delete", "cancel-delete", "collision", "partial-redo" })
        {
            var folder = Path.Combine(root, "grouped-delete-" + mode);
            Directory.CreateDirectory(folder);
            var selected = Enumerable.Range(0, mode == "single" ? 1 : 6).Select(i =>
            {
                var path = Path.Combine(folder, "item-" + i);
                bool directory = i % 2 == 1;
                if (directory) Directory.CreateDirectory(path);
                File.WriteAllText(directory ? Path.Combine(path, "data") : path, "original-" + i);
                return new FileSystemItem { FullPath = path, Name = Path.GetFileName(path), IsDirectory = directory };
            }).ToArray();
            var entries = new List<UndoBinItem>();
            var files = new FileSystemService((_, _) => { });
            var recycle = new RecycleBinService();
            typeof(RecycleBinService).GetProperty("ShellFactoryOverride", flags)!
                .SetValue(recycle, (Func<object?>)(() => new UndoShell(new UndoBin(entries))));
            string? rejectRedo = null;
            bool initial = true;
            void Recycle(string path, bool directory)
            {
                if (path == rejectRedo || initial && (mode == "cancel-delete" || mode == "partial-delete" && path == selected[2].FullPath))
                    return; // A cancelled/no-op Shell operation must not enter history.
                string recycled = path + "-bin";
                if (directory) Directory.Move(path, recycled); else File.Move(path, recycled);
                entries.RemoveAll(entry => entry.Path == recycled);
                entries.Add(new UndoBinItem(recycled, path, false));
            }
            typeof(FileSystemService).GetProperty("RecycleItemOverride", flags)!.SetValue(files, (Action<string, bool>)Recycle);
            var model = new ExplorerViewModel(files);
            var history = new UndoRedoService();
            var earlier = new RetryOperation { FailUndo = false };
            history.AddOperation(earlier);
            var targets = capture.Invoke(null, [selected])!;
            var failed = (ICollection)delete.Invoke(model, [targets, recycle, history])!;
            initial = false;
            int expectedFailures = mode == "cancel-delete" ? selected.Length : mode == "partial-delete" ? 1 : 0;
            Assert(failed.Count == expectedFailures, mode + ": incorrect failed deletion count.");
            var deleted = selected.Where(item => !File.Exists(item.FullPath) && !Directory.Exists(item.FullPath)).ToArray();
            Assert(deleted.Length == selected.Length - expectedFailures, mode + ": deletion result mismatch.");
            if (deleted.Length == 0)
            {
                Assert(history.Undo() && !history.CanUndo, "Cancelled deletion added an empty history entry.");
                continue;
            }
            var stack = (IEnumerable)typeof(UndoRedoService).GetField("_undoStack", flags)!.GetValue(history)!;
            var entry = stack.Cast<IUndoableOperation>().First();
            Assert(deleted.Length == 1 ? entry is DeleteOperation : entry is BatchOperation, "Deletion did not create one appropriate history entry.");
            var children = entry is BatchOperation
                ? ((IEnumerable)typeof(BatchOperation).GetField("_operations", flags)!.GetValue(entry)!).Cast<DeleteOperation>().ToArray()
                : [(DeleteOperation)entry];
            foreach (var child in children)
                typeof(DeleteOperation).GetProperty("RecycleItemOverride", flags)!.SetValue(child,
                    (Func<string, bool>)(path => { Recycle(path, Directory.Exists(path)); return !File.Exists(path) && !Directory.Exists(path); }));

            string Data(FileSystemItem item) => item.IsDirectory ? Path.Combine(item.FullPath, "data") : item.FullPath;
            if (mode == "collision")
            {
                File.WriteAllText(deleted[0].FullPath, "unrelated");
                Assert(!history.UndoAsync().GetAwaiter().GetResult() && history.CanUndo && !history.CanRedo,
                    "Partial restore advanced history.");
                Assert(File.ReadAllText(deleted[0].FullPath) == "unrelated" && File.Exists(deleted[0].FullPath + "-bin"),
                    "Restore collision damaged existing or recycled data.");
                Assert(deleted.Skip(1).All(item => File.ReadAllText(Data(item)).StartsWith("original-")),
                    "Partial restore did not preserve successful children.");
                var invocations = entries.Sum(item => item.Invocations);
                // Retain the unrelated fixture rather than deleting it to resolve the collision.
                File.Move(deleted[0].FullPath, deleted[0].FullPath + "-unrelated");
                Assert(history.UndoAsync().GetAwaiter().GetResult() && entries.Sum(item => item.Invocations) == invocations + 1,
                    "Retry repeated successful restorations or lost the failed child.");
            }
            else Assert(history.UndoAsync().GetAwaiter().GetResult(), mode + ": one Undo did not restore the whole deletion.");
            Assert(selected.All(item => File.ReadAllText(Data(item)).StartsWith("original-")), mode + ": restored data mismatch.");
            if (mode == "partial-redo")
            {
                rejectRedo = deleted[2].FullPath;
                Assert(!history.RedoAsync().GetAwaiter().GetResult() && history.CanRedo,
                    "Partial Redo discarded retryable history.");
                Assert(File.Exists(Data(deleted[2])) && deleted.Where((_, i) => i != 2).All(item => !File.Exists(item.FullPath) && !Directory.Exists(item.FullPath)),
                    "Partial Redo did not preserve per-child progress.");
                rejectRedo = null;
            }
            Assert(history.RedoAsync().GetAwaiter().GetResult(), mode + ": one Redo/retry did not delete all restored targets.");
            Assert(deleted.All(item => !File.Exists(item.FullPath) && !Directory.Exists(item.FullPath)), mode + ": Redo left deleted targets.");
            Assert(history.UndoAsync().GetAwaiter().GetResult(), mode + ": repeated Undo failed.");
            Assert(history.Undo() && !history.CanUndo, mode + ": grouped deletion corrupted earlier history ordering.");
        }
    }
}

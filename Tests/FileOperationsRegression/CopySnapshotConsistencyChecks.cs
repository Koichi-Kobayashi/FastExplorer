using System.Collections;
using System.IO;
using System.Reflection;
using FastExplorer.Models;
using FastExplorer.Services;

internal static partial class Program
{
    private static void CheckCopySnapshotConsistency(string root)
    {
        // Exercise newly created empty directories and different read/lookup orders.
        // No delays, attribute masking, or resetting metadata to make Undo pass.
        for (int iteration = 0; iteration < 12; iteration++)
        {
            string sample = Path.Combine(root, "snapshot-consistency-" + iteration);
            string source = Path.Combine(sample, "source"), target = Path.Combine(sample, "copy");
            Directory.CreateDirectory(Path.Combine(source, "空の 子フォルダー"));
            Directory.CreateDirectory(Path.Combine(target, "空の 子フォルダー"));
            File.WriteAllText(Path.Combine(source, "資料.txt"), "original contents");
            File.Copy(Path.Combine(source, "資料.txt"), Path.Combine(target, "資料.txt"));
            var operation = new CopyOperation(source, target, true);
            var snapshot = typeof(CopyOperation).GetField("_snapshot", BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(operation)!;
            var directories = (IDictionary)snapshot.GetType().GetProperty("DirectoryData")!.GetValue(snapshot)!;
            foreach (DictionaryEntry directory in directories)
            {
                string path = Path.Combine(target, (string)directory.Key);
                var entry = FileIdentity.CaptureEntry(path)!.Value;
                var saved = (FileAttributes)directory.Value!.GetType().GetProperty("Attributes")!.GetValue(directory.Value)!;
                Assert(saved == entry.Attributes, $"Snapshot mixed directory metadata sources: {path}; saved=0x{(uint)saved:X8}; handle=0x{(uint)entry.Attributes:X8}");
                if (iteration % 3 == 0) _ = new DirectoryInfo(path).Attributes;
                else if (iteration % 3 == 1) _ = Directory.GetFileSystemEntries(path);
                else _ = FileIdentity.Capture(path);
            }
            Assert(operation.Undo() && !Directory.Exists(target), "Read-only metadata lookups made an unchanged copy impossible to Undo.");
            Assert(operation.Redo() && Directory.Exists(Path.Combine(target, "空の 子フォルダー")) &&
                File.ReadAllText(Path.Combine(target, "資料.txt")) == "original contents", "Redo lost copied contents or the empty folder.");
            Assert(operation.Undo() && !Directory.Exists(target), "A refreshed Redo snapshot rejected unchanged contents.");
        }

        foreach (var changed in new[] { FileAttributes.Hidden, FileAttributes.ReadOnly, FileAttributes.System, FileAttributes.Archive, FileAttributes.NotContentIndexed })
        {
            string folder = Path.Combine(root, "directory-attribute-guard-" + changed);
            string source = Path.Combine(folder, "source"), target = Path.Combine(folder, "copy");
            Directory.CreateDirectory(source); Directory.CreateDirectory(target);
            var original = FileIdentity.CaptureEntry(target)!.Value.Attributes;
            var operation = new CopyOperation(source, target, true);
            try
            {
                File.SetAttributes(target, original ^ changed);
                Assert(!operation.Undo() && Directory.Exists(target), "Undo ignored a real directory attribute change: " + changed);
                Assert(FileIdentity.CaptureEntry(target)!.Value.Attributes == (original ^ changed), "Rejected Undo changed the protected directory attributes.");
            }
            finally { File.SetAttributes(target, original); }
            Assert(operation.Undo() && !Directory.Exists(target), "Undo could not retry after restoring the directory attributes.");
        }
    }

    private static void CheckEditedMoveHistory(string root)
    {
        foreach (bool directory in new[] { false, true })
        {
            string folder = Path.Combine(root, "edited-move-history-" + directory);
            string source = Path.Combine(folder, "source"), targetParent = Path.Combine(folder, "target");
            Directory.CreateDirectory(folder); Directory.CreateDirectory(targetParent);
            if (directory) Directory.CreateDirectory(source);
            File.WriteAllText(directory ? Path.Combine(source, "data.txt") : source, "original");
            var service = new FileSystemService((_, _) => { });
            var moved = service.MoveItemWithResultAsync(source, targetParent, new FileTransferContext(), recordHistory: true);
            PumpTransfer(moved);
            string target = Path.Combine(targetParent, "source");
            Assert(moved.Result.Status == TransferStatus.Success && moved.Result.History != null, "Move did not produce successful history.");
            File.WriteAllText(directory ? Path.Combine(target, "data.txt") : target, "edited after move");
            var history = new UndoRedoService(); history.AddOperation(moved.Result.History!);
            Assert(history.Undo() && File.ReadAllText(directory ? Path.Combine(source, "data.txt") : source) == "edited after move",
                "Move Undo must preserve edits when moving the same identified item back.");
            Assert(history.Redo() && File.ReadAllText(directory ? Path.Combine(target, "data.txt") : target) == "edited after move",
                "Move Redo lost the user's edits.");
        }
    }
}

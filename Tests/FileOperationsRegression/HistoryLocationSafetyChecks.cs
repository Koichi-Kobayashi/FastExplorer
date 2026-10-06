using System.IO;
using System.Reflection;
using FastExplorer.Models;
using FastExplorer.Services;

internal static partial class Program
{
    private static void CheckHistoryLocationSafety(string root)
    {
        var failures = new List<string>();
        foreach (bool rename in new[] { false, true })
        foreach (bool directory in new[] { false, true })
        foreach (bool redo in new[] { false, true })
        {
            var parent = Path.Combine(root, $"history-location-{rename}-{directory}-{redo}");
            var original = Path.Combine(parent, "original"); Directory.CreateDirectory(original);
            var oldParent = rename ? original : Path.Combine(parent, "old-parent"); Directory.CreateDirectory(oldParent);
            var source = Path.Combine(oldParent, "old"); var destination = Path.Combine(original, "new");
            if (directory) Directory.CreateDirectory(destination);
            File.WriteAllText(directory ? Path.Combine(destination, "data.txt") : destination, "relocated data");
            var service = new FileSystemService((_, _) => { });
            IUndoableOperation operation = rename ? new RenameOperation(source, destination, directory, service)
                : new MoveOperation(source, destination, directory, service);
            if (redo) Assert(operation.Undo(), "History setup Undo failed.");
            var activeParent = redo ? oldParent : original;
            var relocated = Path.Combine(parent, "relocated"); Directory.Move(activeParent, relocated);
            CreateJunction(activeParent, relocated);
            var activeName = redo ? "old" : "new";
            var relocatedItem = Path.Combine(relocated, activeName);
            var relocatedData = directory ? Path.Combine(relocatedItem, "data.txt") : relocatedItem;
            try
            {
                bool changed = redo ? operation.Redo() : operation.Undo();
                if (changed || !File.Exists(relocatedData)) failures.Add($"History moved relocated data through a parent junction: rename={rename}, directory={directory}, redo={redo}");
                else Assert(File.ReadAllText(relocatedData) == "relocated data", "Rejected history modified relocated contents.");
            }
            finally { Directory.Delete(activeParent, recursive: false); }
            Directory.Move(relocated, activeParent);
            if (File.Exists(directory ? Path.Combine(activeParent, activeName, "data.txt") : Path.Combine(activeParent, activeName)))
                Assert(redo ? operation.Redo() : operation.Undo(), "History could not retry after restoring its parent.");
        }

        // 待機中の転送と削除も、ファイルのIDだけでは親の移動を検出できない。
        var pendingParent = Path.Combine(root, "pending-location"); Directory.CreateDirectory(pendingParent);
        var pendingPath = Path.Combine(pendingParent, "file.txt"); File.WriteAllText(pendingPath, "pending data");
        var assembly = typeof(FileSystemService).Assembly;
        var transferType = assembly.GetType("FastExplorer.Services.TransferSource")!;
        var deleteType = assembly.GetType("FastExplorer.Services.DeleteTarget")!;
        var transfer = ((Array)transferType.GetMethod("Capture", BindingFlags.Static | BindingFlags.NonPublic)!.Invoke(null, [new[] { pendingPath }])!).GetValue(0)!;
        var deletion = ((Array)deleteType.GetMethod("Capture", BindingFlags.Static | BindingFlags.NonPublic)!.Invoke(null,
            [new[] { new FileSystemItem { FullPath = pendingPath, Name = "file.txt" } }])!).GetValue(0)!;
        // 復元済みの状態だけを記録する。実際のごみ箱やシェルの削除は呼び出さない。
        var deleteHistory = new DeleteOperation(pendingPath, false);
        typeof(DeleteOperation).GetMethod("RecordRestoration", BindingFlags.Instance | BindingFlags.NonPublic)!.Invoke(deleteHistory, null);
        var restoredCurrent = typeof(DeleteOperation).GetProperty("IsRestoredTargetCurrent", BindingFlags.Instance | BindingFlags.NonPublic)!;
        Assert((bool)restoredCurrent.GetValue(deleteHistory)!, "Restored deletion target did not match its initial location.");
        var relocatedParent = pendingParent + "-relocated"; Directory.Move(pendingParent, relocatedParent);
        CreateJunction(pendingParent, relocatedParent);
        try
        {
            if ((bool)transferType.GetProperty("IsOriginal", BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(transfer)!)
                failures.Add("Pending transfer accepted a relocated parent through a junction.");
            if ((bool)deleteType.GetProperty("IsOriginalItem", BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(deletion)!)
                failures.Add("Pending deletion accepted a relocated parent through a junction.");
            Assert(!(bool)restoredCurrent.GetValue(deleteHistory)!, "Delete Redo accepted a relocated restored target.");
            Assert(File.ReadAllText(Path.Combine(relocatedParent, "file.txt")) == "pending data", "Target validation modified pending data.");
        }
        finally { Directory.Delete(pendingParent, recursive: false); }
        Directory.Move(relocatedParent, pendingParent);
        Assert((bool)transferType.GetProperty("IsOriginal", BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(transfer)!, "Pending transfer did not recover its original location.");
        Assert((bool)deleteType.GetProperty("IsOriginalItem", BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(deletion)!, "Pending deletion did not recover its original location.");
        Assert((bool)restoredCurrent.GetValue(deleteHistory)!, "Restored deletion target could not recover its original location.");
        Assert(failures.Count == 0, string.Join(Environment.NewLine, failures));

        foreach (bool directory in new[] { false, true })
        {
            var moveRoot = Path.Combine(root, "move-destination-parent-recreation-" + directory);
            var oldParent = Path.Combine(moveRoot, "old"); var newParent = Path.Combine(moveRoot, "new");
            Directory.CreateDirectory(oldParent); Directory.CreateDirectory(newParent);
            var originalItem = Path.Combine(oldParent, "item"); var movedItem = Path.Combine(newParent, "item");
            if (directory) Directory.CreateDirectory(movedItem);
            File.WriteAllText(directory ? Path.Combine(movedItem, "data.txt") : movedItem, "moved data");
            var movement = new MoveOperation(originalItem, movedItem, directory, new FileSystemService((_, _) => { }));
            Directory.Move(oldParent, oldParent + "-saved"); Directory.CreateDirectory(oldParent);
            Assert(!movement.Undo() && File.ReadAllText(directory ? Path.Combine(movedItem, "data.txt") : movedItem) == "moved data" &&
                !Directory.EnumerateFileSystemEntries(oldParent).Any(), "Move Undo moved data into a replaced destination parent.");
            Directory.Delete(oldParent); Directory.Move(oldParent + "-saved", oldParent);
            Assert(movement.Undo(), "Move Undo could not retry after restoring its destination parent.");

            var parent = Path.Combine(root, "copy-parent-recreation-" + directory); Directory.CreateDirectory(parent);
            var target = Path.Combine(parent, "copy");
            if (directory) Directory.CreateDirectory(target);
            File.WriteAllText(directory ? Path.Combine(target, "data.txt") : target, "copy data");
            var operation = new CopyOperation(Path.Combine(parent, "source"), target, directory);
            var savedParent = parent + "-saved"; Directory.Move(parent, savedParent); Directory.CreateDirectory(parent);
            if (directory) Directory.Move(Path.Combine(savedParent, "copy"), target);
            else File.Move(Path.Combine(savedParent, "copy"), target);
            Assert(!operation.Undo() && File.ReadAllText(directory ? Path.Combine(target, "data.txt") : target) == "copy data", "Copy Undo deleted data reparented into a replacement directory.");
            if (directory) Directory.Move(target, Path.Combine(savedParent, "copy"));
            else File.Move(target, Path.Combine(savedParent, "copy"));
            Directory.Delete(parent); Directory.Move(savedParent, parent);
            Assert(operation.Undo(), "Copy Undo could not retry after restoring its original parent directory.");
        }

        var redoRoot = Path.Combine(root, "copy-redo-parent-recreation"); Directory.CreateDirectory(redoRoot);
        var redoSource = Path.Combine(redoRoot, "source.txt"); File.WriteAllText(redoSource, "redo data");
        var redoParent = Path.Combine(redoRoot, "target"); Directory.CreateDirectory(redoParent);
        var redoTarget = Path.Combine(redoParent, "copy.txt"); File.Copy(redoSource, redoTarget);
        var redoCopy = new CopyOperation(redoSource, redoTarget, false);
        Assert(redoCopy.Undo(), "Copy Redo setup failed.");
        Directory.Move(redoParent, redoParent + "-saved"); Directory.CreateDirectory(redoParent);
        Assert(!redoCopy.Redo() && !Directory.EnumerateFileSystemEntries(redoParent).Any(), "Copy Redo published data in a replacement parent.");
        Directory.Delete(redoParent); Directory.Move(redoParent + "-saved", redoParent);
        Assert(redoCopy.Redo() && File.ReadAllText(redoTarget) == "redo data", "Copy Redo could not retry after restoring its parent.");

        // 元から存在するリンクを通した履歴は、同じリンク・リンク先なら引き続き使える。
        var stableParent = Path.Combine(root, "stable-location-link"); Directory.CreateDirectory(stableParent);
        var actual = Path.Combine(stableParent, "actual"); Directory.CreateDirectory(actual);
        var link = Path.Combine(stableParent, "link"); CreateJunction(link, actual);
        try
        {
            File.WriteAllText(Path.Combine(actual, "new.txt"), "stable data");
            var operation = new RenameOperation(Path.Combine(link, "old.txt"), Path.Combine(link, "new.txt"), false,
                new FileSystemService((_, _) => { }));
            Assert(operation.Undo() && File.ReadAllText(Path.Combine(actual, "old.txt")) == "stable data", "Stable existing junction prevented normal Undo.");
            Assert(operation.Redo() && File.ReadAllText(Path.Combine(actual, "new.txt")) == "stable data", "Stable existing junction prevented normal Redo.");
        }
        finally { Directory.Delete(link, recursive: false); }
    }
}

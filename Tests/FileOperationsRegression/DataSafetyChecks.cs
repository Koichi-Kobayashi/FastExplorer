using System.IO;
using System.Reflection;
using FastExplorer.Services;
using FastExplorer.Models;

internal static partial class Program
{
    private static void CheckLongPathHistory(string root)
    {
        var parent = Path.Combine(root, new string('a', 120), new string('b', 120), new string('c', 120));
        Directory.CreateDirectory(parent);
        var source = Path.Combine(parent, "source.txt"); var destination = Path.Combine(parent, "copy.txt");
        File.WriteAllText(source, "long path data"); File.Copy(source, destination);
        var copy = new CopyOperation(source, destination, false);
        Assert(copy.Undo() && !File.Exists(destination), "Copy identity/hash checks failed on a long path.");
        Assert(copy.Redo() && File.ReadAllText(destination) == "long path data", "Long-path Redo failed.");
        var moved = Path.Combine(parent, "moved.txt");
        var service = new FileSystemService((_, _) => { }); service.MoveFile(destination, moved);
        var move = new MoveOperation(destination, moved, false, service);
        Assert(move.Undo() && move.Redo() && File.ReadAllText(moved) == "long path data", "Move identity checks failed on a long path.");
    }

    private sealed class ReplacingDecisionService(bool replaceSource) : FileSystemService((_, _) => { })
    {
        protected override Task<string> ConfirmOverwriteAsync(string source, string destination)
        {
            var path = replaceSource ? source : destination;
            File.Move(path, path + ".old"); File.WriteAllText(path, "replacement");
            return Task.FromResult("Yes");
        }
    }

    private static async Task CheckReplacementDuringOverwriteConfirmation(string root)
    {
        foreach (bool move in new[] { false, true })
        foreach (bool replaceSource in new[] { false, true })
        {
            var parent = Path.Combine(root, "overwrite-replacement-" + move + "-" + replaceSource);
            var source = Path.Combine(parent, "file.txt"); var target = Path.Combine(parent, "target");
            Directory.CreateDirectory(target); File.WriteAllText(source, "source");
            var destination = Path.Combine(target, "file.txt"); File.WriteAllText(destination, "destination");
            var service = new ReplacingDecisionService(replaceSource);
            Assert(!(move ? await service.MoveItemAsync(source, target) : await service.CopyItemAsync(source, target)), "Overwrite confirmation accepted replacement data.");
            Assert(File.ReadAllText(source) == (replaceSource ? "replacement" : "source") && File.ReadAllText(destination) == (replaceSource ? "destination" : "replacement"), "Pending overwrite erased or moved unconfirmed data.");
        }
    }

    private static void CheckDeleteReplacementProtection(string root)
    {
        foreach (bool directory in new[] { false, true })
        {
            var path = Path.Combine(root, "delete-redo-" + directory);
            if (directory) Directory.CreateDirectory(path); else File.WriteAllText(path, "restored");
            var operation = new DeleteOperation(path, directory);
            // Shellの復元完了後と同じ記録を行い、ごみ箱にテストファイルを入れない。
            typeof(DeleteOperation).GetMethod("RecordRestoration", BindingFlags.Instance | BindingFlags.NonPublic)!.Invoke(operation, null);
            if (directory) { Directory.Move(path, path + ".old"); Directory.CreateDirectory(path); }
            else { File.Move(path, path + ".old"); File.WriteAllText(path, "replacement"); }
            Assert(!operation.Redo(), "Delete Redo accepted a replacement.");
            Assert(directory ? Directory.Exists(path) : File.ReadAllText(path) == "replacement", "Delete Redo removed unrelated data.");
        }
    }

    private static void CheckDeleteTargetSnapshot(string root)
    {
        var path = Path.Combine(root, "delete-confirmed.txt"); var other = Path.Combine(root, "delete-unconfirmed.txt");
        File.WriteAllText(path, "confirmed"); File.WriteAllText(other, "unconfirmed");
        var item = new FileSystemItem { FullPath = path, Name = "confirmed", IsDirectory = false };
        var selection = new List<FileSystemItem> { item };
        var type = typeof(FileSystemService).Assembly.GetType("FastExplorer.Services.DeleteTarget")!;
        var targets = (Array)type.GetMethod("Capture", BindingFlags.Static | BindingFlags.NonPublic)!.Invoke(null, [selection])!;
        // 確認ダイアログ待機中に選択リストとWatcher側の同じ項目が変更された状態。
        selection.Clear(); item.FullPath = other; item.Name = "unconfirmed";
        var captured = targets.GetValue(0)!;
        Assert(targets.Length == 1 && (string)type.GetProperty("FullPath")!.GetValue(captured)! == path, "Delete confirmation followed a mutated selection/item path.");
        var original = type.GetProperty("IsOriginalItem", BindingFlags.Instance | BindingFlags.NonPublic)!;
        Assert((bool)original.GetValue(captured)!, "Confirmed target was not recognized.");
        File.Move(path, path + ".old"); File.WriteAllText(path, "replacement");
        Assert(!(bool)original.GetValue(captured)! && File.ReadAllText(other) == "unconfirmed" && File.ReadAllText(path) == "replacement", "Delete confirmation accepted a replacement at the confirmed path.");
    }

    private static void CheckMoveReplacementProtection(string root)
    {
        foreach (bool directory in new[] { false, true })
        foreach (bool rename in new[] { false, true })
        foreach (bool redo in new[] { false, true })
        {
            var source = Path.Combine(root, $"move-identity-{directory}-{rename}-{redo}-source");
            var target = source + "-target";
            if (directory) Directory.CreateDirectory(target); else File.WriteAllText(target, "original");
            var service = new FileSystemService((_, _) => { });
            IUndoableOperation operation = rename ? new RenameOperation(source, target, directory, service) : new MoveOperation(source, target, directory, service);
            var path = redo ? source : target;
            if (redo) Assert(operation.Undo(), "Unchanged move/rename Undo failed.");
            if (directory) { Directory.Move(path, path + ".old"); Directory.CreateDirectory(path); }
            else { File.Move(path, path + ".old"); File.WriteAllText(path, "replacement"); }
            Assert(!(redo ? operation.Redo() : operation.Undo()), "Move/rename history moved a replacement.");
            Assert(directory ? Directory.Exists(path) : File.ReadAllText(path) == "replacement", "Rejected history operation changed the replacement.");
            // 元の項目を戻せば履歴を再試行できる。
            if (directory) { Directory.Delete(path); Directory.Move(path + ".old", path); }
            else { File.Delete(path); File.Move(path + ".old", path); }
            Assert(redo ? operation.Redo() : operation.Undo(), "Identity guard prevented retry with original item.");
        }
    }

    private static void CheckCopyReplacementProtection(string root)
    {
        foreach (bool directory in new[] { false, true })
        {
            var source = Path.Combine(root, "identity-source-" + directory);
            var target = Path.Combine(root, "identity-target-" + directory);
            if (directory) { Directory.CreateDirectory(source); Directory.CreateDirectory(target); }
            else { File.WriteAllText(source, "same"); File.Copy(source, target); }
            var operation = new CopyOperation(source, target, directory);
            // 元の項目を残してIDの即時再利用を避け、同じ名前の別物を置く。
            if (directory) { Directory.Move(target, target + ".old"); Directory.CreateDirectory(target); }
            else
            {
                var modified = File.GetLastWriteTimeUtc(target);
                File.Move(target, target + ".old"); File.WriteAllText(target, "same"); File.SetLastWriteTimeUtc(target, modified);
            }
            Assert(!operation.Undo() && (directory ? Directory.Exists(target) : File.ReadAllText(target) == "same"), "Copy Undo deleted a replacement with identical contents.");
        }
    }

    private static void CheckCopyMetadataProtection(string root)
    {
        var directorySource = Path.Combine(root, "stream-directory-source");
        var directoryTarget = Path.Combine(root, "stream-directory-target");
        Directory.CreateDirectory(directorySource); Directory.CreateDirectory(directoryTarget);
        var directoryCopy = new CopyOperation(directorySource, directoryTarget, true);
        using (var stream = new FileStream(directoryTarget + ":user-data", FileMode.Create, FileAccess.Write))
        using (var writer = new StreamWriter(stream)) writer.Write("folder stream data");
        Assert(!directoryCopy.Undo() && Directory.Exists(directoryTarget), "Undo removed added directory stream data.");
        foreach (var change in new[] { "time", "attributes", "stream", "stream-edit", "stream-remove" })
        {
            var source = Path.Combine(root, "metadata-source-" + change);
            var target = Path.Combine(root, "metadata-target-" + change);
            File.WriteAllText(source, "same content"); File.Copy(source, target);
            void WriteStream(string content)
            {
                using var stream = new FileStream(target + ":user-data", FileMode.Create, FileAccess.Write);
                using var writer = new StreamWriter(stream); writer.Write(content);
            }
            if (change is "stream-edit" or "stream-remove") WriteStream("initial data");
            var modified = File.GetLastWriteTimeUtc(target);
            var operation = new CopyOperation(source, target, false);
            if (change == "time") File.SetLastWriteTimeUtc(target, DateTime.UtcNow.AddDays(-3));
            else if (change == "attributes") File.SetAttributes(target, File.GetAttributes(target) | FileAttributes.Hidden);
            else
            {
                if (change == "stream-remove") File.Delete(target + ":user-data");
                else WriteStream(change == "stream-edit" ? "edited data" : "added stream");
                // メタデータの時刻を保持するアプリが変更した場合も、本体のハッシュだけでは削除しない。
                File.SetLastWriteTimeUtc(target, modified);
            }
            Assert(!operation.Undo() && File.ReadAllText(target) == "same content", "Undo deleted metadata changes: " + change);
        }
    }

    private static void CreateJunction(string path, string target)
    {
        var script = "New-Item -ItemType Junction -Path '" + path.Replace("'", "''") + "' -Target '" + target.Replace("'", "''") + "' -ErrorAction Stop | Out-Null";
        var info = new System.Diagnostics.ProcessStartInfo("powershell.exe") { UseShellExecute = false, CreateNoWindow = true };
        info.ArgumentList.Add("-NoProfile"); info.ArgumentList.Add("-NonInteractive"); info.ArgumentList.Add("-EncodedCommand");
        info.ArgumentList.Add(Convert.ToBase64String(System.Text.Encoding.Unicode.GetBytes(script)));
        using var process = System.Diagnostics.Process.Start(info)!;
        process.WaitForExit();
        Assert(process.ExitCode == 0 && (File.GetAttributes(path) & FileAttributes.ReparsePoint) != 0, "Could not create the test junction.");
    }

    private static async Task CheckMergeLinks(string root)
    {
        foreach (bool sourceLink in new[] { true, false })
        foreach (var mode in new[] { "copy", "move", "command" })
        {
            var parent = Path.Combine(root, "merge-links-" + sourceLink + "-" + mode);
            var source = Path.Combine(parent, "source"); var target = Path.Combine(parent, "target");
            var destination = Path.Combine(target, "source"); var outside = Path.Combine(parent, "outside");
            Directory.CreateDirectory(source); Directory.CreateDirectory(destination); Directory.CreateDirectory(outside);
            File.WriteAllText(Path.Combine(source, "first.txt"), "new"); File.WriteAllText(Path.Combine(destination, "first.txt"), "keep");
            File.WriteAllText(Path.Combine(outside, "secret.txt"), "outside data");
            var link = Path.Combine(sourceLink ? source : destination, "branch");
            Directory.CreateDirectory(Path.Combine(sourceLink ? destination : source, "branch"));
            File.WriteAllText(Path.Combine(sourceLink ? destination : source, "branch", "secret.txt"), "inside data");
            CreateJunction(link, outside);
            try
            {
                var service = new TransferService((_, _) => { });
                var commands = new CommandBarService(service);
                bool success = mode == "move" ? await service.MoveItemAsync(source, target)
                    : mode == "copy" ? await service.CopyItemAsync(source, target, overwrite: true)
                    : (await commands.ExecuteCommandAsync(commands.ParseInput("copy source target\\source", 0, parent, false))).Success;
                Assert(!success, "Transfer followed a junction: " + mode);
                Assert(File.ReadAllText(Path.Combine(outside, "secret.txt")) == "outside data", "Transfer lost or overwrote outside data.");
                Assert(File.ReadAllText(Path.Combine(source, "first.txt")) == "new" && File.ReadAllText(Path.Combine(destination, "first.txt")) == "keep", "Link rejection occurred after partial changes.");
            }
            finally { Directory.Delete(link); }
        }
    }

    private static async Task CheckUnapprovedPublishCollision(string root)
    {
        var parent = Path.Combine(root, "publish-collision");
        var source = Path.Combine(parent, "source", "large.bin");
        var target = Path.Combine(parent, "target");
        Directory.CreateDirectory(Path.GetDirectoryName(source)!); Directory.CreateDirectory(target);
        File.WriteAllBytes(source, new byte[64 * 1024 * 1024]);
        var destination = Path.Combine(target, "large.bin");
        using var watcher = new FileSystemWatcher(target, ".fastexplorer-*.tmp");
        Exception? watcherError = null;
        using var created = new ManualResetEventSlim();
        watcher.Created += (_, _) =>
        {
            try { using var file = new FileStream(destination, FileMode.CreateNew); using var writer = new StreamWriter(file); writer.Write("concurrent data"); }
            catch (Exception ex) { watcherError = ex; }
            finally { created.Set(); }
        };
        watcher.EnableRaisingEvents = true;
        var service = new TransferService((_, _) => { });
        var success = await Task.Run(() => service.CopyItemAsync(source, target));
        Assert(created.Wait(TimeSpan.FromSeconds(5)) && watcherError == null, "Failed to arrange a publish collision.");
        Assert(!success && File.ReadAllText(destination) == "concurrent data" && new FileInfo(source).Length == 64 * 1024 * 1024, "Copy overwrote a file created without approval during staging.");
    }

    private sealed class ConcurrentDecisionService() : FileSystemService((_, _) => { })
    {
        public readonly TaskCompletionSource<string> FirstA = new();
        public readonly TaskCompletionSource<string> FirstB = new();
        public int CountB;
        protected override Task<string> ConfirmOverwriteAsync(string source, string destination)
        {
            if (source.Contains("source-A")) return FirstA.Task;
            return ++CountB == 1 ? FirstB.Task : Task.FromResult("No");
        }
    }

    private static async Task CheckConcurrentOverwriteDecisions(string root)
    {
        foreach (bool move in new[] { false, true })
        {
            var parent = Path.Combine(root, "concurrent-decisions-" + move);
            var target = Path.Combine(parent, "target");
            foreach (var name in new[] { "source-A", "source-B" })
            {
                Directory.CreateDirectory(Path.Combine(parent, name));
                Directory.CreateDirectory(Path.Combine(target, name));
                foreach (var file in new[] { "first.txt", "second.txt" })
                {
                    File.WriteAllText(Path.Combine(parent, name, file), "new");
                    File.WriteAllText(Path.Combine(target, name, file), "keep");
                }
            }
            var service = new ConcurrentDecisionService();
            Task<bool> Start(string name) => move ? service.MoveItemAsync(Path.Combine(parent, name), target)
                : service.CopyItemAsync(Path.Combine(parent, name), target);
            var a = Start("source-A"); var b = Start("source-B");
            service.FirstA.SetResult("YesToAll");
            Assert(await a, "First concurrent transfer failed.");
            service.FirstB.SetResult("Yes");
            Assert(await b && service.CountB == 2, "An unrelated transfer inherited YesToAll.");
            Assert(File.ReadAllText(Path.Combine(target, "source-B", "second.txt")) == "keep", "Concurrent transfer overwrote an unapproved file.");
        }
    }

    private static void CheckAtomicCreation(string root)
    {
        var path = Path.Combine(root, "concurrent-creation.txt");
        File.WriteAllText(path, "other application's data");
        var create = typeof(FileSystemService).Assembly.GetType("FastExplorer.Services.FileTransfer")!
            .GetMethod("CreateNewFile", BindingFlags.Static | BindingFlags.NonPublic)!;
        bool rejected = false;
        try { create.Invoke(null, [path]); }
        catch (TargetInvocationException ex) when (ex.InnerException is IOException) { rejected = true; }
        Assert(rejected && File.ReadAllText(path) == "other application's data", "New-file creation truncated a concurrently created file.");
        File.Delete(path);
        create.Invoke(null, [path]);
        Assert(File.Exists(path) && new FileInfo(path).Length == 0, "Atomic new-file creation failed.");
    }
}

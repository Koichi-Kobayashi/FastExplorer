using System.IO;
using System.Reflection;
using FastExplorer.Models;
using FastExplorer.Services;
using System.IO.Compression;

internal static partial class Program
{
    private static void CheckFinalPublicationSafety(string root)
    {
        var parent = Path.Combine(root, "final-publication"); Directory.CreateDirectory(parent);
        var target = Path.Combine(parent, "target.txt"); var staging = Path.Combine(parent, "prepared.txt");
        File.WriteAllText(target, "original data"); File.WriteAllText(staging, "copied data");
        var type = typeof(FileSystemService).Assembly.GetType("FastExplorer.Services.FilePublication")!;
        var publication = Activator.CreateInstance(type, BindingFlags.Instance | BindingFlags.NonPublic, null, [target, true], null)!;
        bool saved = false, rejected = false;
        Action commit = () =>
        {
            // 検証と最終反映の境界で別アプリの保存を差し込む。時間待ちには依存しない。
            try { File.WriteAllText(target, "concurrent save"); saved = true; }
            catch (IOException) { }
        };
        try { type.GetMethod("PublishCore", BindingFlags.Instance | BindingFlags.NonPublic)!.Invoke(publication, [staging, commit]); }
        catch (TargetInvocationException) { rejected = true; }
        Assert(!saved || (rejected && File.ReadAllText(target) == "concurrent save"), "Final publication erased a concurrent save.");
        Assert(File.ReadAllText(target) == (saved ? "concurrent save" : "copied data"), "Final publication retained the wrong destination data.");
        if (saved)
        {
            var backups = Directory.EnumerateFiles(parent, ".fastexplorer-replaced-*").ToArray();
            Assert(backups.Length == 1 && File.ReadAllText(backups[0]) == "original data", "Failed publication lost the previous destination while a new save occupied its path.");
        }
    }

    private static void CheckDelayedCopyHistory(string root)
    {
        foreach (bool directory in new[] { false, true })
        foreach (bool direct in new[] { false, true })
        foreach (var change in new[] { "edit", "stream", "unchanged" })
        {
            var parent = Path.Combine(root, $"delayed-copy-history-{directory}-{direct}-{change}"); Directory.CreateDirectory(parent);
            var source = Path.Combine(parent, directory ? "source" : "source.txt");
            if (directory) Directory.CreateDirectory(source);
            File.WriteAllText(directory ? Path.Combine(source, "file.txt") : source, "copied data");
            var targetParent = Path.Combine(parent, "target"); Directory.CreateDirectory(targetParent);
            var target = Path.Combine(targetParent, Path.GetFileName(source));
            CopyOperation history;
            if (direct)
            {
                var transfer = typeof(FileSystemService).Assembly.GetType("FastExplorer.Services.FileTransfer")!;
                history = (CopyOperation)transfer.GetMethod(directory ? "CopyNewDirectoryWithHistory" : "CopyFileWithHistory", BindingFlags.Static | BindingFlags.NonPublic)!
                    .Invoke(null, directory ? [source, target] : [source, target, false])!;
            }
            else
            {
                var result = ((Task<(bool Success, CopyOperation? History)>)typeof(FileSystemService)
                    .GetMethod("CopyItemWithHistoryAsync", BindingFlags.Instance | BindingFlags.NonPublic)!
                    .Invoke(new FileSystemService((_, _) => { }), [source, targetParent, false])!).GetAwaiter().GetResult();
                Assert(result.Success && result.History != null, "Copy service did not return the prepared history.");
                history = result.History!;
            }
            var data = directory ? Path.Combine(target, "file.txt") : target;
            var timestamp = File.GetLastWriteTimeUtc(data);
            if (change == "edit") { File.WriteAllText(data, "saved before history registration"); File.SetLastWriteTimeUtc(data, timestamp); }
            if (change == "stream") File.WriteAllText(target + ":extra", "saved stream before registration");
            var undo = new UndoRedoService(); undo.AddOperation(history);
            bool undone = undo.Undo();
            Assert(undone == (change == "unchanged"), "Copy history adopted a save made before registration: " + directory + direct + change);
            if (!undone)
            {
                Assert(File.ReadAllText(data) == (change == "edit" ? "saved before history registration" : "copied data"), "Copy Undo deleted a saved file.");
                if (change == "stream") Assert(File.ReadAllText(target + ":extra") == "saved stream before registration", "Copy Undo deleted saved stream data.");
            }
            else Assert(!File.Exists(target) && !Directory.Exists(target) && undo.Redo(), "Unedited prepared copy did not support Undo/Redo.");
            Assert(File.ReadAllText(directory ? Path.Combine(source, "file.txt") : source) == "copied data", "Prepared history changed its source data.");
        }
    }

    private static void CheckPublicationRollback(string root)
    {
        var type = typeof(FileSystemService).Assembly.GetType("FastExplorer.Services.FilePublication")!;
        foreach (var mode in new[] { "success", "source-lock", "fault", "readonly", "extended" })
        {
            var parent = Path.Combine(root, "publication-rollback-" + mode); Directory.CreateDirectory(parent);
            var target = Path.Combine(parent, "target.txt"); var source = Path.Combine(parent, "source.txt");
            File.WriteAllText(target, "original target"); File.WriteAllText(target + ":extra", "original extra");
            File.WriteAllText(source, "incoming data"); File.WriteAllText(source + ":extra", "incoming extra");
            if (mode == "readonly") File.SetAttributes(target, File.GetAttributes(target) | FileAttributes.ReadOnly);
            var timestamp = File.GetLastWriteTimeUtc(target); var attributes = File.GetAttributes(target);
            var destination = mode == "extended" ? @"\\?\" + target : target;
            var publication = Activator.CreateInstance(type, BindingFlags.Instance | BindingFlags.NonPublic, null, [destination, true], null)!;
            FileStream? sourceLock = mode == "source-lock" ? new(source, FileMode.Open, FileAccess.Read, FileShare.Read) : null;
            bool failed = false;
            try
            {
                Action? fault = mode == "fault" ? () => throw new IOException("injected publication failure") : null;
                try { type.GetMethod("PublishCore", BindingFlags.Instance | BindingFlags.NonPublic)!.Invoke(publication, [source, fault]); }
                catch (TargetInvocationException ex) when (ex.InnerException is IOException) { failed = true; }
            }
            finally { sourceLock?.Dispose(); }
            bool success = mode is "success" or "extended";
            Assert(failed == !success, "Publication failure behavior changed: " + mode);
            Assert(File.ReadAllText(target) == (success ? "incoming data" : "original target"), "Publication failure damaged destination: " + mode);
            Assert(File.ReadAllText(target + ":extra") == (success ? "incoming extra" : "original extra"), "Publication failure lost stream data: " + mode);
            Assert(!Directory.EnumerateFiles(parent, ".fastexplorer-replaced-*").Any(), "Publication failed to restore or clean its backup: " + mode);
            if (!success)
                Assert(File.ReadAllText(source) == "incoming data" && File.GetLastWriteTimeUtc(target) == timestamp && File.GetAttributes(target) == attributes, "Rollback changed source or original metadata.");
            else Assert(!File.Exists(source), "Successful publication did not move prepared content.");
            File.SetAttributes(target, File.GetAttributes(target) & ~FileAttributes.ReadOnly);
        }

        var moveParent = Path.Combine(root, "protected-overwrite-move"); Directory.CreateDirectory(moveParent);
        var moveSource = Path.Combine(moveParent, "source.txt"); var moveTarget = Path.Combine(moveParent, "target.txt");
        File.WriteAllText(moveSource, "moved data"); File.WriteAllText(moveTarget, "old data");
        var service = new FileSystemService((_, _) => { });
        using (var locked = new FileStream(moveSource, FileMode.Open, FileAccess.Read, FileShare.Read))
        {
            bool rejected = false;
            try { service.MoveFile(moveSource, moveTarget, overwrite: true); }
            catch (IOException) { rejected = true; }
            Assert(rejected && File.ReadAllText(moveTarget) == "old data", "Failed overwrite move discarded destination.");
        }
        Assert(File.ReadAllText(moveSource) == "moved data" && !Directory.EnumerateFiles(moveParent, ".fastexplorer-replaced-*").Any(), "Failed move did not restore all original data.");
        service.MoveFile(moveSource, moveTarget, overwrite: true);
        Assert(!File.Exists(moveSource) && File.ReadAllText(moveTarget) == "moved data", "Protected overwrite move failed normally.");
    }

    private static void CheckZipOverwriteConsent(string root)
    {
        var method = typeof(FileSystemService).Assembly.GetType("FastExplorer.ShellContextMenu.FilesContextMenuWrapper")!
            .GetMethod("ExtractZipFileWithConfirmation", BindingFlags.Static | BindingFlags.NonPublic)!;
        foreach (var mode in new[] { "cancel", "approve", "new", "edit", "create" })
        {
            var parent = Path.Combine(root, "zip-consent-" + mode); Directory.CreateDirectory(parent);
            var output = Path.Combine(parent, "output"); Directory.CreateDirectory(output);
            var keep = Path.Combine(output, "keep.txt"); var fresh = Path.Combine(output, "new.txt");
            if (mode != "new") File.WriteAllText(keep, "original keep");
            var zip = Path.Combine(parent, "archive.zip");
            using (var archive = ZipFile.Open(zip, ZipArchiveMode.Create))
                foreach (var name in new[] { "keep.txt", "new.txt" })
                { using var writer = new StreamWriter(archive.CreateEntry(name).Open()); writer.Write("archive " + name); }
            int prompts = 0; bool failed = false, completed = false;
            Func<string[], bool> confirm = paths =>
            {
                prompts++;
                Assert(paths.SequenceEqual(new[] { keep }) && File.ReadAllText(keep) == "original keep", "ZIP consent did not identify the original collision before changes.");
                if (mode == "edit") File.WriteAllText(keep, "saved during confirmation");
                if (mode == "create") File.WriteAllText(fresh, "created during confirmation");
                return mode != "cancel";
            };
            try { completed = (bool)method.Invoke(null, [zip, output, confirm])!; }
            catch (TargetInvocationException ex) when (ex.InnerException is IOException) { failed = true; }
            Assert(prompts == (mode == "new" ? 0 : 1), "ZIP overwrite prompt was skipped or shown without a collision.");
            Assert(completed == (mode is "approve" or "new") && failed == (mode is "edit" or "create"), "ZIP overwrite consent was ignored.");
            var expected = mode switch { "edit" => "saved during confirmation", "approve" or "new" => "archive keep.txt", _ => "original keep" };
            Assert(File.ReadAllText(keep) == expected, "ZIP extraction erased unapproved data: " + mode);
            Assert(mode is "approve" or "new" ? File.ReadAllText(fresh) == "archive new.txt" : mode == "create" ? File.ReadAllText(fresh) == "created during confirmation" : !File.Exists(fresh), "ZIP cancellation or a concurrent save partially extracted other entries.");
            Assert(!Directory.EnumerateDirectories(output, ".fastexplorer-extract-*").Any(), "ZIP consent handling left temporary directories.");
        }
    }

    private static void CheckNewStreamDuringLease(string root)
    {
        var type = typeof(FileSystemService).Assembly.GetType("FastExplorer.Services.CopyDeletionLease")!;
        foreach (bool directory in new[] { false, true })
        {
            var path = Path.Combine(root, "lease-new-stream-" + directory);
            if (directory) Directory.CreateDirectory(path); else File.WriteAllText(path, "original data");
            bool created = false, rejected = false;
            using (var lease = (IDisposable)Activator.CreateInstance(type, BindingFlags.Instance | BindingFlags.NonPublic, null, [path], null)!)
            {
                try
                {
                    using var stream = new FileStream(path + ":new-data", FileMode.CreateNew, FileAccess.Write, FileShare.Read | FileShare.Delete);
                    stream.Write("new stream data"u8); created = true;
                }
                catch (IOException) { }
                if (created)
                {
                    try { type.GetMethod("Delete", BindingFlags.Instance | BindingFlags.NonPublic)!.Invoke(lease, null); }
                    catch (TargetInvocationException) { rejected = true; }
                }
            }
            Assert(!created || rejected && (directory ? Directory.Exists(path) : File.Exists(path)), "A deletion lease discarded a stream created after verification.");
            if (created) Assert(File.ReadAllText(path + ":new-data") == "new stream data", "Delete discarded newly created stream content.");
        }
    }

    private static void CheckConfirmedPublicationRetention(string root)
    {
        var assembly = typeof(FileSystemService).Assembly;
        var publicationType = assembly.GetType("FastExplorer.Services.FilePublication")!;
        var transferType = assembly.GetType("FastExplorer.Services.FileTransfer")!;
        foreach (bool move in new[] { false, true })
        {
            var parent = Path.Combine(root, "confirmed-publication-" + move); Directory.CreateDirectory(parent);
            var source = Path.Combine(parent, "source.txt"); var destination = Path.Combine(parent, "destination.txt");
            File.WriteAllText(source, "incoming data"); File.WriteAllText(destination, "confirmed original");
            var publication = Activator.CreateInstance(publicationType, BindingFlags.Instance | BindingFlags.NonPublic, null, [destination, true], null)!;
            var timestamp = File.GetLastWriteTimeUtc(destination);
            // 確認が終わった後、転送を開始する直前の保存。確認時の版を作り直してはいけない。
            File.WriteAllText(destination, "saved after approval"); File.SetLastWriteTimeUtc(destination, timestamp);
            bool rejected = false;
            try
            {
                if (move) typeof(FileSystemService).GetMethod("MoveFileChecked", BindingFlags.Instance | BindingFlags.NonPublic)!
                    .Invoke(new FileSystemService((_, _) => { }), [source, destination, publication]);
                else transferType.GetMethod("CopyFileChecked", BindingFlags.Static | BindingFlags.NonPublic)!
                    .Invoke(null, [source, destination, publication, false]);
            }
            catch (TargetInvocationException ex) when (ex.InnerException is IOException) { rejected = true; }
            Assert(rejected && File.ReadAllText(source) == "incoming data" && File.ReadAllText(destination) == "saved after approval", "Transfer recreated the confirmed version and discarded a later save.");
            Assert(Directory.EnumerateFiles(parent).Count() == 2, "Rejected confirmed transfer left temporary files.");
        }

        var streamParent = Path.Combine(root, "publication-late-backup-stream"); Directory.CreateDirectory(streamParent);
        var target = Path.Combine(streamParent, "target.txt"); var staged = Path.Combine(streamParent, "prepared.txt");
        File.WriteAllText(target, "old data"); File.WriteAllText(staged, "new data");
        var publishing = Activator.CreateInstance(publicationType, BindingFlags.Instance | BindingFlags.NonPublic, null, [target, true], null)!;
        string? backup = null;
        Action addStream = () =>
        {
            backup = Directory.EnumerateFiles(streamParent, ".fastexplorer-replaced-*").Single();
            using var stream = new FileStream(backup + ":new-data", FileMode.CreateNew, FileAccess.Write, FileShare.Read | FileShare.Delete);
            stream.Write("saved extra data"u8);
        };
        publicationType.GetMethod("PublishCore", BindingFlags.Instance | BindingFlags.NonPublic)!.Invoke(publishing, [staged, addStream]);
        Assert(File.ReadAllText(target) == "new data" && backup != null && File.ReadAllText(backup) == "old data", "Publication deleted a backup with newly saved data.");
        Assert(File.ReadAllText(backup + ":new-data") == "saved extra data", "Publication deleted late stream data.");
    }
}

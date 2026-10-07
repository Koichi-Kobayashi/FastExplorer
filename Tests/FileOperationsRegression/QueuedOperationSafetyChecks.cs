using System.IO;
using System.Reflection;
using FastExplorer.Models;
using FastExplorer.Services;

internal static partial class Program
{
    private static void CheckQueuedOperationSafety(string root)
    {
        var failures = new List<string>();
        var assembly = typeof(FileSystemService).Assembly;
        void Verify(bool safe, string issue) { if (!safe) failures.Add(issue); else Assert(safe, issue); }
        foreach (bool rename in new[] { false, true })
        foreach (bool directory in new[] { false, true })
        {
            var parent = Path.Combine(root, $"delayed-native-history-{rename}-{directory}"); Directory.CreateDirectory(parent);
            var from = Path.Combine(parent, "from"); var to = Path.Combine(parent, "to");
            if (directory) Directory.CreateDirectory(from);
            File.WriteAllText(directory ? Path.Combine(from, "data") : from, "original");
            var service = new FileSystemService((_, target) =>
            {
                if (directory) { Directory.Move(target, target + "-saved"); Directory.CreateDirectory(target); }
                else File.Move(target, target + "-saved");
                File.WriteAllText(directory ? Path.Combine(target, "data") : target, "unrelated");
            });
            var type = rename ? typeof(RenameOperation) : typeof(MoveOperation);
            var factory = type.GetMethod("FromPending", BindingFlags.Static | BindingFlags.NonPublic);
            IUndoableOperation? history = (IUndoableOperation?)factory?.Invoke(null, [from, to, directory, service]);
            if (directory) service.MoveDirectory(from, to); else service.MoveFile(from, to);
            history ??= rename ? new RenameOperation(from, to, directory, service) : new MoveOperation(from, to, directory, service);
            bool undone = history.Undo();
            Verify(!undone && File.Exists(directory ? Path.Combine(to, "data") : to), $"Delayed {(rename ? "rename" : "move")} history adopted a replacement (directory={directory}).");
            Verify(File.ReadAllText(directory ? Path.Combine(to + "-saved", "data") : to + "-saved") == "original", "Delayed history lost the displaced original.");
        }
        foreach (bool rename in new[] { false, true })
        foreach (bool directory in new[] { false, true })
        foreach (bool redo in new[] { false, true })
        {
            var parent = Path.Combine(root, $"transition-history-{rename}-{directory}-{redo}"); Directory.CreateDirectory(parent);
            var from = Path.Combine(parent, "from"); var to = Path.Combine(parent, "to");
            if (directory) Directory.CreateDirectory(to);
            File.WriteAllText(directory ? Path.Combine(to, "data") : to, "original");
            bool replace = !redo;
            var service = new FileSystemService((_, target) =>
            {
                if (!replace) return;
                replace = false;
                if (directory) { Directory.Move(target, target + "-saved"); Directory.CreateDirectory(target); }
                else File.Move(target, target + "-saved");
                File.WriteAllText(directory ? Path.Combine(target, "data") : target, "unrelated");
            });
            IUndoableOperation history = rename ? new RenameOperation(from, to, directory, service) : new MoveOperation(from, to, directory, service);
            if (redo) { Assert(history.Undo(), "Transition setup Undo failed."); replace = true; Assert(history.Redo(), "Transition Redo failed."); }
            else Assert(history.Undo(), "Transition Undo failed.");
            var active = redo ? to : from;
            bool changed = redo ? history.Undo() : history.Redo();
            Verify(!changed && File.Exists(directory ? Path.Combine(active, "data") : active), $"History transition adopted an unrelated {(rename ? "rename" : "move")} item (directory={directory}, redo={redo}).");
        }
        foreach (var command in new[] { "del", "move", "ren", "copy" })
        foreach (bool directory in new[] { false, true })
        {
            var parent = Path.Combine(root, $"queued-command-{command}-{directory}"); Directory.CreateDirectory(parent);
            var source = Path.Combine(parent, "source"); var target = Path.Combine(parent, "target");
            if (directory) Directory.CreateDirectory(source);
            File.WriteAllText(directory ? Path.Combine(source, "data") : source, "original");
            if (command == "copy" && !directory) File.WriteAllText(target, "confirmed target");
            var commands = new CommandBarService(new FileSystemService((_, _) => { }));
            Action queued = () =>
            {
                if (command == "copy" && !directory) { File.WriteAllText(target, "newly saved target"); return; }
                if (directory) { Directory.Move(source, source + "-saved"); Directory.CreateDirectory(source); }
                else File.Move(source, source + "-saved");
                File.WriteAllText(directory ? Path.Combine(source, "data") : source, "unrelated");
            };
            typeof(CommandBarService).GetProperty("BeforeFileOperation", BindingFlags.Instance | BindingFlags.NonPublic)!.SetValue(commands, queued);
            var input = command == "del" ? "del source" : command + " source target";
            var result = commands.ExecuteCommandAsync(commands.ParseInput(input, 0, parent, false)).GetAwaiter().GetResult();
            Verify(!result.Success && File.ReadAllText(command == "copy" && !directory ? target : directory ? Path.Combine(source, "data") : source) ==
                (command == "copy" && !directory ? "newly saved target" : "unrelated"), $"Queued {command} acted on changed data (directory={directory}).");
        }
        foreach (bool overwrite in new[] { false, true })
        {
            var parent = Path.Combine(root, "publication-recreated-parent-" + overwrite); Directory.CreateDirectory(parent);
            var target = Path.Combine(parent, "target"); var staging = Path.Combine(root, "prepared-parent-" + overwrite); File.WriteAllText(staging, "incoming");
            if (overwrite) File.WriteAllText(target, "original");
            var publicationType = assembly.GetType("FastExplorer.Services.FilePublication")!;
            var publication = Activator.CreateInstance(publicationType, BindingFlags.Instance | BindingFlags.NonPublic, null, [target, overwrite], null)!;
            Directory.Move(parent, parent + "-saved"); Directory.CreateDirectory(parent);
            if (overwrite) File.Move(Path.Combine(parent + "-saved", "target"), target);
            bool rejected = false;
            try { publicationType.GetMethod("Publish", BindingFlags.Instance | BindingFlags.NonPublic)!.Invoke(publication, [staging]); }
            catch (TargetInvocationException ex) when (ex.InnerException is IOException) { rejected = true; }
            Verify(rejected && File.Exists(staging) && (!overwrite || File.ReadAllText(target) == "original"), "Publication ignored a replaced destination parent: " + overwrite);
        }
        {
            var parent = Path.Combine(root, "linked-new-copy"); Directory.CreateDirectory(parent);
            var source = Path.Combine(parent, "source"); Directory.CreateDirectory(source); File.WriteAllText(Path.Combine(source, "data"), "original");
            var actual = Path.Combine(parent, "actual"); Directory.CreateDirectory(actual);
            var link = Path.Combine(parent, "link"); CreateJunction(link, actual);
            bool rejected = false;
            try { assembly.GetType("FastExplorer.Services.FileTransfer")!.GetMethod("CopyNewDirectory", BindingFlags.Static | BindingFlags.NonPublic)!.Invoke(null, [source, Path.Combine(link, "copied")]); }
            catch (TargetInvocationException ex) when (ex.InnerException is IOException) { rejected = true; }
            Verify(rejected && !Directory.EnumerateFileSystemEntries(actual).Any(), "New folder copy wrote through a destination junction.");
            Directory.Delete(link, false);
        }
        {
            var path = Path.Combine(root, "empty-merge-late-stream"); Directory.CreateDirectory(path);
            File.WriteAllText(path + ":saved", "additional data");
            var transferType = assembly.GetType("FastExplorer.Services.FileTransfer")!;
            var method = transferType.GetMethod("DeleteMergedDirectory", BindingFlags.Static | BindingFlags.NonPublic);
            bool rejected = false;
            try
            {
                if (method == null) transferType.GetMethod("DeleteEmptyDirectory", BindingFlags.Static | BindingFlags.NonPublic)!.Invoke(null, [path]);
                else { var identityType = assembly.GetType("FastExplorer.Services.FileIdentity")!; var identity = identityType.GetMethod("Capture", BindingFlags.Static | BindingFlags.NonPublic)!.Invoke(null, [path]); method.Invoke(null, [path, identity]); }
            }
            catch (TargetInvocationException ex) when (ex.InnerException is IOException) { rejected = true; }
            Verify(rejected && Directory.Exists(path), "Empty merged directory cleanup discarded additional data.");
        }
        if (failures.Count > 0) Console.WriteLine(string.Join(Environment.NewLine, failures));
        Assert(failures.Count == 0, "Queued operation safety audit failed: " + failures.Count);
    }

    private static void CheckDeletionPlanAndDropHistory(string root)
    {
        foreach (var mode in new[] { "normal", "trailing", "readonly-directory", "readonly-file", "new-child", "replaced-child", "junction" })
        {
            var parent = Path.Combine(root, "deletion-plan-" + mode); Directory.CreateDirectory(parent);
            var source = Path.Combine(parent, "source"); Directory.CreateDirectory(source);
            var sub = Path.Combine(source, "sub"); Directory.CreateDirectory(sub);
            var file = Path.Combine(sub, "data"); File.WriteAllText(file, "original");
            File.WriteAllText(source + ":extra", "directory extra"); File.WriteAllText(file + ":extra", "file extra");
            var actual = Path.Combine(parent, "outside"); Directory.CreateDirectory(actual); File.WriteAllText(Path.Combine(actual, "keep"), "external data");
            if (mode == "readonly-directory") File.SetAttributes(sub, File.GetAttributes(sub) | FileAttributes.ReadOnly);
            if (mode == "readonly-file") File.SetAttributes(file, File.GetAttributes(file) | FileAttributes.ReadOnly);
            if (mode == "junction") CreateJunction(Path.Combine(source, "link"), actual);
            var commands = new CommandBarService(new FileSystemService((_, _) => { }));
            Action queued = () =>
            {
                if (mode == "new-child") File.WriteAllText(Path.Combine(source, "new"), "newly created");
                if (mode == "replaced-child") { File.Move(file, Path.Combine(parent, "saved")); File.WriteAllText(file, "replacement"); }
            };
            typeof(CommandBarService).GetProperty("BeforeFileOperation", BindingFlags.Instance | BindingFlags.NonPublic)!.SetValue(commands, queued);
            var result = commands.ExecuteCommandAsync(commands.ParseInput(mode == "trailing" ? "del source/" : "del source", 0, parent, false)).GetAwaiter().GetResult();
            bool reject = mode is "readonly-file" or "new-child" or "replaced-child";
            Assert(result.Success == !reject && Directory.Exists(source) == reject, "Deletion plan behavior changed: " + mode);
            Assert(File.ReadAllText(Path.Combine(actual, "keep")) == "external data", "Recursive deletion followed a junction.");
            if (reject)
            {
                Assert(File.ReadAllText(file) == (mode == "replaced-child" ? "replacement" : "original"), "Rejected deletion partially removed its tree.");
                Assert(File.ReadAllText(source + ":extra") == "directory extra", "Rejected deletion lost directory stream data.");
                if (mode == "readonly-file") File.SetAttributes(file, File.GetAttributes(file) & ~FileAttributes.ReadOnly);
            }
        }
        var drop = typeof(FastExplorer.ViewModels.Pages.ExplorerPageViewModel).GetMethod("DropItemsCoreAsync", BindingFlags.Static | BindingFlags.NonPublic)!;
        foreach (bool directory in new[] { false, true })
        {
            var parent = Path.Combine(root, "drop-delayed-history-" + directory); Directory.CreateDirectory(parent);
            var from = Path.Combine(parent, "item"); var destination = Path.Combine(parent, "destination"); Directory.CreateDirectory(destination);
            var target = Path.Combine(destination, "item");
            if (directory) Directory.CreateDirectory(from);
            File.WriteAllText(directory ? Path.Combine(from, "data") : from, "moved original");
            var service = new FileSystemService((_, path) =>
            {
                if (directory) { Directory.Move(path, path + "-saved"); Directory.CreateDirectory(path); }
                else File.Move(path, path + "-saved");
                File.WriteAllText(directory ? Path.Combine(path, "data") : path, "new unrelated");
            });
            var history = new UndoRedoService();
            Assert(((Task<bool>)drop.Invoke(null, [new List<string> { from }, destination, false, service, history])!).GetAwaiter().GetResult(), "Delayed drop did not complete.");
            Assert(history.CanUndo && !history.Undo() && File.ReadAllText(directory ? Path.Combine(target, "data") : target) == "new unrelated", "Drop history adopted a replacement before registration.");
            Assert(File.ReadAllText(directory ? Path.Combine(target + "-saved", "data") : target + "-saved") == "moved original", "Drop lost its moved original.");
        }
    }
}

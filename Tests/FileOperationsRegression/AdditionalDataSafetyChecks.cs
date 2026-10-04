using System.IO;
using System.IO.Compression;
using System.Reflection;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ShellContextMenu;
using FastExplorer.ViewModels.Pages;

internal static partial class Program
{
    private static void CheckTemporaryCleanupLinks(string root)
    {
        var cleanup = typeof(FileSystemService).Assembly.GetType("FastExplorer.Services.FileTransfer")!
            .GetMethod("DeleteTemporaryDirectory", BindingFlags.Static | BindingFlags.NonPublic)!;
        foreach (var kind in new[] { "child", "root", "ancestor" })
        {
            var parent = Path.Combine(root, "cleanup-links-" + kind);
            var outside = Path.Combine(parent, "outside"); Directory.CreateDirectory(outside);
            var protectedFile = Path.Combine(outside, "keep.txt"); File.WriteAllText(protectedFile, "outside data");
            File.SetAttributes(protectedFile, File.GetAttributes(protectedFile) | FileAttributes.ReadOnly);
            var staging = Path.Combine(parent, "staging");
            var link = kind == "child" ? Path.Combine(staging, "link") : staging;
            if (kind == "child") { Directory.CreateDirectory(staging); File.WriteAllText(Path.Combine(staging, "owned.txt"), "owned"); }
            CreateJunction(link, outside);
            if (kind == "ancestor") Directory.CreateDirectory(Path.Combine(outside, "nested"));
            try
            {
                bool rejected = false;
                try { cleanup.Invoke(null, [kind == "ancestor" ? Path.Combine(link, "nested") : staging + "\\"]); }
                catch (TargetInvocationException ex) when (ex.InnerException is IOException) { rejected = true; }
                Assert(rejected == (kind == "ancestor"), "Temporary cleanup handled a link incorrectly: " + kind);
                Assert(File.ReadAllText(protectedFile) == "outside data" && File.GetAttributes(protectedFile).HasFlag(FileAttributes.ReadOnly), "Temporary cleanup deleted or modified outside data.");
                Assert(kind == "ancestor" ? Directory.Exists(Path.Combine(outside, "nested")) : !Directory.Exists(staging), "Temporary cleanup failed to preserve/remove the correct directory.");
            }
            finally
            {
                if (Directory.Exists(link)) Directory.Delete(link, recursive: false);
                if (File.Exists(protectedFile)) File.SetAttributes(protectedFile, File.GetAttributes(protectedFile) & ~FileAttributes.ReadOnly);
            }
        }
    }

    private static async Task CheckFolderStreamMoveSafety(string root)
    {
        foreach (bool nested in new[] { false, true })
        {
            var parent = Path.Combine(root, "folder-stream-move-" + nested);
            var source = Path.Combine(parent, "source"); var child = Path.Combine(source, "child");
            Directory.CreateDirectory(child);
            File.WriteAllText(Path.Combine(source, "file.txt"), "source file");
            var streamFolder = nested ? child : source;
            using (var stream = new FileStream(streamFolder + ":user-data", FileMode.Create, FileAccess.Write))
            using (var writer = new StreamWriter(stream)) writer.Write("folder data");
            var target = Path.Combine(parent, "target"); var destination = Path.Combine(target, "source");
            Directory.CreateDirectory(destination); File.WriteAllText(Path.Combine(destination, "keep.txt"), "keep");
            var service = new FileSystemService((_, _) => { });
            Assert(!await service.MoveItemAsync(source, target), "Merge move discarded a directory's named stream.");
            using (var stream = new FileStream(streamFolder + ":user-data", FileMode.Open, FileAccess.Read))
            using (var reader = new StreamReader(stream))
                Assert(reader.ReadToEnd() == "folder data" && File.ReadAllText(Path.Combine(source, "file.txt")) == "source file" && File.ReadAllText(Path.Combine(destination, "keep.txt")) == "keep", "Rejected merge changed source or destination data.");
            var newTarget = Path.Combine(parent, "new-target");
            Assert(await service.MoveItemAsync(source, newTarget), "Non-merge directory move was unnecessarily blocked.");
            var moved = Path.Combine(newTarget, "source");
            using (var stream = new FileStream((nested ? Path.Combine(moved, "child") : moved) + ":user-data", FileMode.Open, FileAccess.Read))
            using (var reader = new StreamReader(stream))
                Assert(reader.ReadToEnd() == "folder data" && !Directory.Exists(source), "Normal move lost directory stream data.");
        }
    }

    private static void CheckZipDestinationConflicts(string root)
    {
        var extract = typeof(FilesContextMenuWrapper).GetMethod("ExtractZipFile", BindingFlags.Static | BindingFlags.NonPublic)!;
        var pairs = new[] { ("same.txt", "SAME.txt"), ("same.txt", "sub/../same.txt"), ("entry", "entry/child.txt"), ("entry/", "entry") };
        for (int index = 0; index < pairs.Length; index++)
        {
            var parent = Path.Combine(root, "zip-conflicts-" + index); var target = Path.Combine(parent, "output");
            Directory.CreateDirectory(target); var keep = Path.Combine(target, "keep.txt"); File.WriteAllText(keep, "existing data");
            var zip = Path.Combine(parent, "test.zip");
            using (var archive = ZipFile.Open(zip, ZipArchiveMode.Create))
                foreach (var name in new[] { "keep.txt", pairs[index].Item1, pairs[index].Item2 })
                {
                    var entry = archive.CreateEntry(name);
                    if (!name.EndsWith('/')) { using var writer = new StreamWriter(entry.Open()); writer.Write("archive data: " + name); }
                }
            bool rejected = false;
            try { extract.Invoke(null, [zip, target]); }
            catch (TargetInvocationException ex) when (ex.InnerException is InvalidDataException) { rejected = true; }
            Assert(rejected && File.ReadAllText(keep) == "existing data", "ZIP destination collision overwrote data before rejection.");
            Assert(Directory.EnumerateFileSystemEntries(target).SequenceEqual(new[] { keep }), "Rejected ZIP left partial output.");
        }
        var linkParent = Path.Combine(root, "zip-preflight-link"); var output = Path.Combine(linkParent, "output");
        var outside = Path.Combine(linkParent, "outside"); Directory.CreateDirectory(output); Directory.CreateDirectory(outside);
        var preserved = Path.Combine(output, "keep.txt"); File.WriteAllText(preserved, "existing");
        var external = Path.Combine(outside, "file.txt"); File.WriteAllText(external, "outside");
        var link = Path.Combine(output, "link"); CreateJunction(link, outside);
        try
        {
            var zip = Path.Combine(linkParent, "link.zip");
            using (var archive = ZipFile.Open(zip, ZipArchiveMode.Create))
                foreach (var name in new[] { "keep.txt", "link/file.txt" })
                { using var writer = new StreamWriter(archive.CreateEntry(name).Open()); writer.Write("archive data"); }
            bool rejected = false;
            try { extract.Invoke(null, [zip, output]); }
            catch (TargetInvocationException ex) when (ex.InnerException is InvalidDataException) { rejected = true; }
            Assert(rejected && File.ReadAllText(preserved) == "existing" && File.ReadAllText(external) == "outside", "ZIP followed a link or overwrote earlier entries before detecting it.");
        }
        finally { Directory.Delete(link, recursive: false); }
    }

    private static void CheckContextDeleteTargetSafety(string root)
    {
        var parent = Path.Combine(root, "context-delete-safety"); Directory.CreateDirectory(parent);
        var path = Path.Combine(parent, "original.txt"); var other = Path.Combine(parent, "unrelated.txt");
        File.WriteAllText(path, "original"); File.WriteAllText(other, "unrelated");
        var original = new FileSystemItem { FullPath = path, Name = "original.txt" };
        var unrelated = new FileSystemItem { FullPath = other, Name = "unrelated.txt" };
        var capture = typeof(FilesContextMenuWrapper).GetMethod("CaptureContextDeleteTargets", BindingFlags.Static | BindingFlags.NonPublic)!;
        var targets = (Array)capture.Invoke(null, [new[] { path }, new[] { original, unrelated }])!;
        var snapshot = targets.GetValue(0)!; var snapshotType = snapshot.GetType();
        original.FullPath = other;
        Assert((string)snapshotType.GetProperty("FullPath")!.GetValue(snapshot)! == path, "Context-menu delete followed a mutable item.");
        File.Move(path, path + ".old"); File.WriteAllText(path, "replacement");
        Assert(!(bool)snapshotType.GetProperty("IsOriginalItem", BindingFlags.NonPublic | BindingFlags.Instance)!.GetValue(snapshot)!, "Context-menu delete accepted a replacement created after opening the menu.");
        var emptyTargets = (Array)capture.Invoke(null, [new[] { path }, new[] { unrelated }])!;
        var vm = new ExplorerViewModel(new FileSystemService((_, _) => { })) { CurrentPath = parent, IsHomePage = false, SelectedItem = unrelated };
        try
        {
            var operation = vm.DeleteItemsCommand.ExecuteAsync(emptyTargets);
            Assert(operation.IsCompletedSuccessfully && emptyTargets.Length == 0 && File.ReadAllText(other) == "unrelated", "Missing context-menu target fell back to current selection or opened a deletion dialog.");
        }
        finally { typeof(ExplorerViewModel).GetMethod("CleanupTabResources", BindingFlags.NonPublic | BindingFlags.Instance)!.Invoke(vm, null); }
    }
}

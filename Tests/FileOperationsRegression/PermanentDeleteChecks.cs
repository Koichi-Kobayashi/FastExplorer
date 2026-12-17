using System.Diagnostics;
using System.IO;
using System.Security.AccessControl;
using System.Security.Principal;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;

internal static partial class Program
{
    private static void CheckPermanentDelete(string root)
    {
        var service = new FileSystemService { RecycleItemOverride = (_, _) => throw new InvalidOperationException() };
        var model = new ExplorerViewModel(service);
        var history = new UndoRedoService();
        var recycleBin = new RecycleBinService();
        try
        {
            var folder = Directory.CreateDirectory(Path.Combine(root, "対象フォルダー")).FullName;
            string nested = Directory.CreateDirectory(Path.Combine(folder, new string('あ', 180), new string('い', 80))).FullName;
            File.WriteAllText(Path.Combine(nested, "内部.txt"), "fixture");
            var outside = Directory.CreateDirectory(Path.Combine(root, "link-target")).FullName;
            var retained = Path.Combine(outside, "retain.txt");
            File.WriteAllText(retained, "retain");
            CreateJunction(Path.Combine(folder, "junction"), outside);
            var directJunction = Path.Combine(root, "selected-junction");
            CreateJunction(directJunction, outside);
            var selected = new List<FileSystemItem> { Row(folder, true), Row(directJunction, true) };
            var symlink = Path.Combine(root, "file-symlink");
            try
            {
                File.CreateSymbolicLink(symlink, retained);
                selected.Add(Row(symlink));
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                Console.WriteLine($"SKIP symbolic link creation: {ex.Message}");
            }

            var readOnly = Path.Combine(root, "隠し読み取り専用.txt");
            File.WriteAllText(readOnly, "fixture");
            File.SetAttributes(readOnly, FileAttributes.Hidden | FileAttributes.ReadOnly);
            var locked = Path.Combine(root, "locked.txt");
            using var lockedStream = new FileStream(locked, FileMode.CreateNew, FileAccess.Write, FileShare.Read);
            var replaced = Path.Combine(root, "replaced.txt");
            var moved = Path.Combine(root, "moved.txt");
            File.WriteAllText(replaced, "original");
            selected.AddRange([Row(readOnly), Row(locked), Row(replaced)]);
            var captured = DeleteTarget.CaptureSelections(DeleteTarget.Snapshot(selected), permanently: true);
            File.Move(replaced, moved);
            File.WriteAllText(replaced, "replacement");
            var failed = model.DeleteTargets(captured, recycleBin, history, permanently: true);
            Assert(failed.Select(item => item.FullPath).SequenceEqual([locked, replaced]), "Only locked or replaced items fail.");
            Assert(selected.Take(selected.Count - 2).All(item => FileSystemService.IsPathAbsent(item.FullPath)),
                "Selected links, hidden read-only file and long recursive folder are removed.");
            Assert(File.ReadAllText(retained) == "retain" && File.ReadAllText(replaced) == "replacement" &&
                File.ReadAllText(moved) == "original", "Link targets and path replacements are untouched.");
            Assert(!history.CanUndo, "Permanent deletion creates no undo history.");
            Assert(recycleBin.GetMissingRecycleBinItems(selected.Take(selected.Count - 2)).Count == selected.Count - 2,
                "Permanently deleted fixtures are absent from the Windows Recycle Bin.");

            var deniedParent = Directory.CreateDirectory(Path.Combine(root, "denied-parent"));
            var denied = new FileInfo(Path.Combine(deniedParent.FullName, "denied.txt"));
            File.WriteAllText(denied.FullName, "fixture");
            var allowed = Path.Combine(deniedParent.FullName, "allowed.txt");
            File.WriteAllText(allowed, "fixture");
            using var user = WindowsIdentity.GetCurrent();
            var restrictedParentAcl = deniedParent.GetAccessControl();
            var restrictedFileAcl = denied.GetAccessControl();
            var denyParent = new FileSystemAccessRule(user.User!, FileSystemRights.DeleteSubdirectoriesAndFiles, AccessControlType.Deny);
            var denyFile = new FileSystemAccessRule(user.User!, FileSystemRights.Delete, AccessControlType.Deny);
            restrictedParentAcl.AddAccessRule(denyParent);
            restrictedFileAcl.AddAccessRule(denyFile);
            try
            {
                deniedParent.SetAccessControl(restrictedParentAcl);
                denied.SetAccessControl(restrictedFileAcl);
                var deniedTargets = DeleteTarget.CaptureSelections(DeleteTarget.Snapshot([Row(deniedParent.FullName, true)]),
                    permanently: true);
                var failures = model.DeleteTargets(deniedTargets, null, null, permanently: true);
                Assert(failures.Count == 1 && File.Exists(denied.FullName) && !File.Exists(allowed),
                    "Access denied preserves that entry and other children can still be deleted.");
            }
            finally
            {
                if (File.Exists(denied.FullName))
                {
                    restrictedFileAcl.RemoveAccessRuleSpecific(denyFile);
                    denied.SetAccessControl(restrictedFileAcl);
                }
                restrictedParentAcl.RemoveAccessRuleSpecific(denyParent);
                deniedParent.SetAccessControl(restrictedParentAcl);
            }

            const int count = 10001;
            foreach (bool recursive in new[] { false, true })
            {
                var bulk = Directory.CreateDirectory(Path.Combine(root, recursive ? "bulk-tree" : "bulk-selection")).FullName;
                var rows = new List<FileSystemItem>(count);
                for (int i = 0; i < count; i++)
                {
                    var path = Path.Combine(bulk, $"{i:D5}.txt");
                    File.WriteAllText(path, "fixture");
                    rows.Add(Row(path));
                }
                var timer = Stopwatch.StartNew();
                var targets = DeleteTarget.CaptureSelections(DeleteTarget.Snapshot(recursive ? [Row(bulk, true)] : rows),
                    permanently: true);
                var capture = timer.ElapsedMilliseconds;
                failed = model.DeleteTargets(targets, null, null, permanently: true);
                Console.WriteLine($"files={count} recursive={recursive} captureMs={capture} deleteMs={timer.ElapsedMilliseconds - capture}");
                Assert(failed.Count == 0 && (recursive ? !Directory.Exists(bulk) : !Directory.EnumerateFileSystemEntries(bulk).Any()),
                    "All bulk items are permanently deleted.");
            }
        }
        finally { model.CleanupTabResources(); }

        static FileSystemItem Row(string path, bool folder = false) =>
            new() { Name = Path.GetFileName(path), FullPath = path, IsDirectory = folder };
    }
}

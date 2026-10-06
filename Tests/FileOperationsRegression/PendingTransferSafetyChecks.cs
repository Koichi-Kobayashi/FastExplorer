using System.IO;
using FastExplorer.Services;

internal static partial class Program
{
    private sealed class PendingTransferService(Action<string, string> onConfirm) : FileSystemService((_, _) => { })
    {
        protected override Task<string> ConfirmOverwriteAsync(string source, string destination)
        {
            onConfirm(source, destination);
            return Task.FromResult("YesToAll");
        }
    }

    private static async Task CheckEditingDuringOverwrite(string root)
    {
        foreach (bool move in new[] { false, true })
        foreach (bool editSource in new[] { false, true })
        foreach (bool stream in new[] { false, true })
        {
            var parent = Path.Combine(root, $"pending-edit-{move}-{editSource}-{stream}");
            var target = Path.Combine(parent, "target"); Directory.CreateDirectory(target);
            var source = Path.Combine(parent, "file.txt"); var destination = Path.Combine(target, "file.txt");
            File.WriteAllText(source, "source data"); File.WriteAllText(destination, "important destination");
            var path = editSource ? source : destination;
            if (stream) File.WriteAllText(path + ":user-data", "original stream");
            var timestamp = File.GetLastWriteTimeUtc(path);
            var service = new PendingTransferService((_, _) =>
            {
                File.WriteAllText(path + (stream ? ":user-data" : ""), "newly saved data");
                File.SetLastWriteTimeUtc(path, timestamp); // 更新日時だけでは検出できない変更。
            });
            Assert(!(move ? await service.MoveItemAsync(source, target) : await service.CopyItemAsync(source, target)), "Overwrite used approval given before an in-place edit.");
            Assert(File.ReadAllText(source) == (editSource && !stream ? "newly saved data" : "source data"), "Pending overwrite removed or changed source data.");
            Assert(File.ReadAllText(destination) == (!editSource && !stream ? "newly saved data" : "important destination"), "Pending overwrite erased edited destination data.");
            if (stream) Assert(File.ReadAllText(path + ":user-data") == "newly saved data", "Pending overwrite erased edited stream data.");
        }
    }

    private static async Task CheckLateMergeLinks(string root)
    {
        foreach (bool move in new[] { false, true })
        foreach (bool sourceLink in new[] { false, true })
        {
            var parent = Path.Combine(root, $"late-merge-link-{move}-{sourceLink}");
            var source = Path.Combine(parent, "source"); var target = Path.Combine(parent, "target");
            var destination = Path.Combine(target, "source"); var outside = Path.Combine(parent, "outside");
            Directory.CreateDirectory(Path.Combine(source, "child")); Directory.CreateDirectory(Path.Combine(destination, "child")); Directory.CreateDirectory(outside);
            File.WriteAllText(Path.Combine(source, "gate.txt"), "source gate"); File.WriteAllText(Path.Combine(destination, "gate.txt"), "destination gate");
            File.WriteAllText(Path.Combine(source, "child", "data.txt"), "source child"); File.WriteAllText(Path.Combine(destination, "child", "data.txt"), "destination child");
            var external = Path.Combine(outside, "data.txt"); File.WriteAllText(external, "important external data");
            var link = Path.Combine(sourceLink ? source : destination, "child");
            var service = new PendingTransferService((_, _) =>
            {
                Directory.Move(link, Path.Combine(parent, "original-child"));
                CreateJunction(link, outside);
            });
            try
            {
                Assert(!(move ? await service.MoveItemAsync(source, target) : await service.CopyItemAsync(source, target)), "Merge followed a link created while awaiting confirmation.");
                Assert(File.Exists(external) && File.ReadAllText(external) == "important external data", "Pending merge deleted or overwrote data outside the selected folder.");
                Assert(File.ReadAllText(Path.Combine(parent, "original-child", "data.txt")) == (sourceLink ? "source child" : "destination child"), "Pending merge damaged displaced original child.");
            }
            finally { if (Directory.Exists(link)) Directory.Delete(link, false); }
        }
    }

    private static async Task CheckLateFolderStreams(string root)
    {
        foreach (bool nested in new[] { false, true })
        {
            var parent = Path.Combine(root, "late-folder-stream-" + nested);
            var source = Path.Combine(parent, "source"); var target = Path.Combine(parent, "target");
            var destination = Path.Combine(target, "source"); Directory.CreateDirectory(source); Directory.CreateDirectory(destination);
            if (nested) Directory.CreateDirectory(Path.Combine(source, "child"));
            File.WriteAllText(Path.Combine(source, "gate.txt"), "source gate"); File.WriteAllText(Path.Combine(destination, "gate.txt"), "destination gate");
            var folder = nested ? Path.Combine(source, "child") : source;
            var service = new PendingTransferService((_, _) => File.WriteAllText(folder + ":new-data", "new important metadata"));
            Assert(!await service.MoveItemAsync(source, target), "Merge deleted folder streams added during confirmation.");
            Assert(Directory.Exists(folder) && File.ReadAllText(folder + ":new-data") == "new important metadata", "Merge lost newly created folder stream data.");
        }
    }
}

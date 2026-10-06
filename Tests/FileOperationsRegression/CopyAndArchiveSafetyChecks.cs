using System.IO;
using System.IO.Compression;
using System.Reflection;
using FastExplorer.Models;
using FastExplorer.Services;

internal static partial class Program
{
    private static void CheckLateZipCorruption(string root)
    {
        var parent = Path.Combine(root, "late-zip-corruption"); Directory.CreateDirectory(parent);
        foreach (bool corruptData in new[] { false, true })
        {
            var zip = Path.Combine(parent, corruptData + ".zip");
            using (var archive = ZipFile.Open(zip, ZipArchiveMode.Create))
            {
                foreach (var name in new[] { "first.txt", "nested/second.txt" })
                {
                    using var writer = new StreamWriter(archive.CreateEntry(name, CompressionLevel.NoCompression).Open());
                    writer.Write("replacement contents");
                }
                archive.CreateEntry("empty/");
            }
            var bytes = File.ReadAllBytes(zip);
            var central = Enumerable.Range(0, bytes.Length - 3).Where(i => BitConverter.ToUInt32(bytes, i) == 0x02014b50).ToArray();
            if (corruptData)
            {
                var local = (int)BitConverter.ToUInt32(bytes, central[1] + 42);
                bytes[local + 30 + BitConverter.ToUInt16(bytes, local + 26) + BitConverter.ToUInt16(bytes, local + 28)] ^= 1;
            }
            else bytes[central[1] + 16] ^= 1;
            var broken = zip + ".broken"; File.WriteAllBytes(broken, bytes);
            var output = Path.Combine(parent, "output-" + corruptData); Directory.CreateDirectory(output);
            var first = Path.Combine(output, "first.txt"); File.WriteAllText(first, "important original");
            var timestamp = File.GetLastWriteTimeUtc(first);
            bool rejected = false;
            try { Extract(broken, output); } catch (InvalidDataException) { rejected = true; }
            Assert(rejected, "Late ZIP corruption was accepted.");
            Assert(File.ReadAllText(first) == "important original" && File.GetLastWriteTimeUtc(first) == timestamp, "Late ZIP corruption overwrote earlier existing contents.");
            Assert(Directory.GetFileSystemEntries(output).Length == 1, "Failed archive published entries or left staging data.");
            Extract(zip, output);
            Assert(File.ReadAllText(first) == "replacement contents" && File.Exists(Path.Combine(output, "nested", "second.txt")) && Directory.Exists(Path.Combine(output, "empty")), "Validated archive failed to publish all entries.");
        }
    }

    private static async Task CheckDirectoryStreamCopy(string root)
    {
        var parent = Path.Combine(root, "directory-stream-copy");
        var source = Path.Combine(parent, "source"); var nested = Path.Combine(source, "nested");
        var targetParent = Path.Combine(parent, "target"); Directory.CreateDirectory(nested); Directory.CreateDirectory(targetParent);
        File.WriteAllText(Path.Combine(nested, "file.txt"), "main data");
        File.WriteAllText(source + ":metadata", "root metadata"); File.WriteAllText(nested + ":metadata", "nested metadata");
        var service = new TransferService((_, _) => { });
        var destination = Path.Combine(targetParent, "source");
        using (var locked = new FileStream(nested + ":metadata", FileMode.Open, FileAccess.ReadWrite, FileShare.None))
        {
            Assert(!await service.CopyItemAsync(source, targetParent), "Copy ignored locked folder stream.");
            Assert(!Directory.Exists(destination) && !Directory.EnumerateFileSystemEntries(targetParent).Any(), "Failed folder stream copy published partial data.");
        }
        File.SetAttributes(source, File.GetAttributes(source) | FileAttributes.ReadOnly | FileAttributes.Hidden);
        File.SetAttributes(nested, File.GetAttributes(nested) | FileAttributes.ReadOnly);
        Assert(await service.CopyItemAsync(source, targetParent), "Folder stream copy failed.");
        var operation = new CopyOperation(source, destination, true);
        for (int cycle = 0; cycle < 2; cycle++)
        {
            Assert(File.ReadAllText(destination + ":metadata") == "root metadata" && File.ReadAllText(Path.Combine(destination, "nested") + ":metadata") == "nested metadata", "Copy/Redo lost folder streams.");
            Assert(File.GetAttributes(destination).HasFlag(FileAttributes.ReadOnly) && File.GetAttributes(destination).HasFlag(FileAttributes.Hidden), "Folder stream copy lost attributes.");
            Assert(operation.Undo() && !Directory.Exists(destination), "Folder stream Undo failed.");
            Assert(operation.Redo(), "Folder stream Redo failed.");
        }
        Assert(File.ReadAllText(source + ":metadata") == "root metadata" && File.ReadAllText(nested + ":metadata") == "nested metadata", "Copy history changed original folder streams.");
        Assert(operation.Undo(), "Final folder stream Undo failed.");
        File.SetAttributes(source, FileAttributes.Directory); File.SetAttributes(nested, FileAttributes.Directory);
    }

    private static void CheckCopyDeletionLeases(string root)
    {
        var folder = Path.Combine(root, "copy-delete-leases"); Directory.CreateDirectory(folder);
        var path = Path.Combine(folder, "copy.txt"); File.WriteAllText(path, "copied data");
        File.WriteAllText(path + ":extra", "stream data");
        var type = typeof(FileSystemService).Assembly.GetType("FastExplorer.Services.CopyDeletionLease")!;
        IDisposable Open(string target) => (IDisposable)Activator.CreateInstance(type, BindingFlags.NonPublic | BindingFlags.Instance, null, [target], null)!;
        bool Rejected(Action action)
        {
            try { action(); return false; } catch (IOException) { return true; }
        }
        using (var lease = Open(path))
        {
            Assert(Rejected(() => File.WriteAllText(path, "changed")), "Undo lease allowed main contents to change after validation.");
            Assert(Rejected(() => File.Move(path, path + ".moved")), "Undo lease allowed a validated file to be replaced.");
            Assert(Rejected(() => File.WriteAllText(path + ":extra", "changed")), "Undo lease allowed a named stream to change after validation.");
            type.GetMethod("Delete", BindingFlags.NonPublic | BindingFlags.Instance)!.Invoke(lease, null);
        }
        Assert(!File.Exists(path), "Handle-based deletion failed.");
        File.WriteAllText(path, "new unrelated data");
        Assert(File.ReadAllText(path) == "new unrelated data", "Closed lease affected a replacement file.");

        File.SetAttributes(folder, File.GetAttributes(folder) | FileAttributes.ReadOnly);
        using (var lease = Open(folder))
        {
            bool failed = false;
            try { type.GetMethod("Delete", BindingFlags.NonPublic | BindingFlags.Instance)!.Invoke(lease, null); }
            catch (TargetInvocationException) { failed = true; }
            Assert(failed && File.GetAttributes(folder).HasFlag(FileAttributes.ReadOnly) && File.Exists(path), "Failed directory deletion did not preserve data and read-only attribute.");
        }
        File.SetAttributes(folder, FileAttributes.Directory);

        var source = Path.Combine(root, "undo-preflight-source"); var destination = source + "-copy";
        Directory.CreateDirectory(source); Directory.CreateDirectory(destination);
        foreach (var name in new[] { "a.txt", "b.txt" })
        {
            File.WriteAllText(Path.Combine(source, name), name);
            File.Copy(Path.Combine(source, name), Path.Combine(destination, name));
        }
        var history = new CopyOperation(source, destination, true);
        using (var locked = new FileStream(Path.Combine(destination, "b.txt"), FileMode.Open, FileAccess.Read, FileShare.Read))
        {
            Assert(!history.Undo(), "Undo ignored a delete lock.");
            Assert(File.ReadAllText(Path.Combine(destination, "a.txt")) == "a.txt" && File.ReadAllText(Path.Combine(destination, "b.txt")) == "b.txt", "Undo started deleting before obtaining all file leases.");
        }
        Assert(history.Undo() && !Directory.Exists(destination), "Undo failed to retry after releasing a lock.");
    }
}

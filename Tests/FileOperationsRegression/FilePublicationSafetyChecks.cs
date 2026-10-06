using System.IO;
using System.IO.Compression;
using System.Reflection;
using FastExplorer.Services;

internal static partial class Program
{
    private static void CheckConcurrentFilePublication(string root)
    {
        var type = typeof(FileSystemService).Assembly.GetType("FastExplorer.Services.FilePublication")!;
        foreach (var change in new[] { "edit", "stream", "replace", "create", "unchanged", "new" })
        {
            var parent = Path.Combine(root, "file-publication-" + change); Directory.CreateDirectory(parent);
            var target = Path.Combine(parent, "target.txt"); var staging = Path.Combine(parent, "staging.txt");
            if (change is not "create" and not "new") File.WriteAllText(target, "original");
            if (change == "stream") File.WriteAllText(target + ":extra", "original stream");
            var timestamp = File.Exists(target) ? File.GetLastWriteTimeUtc(target) : DateTime.MinValue;
            var publication = Activator.CreateInstance(type, BindingFlags.Instance | BindingFlags.NonPublic, null, [target, true], null)!;
            File.WriteAllText(staging, "prepared copy");
            switch (change)
            {
                case "edit": File.WriteAllText(target, "saved concurrently"); File.SetLastWriteTimeUtc(target, timestamp); break;
                case "stream": File.WriteAllText(target + ":extra", "saved stream"); File.SetLastWriteTimeUtc(target, timestamp); break;
                case "replace": File.Move(target, target + ".old"); File.WriteAllText(target, "original"); File.SetLastWriteTimeUtc(target, timestamp); break;
                case "create": File.WriteAllText(target, "created concurrently"); break;
            }
            bool rejected = false;
            try { type.GetMethod("Publish", BindingFlags.Instance | BindingFlags.NonPublic)!.Invoke(publication, [staging]); }
            catch (TargetInvocationException ex) when (ex.InnerException is IOException) { rejected = true; }
            Assert(rejected == (change is not "unchanged" and not "new"), "Publication did not respect the initial destination: " + change);
            Assert(File.Exists(staging) == rejected, "Rejected publication discarded staged source contents.");
            var expected = change switch { "edit" => "saved concurrently", "create" => "created concurrently", "unchanged" or "new" => "prepared copy", _ => "original" };
            Assert(File.ReadAllText(target) == expected, "Publication overwrote concurrent data: " + change);
            if (change == "stream") Assert(File.ReadAllText(target + ":extra") == "saved stream", "Publication erased a saved named stream.");
        }
    }

    private static void CheckSavingDuringZipExtraction(string root)
    {
        var method = typeof(FileSystemService).Assembly.GetType("FastExplorer.ShellContextMenu.FilesContextMenuWrapper")!
            .GetMethod("ExtractZipArchive", BindingFlags.Static | BindingFlags.NonPublic)!;
        foreach (bool existing in new[] { false, true })
        {
            var output = Path.Combine(root, "zip-concurrent-save-" + existing); Directory.CreateDirectory(output);
            var first = Path.Combine(output, "first.txt"); var second = Path.Combine(output, "second.txt");
            File.WriteAllText(first, "important original"); if (existing) File.WriteAllText(second, "second original");
            using var memory = new MemoryStream();
            using (var zip = new ZipArchive(memory, ZipArchiveMode.Create, leaveOpen: true))
            {
                using (var writer = new StreamWriter(zip.CreateEntry("first.txt").Open())) writer.Write("archive first");
                using var entry = zip.CreateEntry("second.txt", CompressionLevel.NoCompression).Open();
                entry.Write(new byte[1024 * 1024]);
            }
            memory.Position = 0;
            bool saved = false;
            using var input = new ObservedReadStream(memory, () =>
            {
                if (saved || !Directory.EnumerateDirectories(output, ".fastexplorer-extract-*").Any()) return;
                saved = true;
                File.WriteAllText(second, "saved during extraction");
            });
            using var archive = SharpCompress.Archives.Zip.ZipArchive.OpenArchive(input);
            bool rejected = false;
            try { method.Invoke(null, [archive, output]); }
            catch (TargetInvocationException ex) when (ex.InnerException is IOException) { rejected = true; }
            Assert(saved, "Test did not inject a save during ZIP decompression.");
            Assert(rejected && File.ReadAllText(first) == "important original" && File.ReadAllText(second) == "saved during extraction", "ZIP publication erased a concurrent save or partially overwrote earlier entries.");
            Assert(Directory.EnumerateFileSystemEntries(output).Count() == 2, "Rejected ZIP left staging data.");
        }
    }

    // アーカイブを実際に読むタイミングで保存を発生させ、時間待ちに依存せず競合を再現する。
    private sealed class ObservedReadStream(Stream inner, Action reading) : Stream
    {
        public override bool CanRead => true;
        public override bool CanSeek => inner.CanSeek;
        public override bool CanWrite => false;
        public override long Length => inner.Length;
        public override long Position { get => inner.Position; set => inner.Position = value; }
        public override int Read(byte[] buffer, int offset, int count) { reading(); return inner.Read(buffer, offset, count); }
        public override int Read(Span<byte> buffer) { reading(); return inner.Read(buffer); }
        public override long Seek(long offset, SeekOrigin origin) => inner.Seek(offset, origin);
        public override void Flush() { }
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }
}

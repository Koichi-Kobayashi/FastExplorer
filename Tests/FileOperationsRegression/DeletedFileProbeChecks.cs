using System.IO;
using System.IO.Compression;
using System.Reflection;
using System.Runtime.ExceptionServices;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;

internal static partial class Program
{
    private static void CheckNewZipDestinationProbe(string root)
    {
        var downloads = Path.Combine(root, "zip-downloads");
        Directory.CreateDirectory(downloads);
        var zip = Path.Combine(downloads, "archive.zip");
        var entries = new[] { "bundle.msixupload", "nested/file.txt" };
        using (var archive = ZipFile.Open(zip, ZipArchiveMode.Create))
        {
            foreach (var name in entries)
            {
                using var writer = new StreamWriter(archive.CreateEntry(name).Open());
                writer.Write(name);
            }
        }

        var extract = typeof(FastExplorer.ShellContextMenu.FilesContextMenuWrapper)
            .GetMethod("ExtractZipFileWithConfirmation", BindingFlags.Static | BindingFlags.NonPublic)!;
        int prompts = 0;
        Func<string[], bool> confirm = _ => { prompts++; return false; };
        int missingExceptions = 0;
        void Observe(object? sender, FirstChanceExceptionEventArgs args)
        {
            if (args.Exception is FileNotFoundException or DirectoryNotFoundException &&
                args.Exception.Message.Contains(downloads, StringComparison.OrdinalIgnoreCase))
                missingExceptions++;
        }

        AppDomain.CurrentDomain.FirstChanceException += Observe;
        try
        {
            Assert((bool)extract.Invoke(null, [zip, downloads, confirm])!, "Extract Here must succeed for new destinations.");
        }
        finally { AppDomain.CurrentDomain.FirstChanceException -= Observe; }

        Assert(prompts == 0, "New ZIP destinations must not prompt for overwrite.");
        Assert(missingExceptions == 0, "Missing ZIP destinations must not throw during preflight.");
        foreach (var name in entries)
            Assert(File.ReadAllText(Path.Combine(downloads, name)) == name, "Extract Here must write each ZIP entry.");
    }

    private static void CheckDeletedFileProbes(string root)
    {
        string folder = Path.Combine(root, "seven-deleted-csv"); Directory.CreateDirectory(folder);
        var files = Enumerable.Range(0, 7).Select(i => Path.Combine(folder, $"listing-fixture-{i} ({i + 1}).csv")).ToArray();
        foreach (string file in files) File.WriteAllText(file, "id,value\n1,fixture\n");
        var service = new FileSystemService((_, _) => { });
        typeof(FileSystemService).GetProperty("RecycleItemOverride", BindingFlags.Instance | BindingFlags.NonPublic)!
            .SetValue(service, (Action<string, bool>)((path, _) => File.Move(path, path + ".saved")));
        var read = typeof(ExplorerViewModel).GetMethod("ReadOperationEntry", BindingFlags.Static | BindingFlags.NonPublic)!;
        int missingExceptions = 0;
        var stacks = new List<string>();
        EventHandler<FirstChanceExceptionEventArgs> observe = (_, args) =>
        {
            if (args.Exception is FileNotFoundException or DirectoryNotFoundException && args.Exception.Message.Contains(folder, StringComparison.OrdinalIgnoreCase))
            {
                missingExceptions++;
                if (stacks.Count < 2) stacks.Add(args.Exception.ToString());
            }
        };
        AppDomain.CurrentDomain.FirstChanceException += observe;
        try
        {
            foreach (string file in files)
            {
                Assert(service.DeleteToRecycleBin(file), "Deletion of an isolated CSV fixture failed.");
                Assert(read.Invoke(null, [file]) == null, "Deleted CSV must disappear from the operation refresh snapshot.");
                Assert(File.ReadAllText(file + ".saved") == "id,value\n1,fixture\n", "Deletion probe changed fixture data.");
            }
            Assert(read.Invoke(null, [Path.Combine(folder, "missing-parent", "missing.csv")]) == null,
                "Missing parent must also be treated as absent.");
            Assert(read.Invoke(null, [files[0] + ".saved"]) != null, "An existing CSV must remain visible.");
        }
        finally { AppDomain.CurrentDomain.FirstChanceException -= observe; }
        Console.WriteLine($"Missing-path first-chance exceptions for seven deleted CSVs: {missingExceptions}");
        foreach (var stack in stacks) Console.WriteLine(stack);
        Assert(missingExceptions == 0, "Routine deleted-file probes must not throw missing-file exceptions.");
    }

    private static void CheckNewCopyDestinationProbe(string root)
    {
        var downloads = Path.Combine(root, "Downloads");
        Directory.CreateDirectory(downloads);
        var source = Path.Combine(downloads, "copy-fixture.exe");
        var destination = Path.Combine(root, Path.GetFileName(source));
        File.WriteAllText(source, "copy destination probe");
        var exceptions = new List<string>();
        void Observe(object? sender, FirstChanceExceptionEventArgs args)
        {
            if (args.Exception is FileNotFoundException missing &&
                string.Equals(missing.FileName, destination, StringComparison.OrdinalIgnoreCase))
                exceptions.Add(missing.ToString());
        }
        var service = new FileSystemService((_, _) => { });
        AppDomain.CurrentDomain.FirstChanceException += Observe;
        try
        {
            Assert(service.CopyItemAsync(source, root).GetAwaiter().GetResult(), "Copy to a new destination completes.");
            Assert(File.ReadAllText(destination) == File.ReadAllText(source), "The new file matches the source.");
        }
        finally { AppDomain.CurrentDomain.FirstChanceException -= Observe; }
        Console.WriteLine($"Missing-path first-chance exceptions for new copy destination: {exceptions.Count}");
        if (exceptions.Count > 0) Console.WriteLine(exceptions[0]);
        Assert(exceptions.Count == 0, "The expected absence of the destination must not throw during copy.");
    }
}

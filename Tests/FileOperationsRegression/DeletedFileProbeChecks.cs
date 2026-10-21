using System.IO;
using System.Reflection;
using System.Runtime.ExceptionServices;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;

internal static partial class Program
{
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
}

using System.IO;
using System.Reflection;
using FastExplorer.Services;

internal static partial class Program
{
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

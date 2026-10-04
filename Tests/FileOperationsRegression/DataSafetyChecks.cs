using System.IO;
using System.Reflection;
using FastExplorer.Services;

internal static partial class Program
{
    private sealed class ConcurrentDecisionService() : FileSystemService((_, _) => { })
    {
        public readonly TaskCompletionSource<string> FirstA = new();
        public readonly TaskCompletionSource<string> FirstB = new();
        public int CountB;
        protected override Task<string> ConfirmOverwriteAsync(string source, string destination)
        {
            if (source.Contains("source-A")) return FirstA.Task;
            return ++CountB == 1 ? FirstB.Task : Task.FromResult("No");
        }
    }

    private static async Task CheckConcurrentOverwriteDecisions(string root)
    {
        foreach (bool move in new[] { false, true })
        {
            var parent = Path.Combine(root, "concurrent-decisions-" + move);
            var target = Path.Combine(parent, "target");
            foreach (var name in new[] { "source-A", "source-B" })
            {
                Directory.CreateDirectory(Path.Combine(parent, name));
                Directory.CreateDirectory(Path.Combine(target, name));
                foreach (var file in new[] { "first.txt", "second.txt" })
                {
                    File.WriteAllText(Path.Combine(parent, name, file), "new");
                    File.WriteAllText(Path.Combine(target, name, file), "keep");
                }
            }
            var service = new ConcurrentDecisionService();
            Task<bool> Start(string name) => move ? service.MoveItemAsync(Path.Combine(parent, name), target)
                : service.CopyItemAsync(Path.Combine(parent, name), target);
            var a = Start("source-A"); var b = Start("source-B");
            service.FirstA.SetResult("YesToAll");
            Assert(await a, "First concurrent transfer failed.");
            service.FirstB.SetResult("Yes");
            Assert(await b && service.CountB == 2, "An unrelated transfer inherited YesToAll.");
            Assert(File.ReadAllText(Path.Combine(target, "source-B", "second.txt")) == "keep", "Concurrent transfer overwrote an unapproved file.");
        }
    }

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

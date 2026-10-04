using System.IO;
using System.Reflection;
using FastExplorer.Services;

internal static partial class Program
{
    private static void CreateJunction(string path, string target)
    {
        var script = "New-Item -ItemType Junction -Path '" + path.Replace("'", "''") + "' -Target '" + target.Replace("'", "''") + "' -ErrorAction Stop | Out-Null";
        var info = new System.Diagnostics.ProcessStartInfo("powershell.exe") { UseShellExecute = false, CreateNoWindow = true };
        info.ArgumentList.Add("-NoProfile"); info.ArgumentList.Add("-NonInteractive"); info.ArgumentList.Add("-EncodedCommand");
        info.ArgumentList.Add(Convert.ToBase64String(System.Text.Encoding.Unicode.GetBytes(script)));
        using var process = System.Diagnostics.Process.Start(info)!;
        process.WaitForExit();
        Assert(process.ExitCode == 0 && (File.GetAttributes(path) & FileAttributes.ReparsePoint) != 0, "Could not create the test junction.");
    }

    private static async Task CheckMergeLinks(string root)
    {
        foreach (bool sourceLink in new[] { true, false })
        foreach (var mode in new[] { "copy", "move", "command" })
        {
            var parent = Path.Combine(root, "merge-links-" + sourceLink + "-" + mode);
            var source = Path.Combine(parent, "source"); var target = Path.Combine(parent, "target");
            var destination = Path.Combine(target, "source"); var outside = Path.Combine(parent, "outside");
            Directory.CreateDirectory(source); Directory.CreateDirectory(destination); Directory.CreateDirectory(outside);
            File.WriteAllText(Path.Combine(source, "first.txt"), "new"); File.WriteAllText(Path.Combine(destination, "first.txt"), "keep");
            File.WriteAllText(Path.Combine(outside, "secret.txt"), "outside data");
            var link = Path.Combine(sourceLink ? source : destination, "branch");
            Directory.CreateDirectory(Path.Combine(sourceLink ? destination : source, "branch"));
            File.WriteAllText(Path.Combine(sourceLink ? destination : source, "branch", "secret.txt"), "inside data");
            CreateJunction(link, outside);
            try
            {
                var service = new TransferService((_, _) => { });
                var commands = new CommandBarService(service);
                bool success = mode == "move" ? await service.MoveItemAsync(source, target)
                    : mode == "copy" ? await service.CopyItemAsync(source, target, overwrite: true)
                    : (await commands.ExecuteCommandAsync(commands.ParseInput("copy source target\\source", 0, parent, false))).Success;
                Assert(!success, "Transfer followed a junction: " + mode);
                Assert(File.ReadAllText(Path.Combine(outside, "secret.txt")) == "outside data", "Transfer lost or overwrote outside data.");
                Assert(File.ReadAllText(Path.Combine(source, "first.txt")) == "new" && File.ReadAllText(Path.Combine(destination, "first.txt")) == "keep", "Link rejection occurred after partial changes.");
            }
            finally { Directory.Delete(link); }
        }
    }

    private static async Task CheckUnapprovedPublishCollision(string root)
    {
        var parent = Path.Combine(root, "publish-collision");
        var source = Path.Combine(parent, "source", "large.bin");
        var target = Path.Combine(parent, "target");
        Directory.CreateDirectory(Path.GetDirectoryName(source)!); Directory.CreateDirectory(target);
        File.WriteAllBytes(source, new byte[64 * 1024 * 1024]);
        var destination = Path.Combine(target, "large.bin");
        using var watcher = new FileSystemWatcher(target, ".fastexplorer-*.tmp");
        Exception? watcherError = null;
        using var created = new ManualResetEventSlim();
        watcher.Created += (_, _) =>
        {
            try { using var file = new FileStream(destination, FileMode.CreateNew); using var writer = new StreamWriter(file); writer.Write("concurrent data"); }
            catch (Exception ex) { watcherError = ex; }
            finally { created.Set(); }
        };
        watcher.EnableRaisingEvents = true;
        var service = new TransferService((_, _) => { });
        var success = await Task.Run(() => service.CopyItemAsync(source, target));
        Assert(created.Wait(TimeSpan.FromSeconds(5)) && watcherError == null, "Failed to arrange a publish collision.");
        Assert(!success && File.ReadAllText(destination) == "concurrent data" && new FileInfo(source).Length == 64 * 1024 * 1024, "Copy overwrote a file created without approval during staging.");
    }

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

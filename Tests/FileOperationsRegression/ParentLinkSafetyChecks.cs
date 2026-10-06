using System.IO;
using System.Reflection;
using FastExplorer.Models;
using FastExplorer.Services;

internal static partial class Program
{
    private static async Task CheckParentLinkSafety(string root)
    {
        var failures = new List<string>();
        var copy = typeof(FileSystemService).Assembly.GetType("FastExplorer.Services.FileTransfer")!
            .GetMethod("CopyFile", BindingFlags.Static | BindingFlags.NonPublic)!;
        // 元のファイルを含むフォルダーが移動され、同じ識別情報の対象へリンクで到達するケース。
        foreach (bool directory in new[] { false, true })
        {
            var parent = Path.Combine(root, "undo-parent-link-" + directory);
            var original = Path.Combine(parent, "original"); Directory.CreateDirectory(original);
            var destination = Path.Combine(original, directory ? "copy" : "copy.txt");
            if (directory) Directory.CreateDirectory(destination);
            var data = directory ? Path.Combine(destination, "data.txt") : destination;
            File.WriteAllText(data, "preserve relocated data");
            var operation = new CopyOperation(Path.Combine(parent, "source"), destination, directory);
            var relocated = Path.Combine(parent, "relocated"); Directory.Move(original, relocated);
            CreateJunction(original, relocated);
            try
            {
                bool undone = operation.Undo();
                var relocatedData = directory ? Path.Combine(relocated, "copy", "data.txt") : Path.Combine(relocated, "copy.txt");
                if (undone || !File.Exists(relocatedData)) failures.Add("Copy Undo deleted relocated data through a parent junction: " + directory);
                else Assert(File.ReadAllText(relocatedData) == "preserve relocated data", "Rejected Undo modified relocated data.");
            }
            finally { Directory.Delete(original, recursive: false); }
            Directory.Move(relocated, original);
            if (File.Exists(data))
                Assert(operation.Undo() && !File.Exists(destination) && !Directory.Exists(destination), "Copy Undo could not retry after restoring the parent path.");
        }
        foreach (bool lateLink in new[] { false, true })
        {
            var parent = Path.Combine(root, "publication-parent-link-" + lateLink);
            var original = Path.Combine(parent, "original"); Directory.CreateDirectory(original);
            var target = Path.Combine(original, "data.txt"); File.WriteAllText(target, "important destination");
            var relocated = Path.Combine(parent, "relocated");
            var source = Path.Combine(parent, "source.txt"); File.WriteAllText(source, "incoming copy");
            var type = typeof(FileSystemService).Assembly.GetType("FastExplorer.Services.FilePublication")!;
            object? publication = lateLink ? Activator.CreateInstance(type, BindingFlags.Instance | BindingFlags.NonPublic,
                null, [target, true], null) : null;
            Directory.Move(original, relocated); CreateJunction(original, relocated);
            try
            {
                bool rejected = false;
                try
                {
                    if (lateLink) type.GetMethod("Publish", BindingFlags.Instance | BindingFlags.NonPublic)!.Invoke(publication, [source]);
                    else copy.Invoke(null, [source, target, true]);
                }
                catch (TargetInvocationException ex) when (ex.InnerException is IOException) { rejected = true; }
                if (!rejected || File.ReadAllText(Path.Combine(relocated, "data.txt")) != "important destination")
                    failures.Add("Publication overwrote relocated data through a parent junction: " + lateLink);
                else Assert(File.ReadAllText(source) == "incoming copy", "Rejected publication discarded source data.");
            }
            finally { Directory.Delete(original, recursive: false); }
            Directory.Move(relocated, original);
            if (File.Exists(source) && File.ReadAllText(target) == "important destination")
            {
                if (lateLink) type.GetMethod("Publish", BindingFlags.Instance | BindingFlags.NonPublic)!.Invoke(publication, [source]);
                else copy.Invoke(null, [source, target, true]);
                Assert(File.ReadAllText(target) == "incoming copy", "Publication could not retry after restoring the parent path.");
            }
        }
        var commandRoot = Path.Combine(root, "delete-argument-safety"); Directory.CreateDirectory(commandRoot);
        var commands = new CommandBarService(new FileSystemService((_, _) => { }));
        foreach (var command in new[] { "del", "rm", "delete", "remove" })
        {
            var victim = Path.Combine(commandRoot, "report"); File.WriteAllText(victim, "unrelated file");
            var intended = Path.Combine(commandRoot, "report final.txt"); File.WriteAllText(intended, "intended file");
            var result = await commands.ExecuteCommandAsync(commands.ParseInput(command + " report final.txt", 0, commandRoot, false));
            if (result.Success || !File.Exists(victim)) failures.Add("Deletion ignored extra arguments and deleted the wrong file: " + command);
            else Assert(File.ReadAllText(victim) == "unrelated file" && File.ReadAllText(intended) == "intended file", "Rejected delete modified data.");
            if (!result.Success && File.Exists(victim))
            {
                var quoted = await commands.ExecuteCommandAsync(commands.ParseInput(command + " \"report final.txt\"", 0, commandRoot, false));
                Assert(quoted.Success && !File.Exists(intended) && File.ReadAllText(victim) == "unrelated file", "Quoted deletion removed the wrong file: " + command);
            }
        }
        Assert(failures.Count == 0, string.Join(Environment.NewLine, failures));
    }
}

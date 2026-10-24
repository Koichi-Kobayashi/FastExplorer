using System.Diagnostics;
using System.IO;
using System.Reflection;
using FastExplorer.ShellContextMenu;

internal static class OpenWithCommandRegression
{
    internal static void Run(Action<bool, string> assert)
    {
        var type = typeof(FilesContextMenuWrapper).Assembly.GetType("FastExplorer.Services.OpenWithApplicationCommand")!;
        const BindingFlags hidden = BindingFlags.Static | BindingFlags.NonPublic;
        var create = type.GetMethod("Create", hidden)!;
        var executable = @"C:\Program Files\Registered Editor\editor.exe";
        var path = @"\\server\share\日本語 folder\100%L file.txt";
        ProcessStartInfo? Command(string command, string? resolved = null) =>
            (ProcessStartInfo?)create.Invoke(null, new object[] { executable, resolved ?? executable, command, path });
        var start = Command($"\"{executable}\" --reuse --file=\"%1\"")!;
        assert(start.FileName == executable && !start.UseShellExecute, "Registered executable must be launched explicitly, without default association lookup");
        assert(start.ArgumentList.SequenceEqual(new[] { "--reuse", "--file=" + path }), "Registered options and UNC/Japanese/space/percent paths must remain intact");
        foreach (var placeholder in new[] { "%1", "%L", "%l", "%*" })
            assert(Command($"\"{executable}\" \"{placeholder}\"")!.ArgumentList.Single() == path, "File placeholders must expand exactly once");
        assert(Command($"\"{executable}\" --new") == null, "A command without a file placeholder must retain its native activation");
        assert(Command($"\"{executable}\" \"%1\" %2") == null, "Unsupported Shell placeholders must retain native activation");
        assert(Command($"\"{executable}\" \"%1\" %H") == null, "Unknown Shell macros must not be passed as literal arguments");
        assert(Command($"\"{executable}\" \"%1\" %LibraryUnresolved%") == null, "Unresolved environment variables must not be mistaken for file placeholders");
        assert(Command($"\"{executable}\" \"%1\"", @"C:\Other\editor.exe") == null, "Equal executable names must never substitute another installation");
        assert(Command("editor.exe \"%1\"") == null, "Unresolved executable command lines must not be guessed");
        var resolve = type.GetMethod("Resolve", hidden)!;
        assert(resolve.Invoke(null, new object[] { "Package!App", path }) == null, "Packaged application IDs must retain their association handlers");
        var missing = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".exe");
        try { resolve.Invoke(null, new object[] { missing, path }); assert(false, "Uninstalled applications must fail"); }
        catch (TargetInvocationException ex) when (ex.InnerException is FileNotFoundException)
        { assert(true, "Uninstalled application reports an error before any native chooser invocation"); }
    }
}

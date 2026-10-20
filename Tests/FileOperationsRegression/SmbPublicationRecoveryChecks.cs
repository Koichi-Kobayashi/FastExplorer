using System.IO;
using System.Reflection;
using FastExplorer.Services;

internal static partial class Program
{
    private static void CheckSmbPublicationRecovery(string root)
    {
        var type = typeof(FileSystemService).Assembly.GetType("FastExplorer.Services.FilePublication")!;
        const BindingFlags hidden = BindingFlags.Instance | BindingFlags.NonPublic;
        foreach (var mode in new[] { "rename-rejected", "ack-lost", "restore-handle-lost", "restore-blocked", "cancel" })
        {
            var parent = Path.Combine(root, "smb-publication-" + mode); Directory.CreateDirectory(parent);
            var target = Path.Combine(parent, "target.txt"); var staging = Path.Combine(parent, "staging.txt");
            File.WriteAllText(target, "original"); File.WriteAllText(target + ":extra", "original stream");
            File.WriteAllText(staging, "incoming");
            var publication = Activator.CreateInstance(type, hidden, null, [target, true], null)!;
            int renames = 0;
            Action<Action, string> rename = (apply, path) =>
            {
                renames++;
                if (mode == "rename-rejected") throw new IOException("SMB access denied before rename");
                if (renames == 1)
                {
                    apply();
                    if (mode == "restore-blocked") File.WriteAllText(target, "concurrent save");
                    if (mode is "ack-lost" or "restore-handle-lost" or "restore-blocked") throw new IOException("SMB acknowledgement lost");
                }
                else if (mode is "restore-handle-lost" or "restore-blocked") throw new IOException("SMB handle disconnected");
                else apply();
            };
            type.GetProperty("RenameOverride", hidden)!.SetValue(publication, rename);
            Exception? error = null;
            Action fault = () => throw new OperationCanceledException("injected cancellation");
            try { type.GetMethod("PublishCore", hidden)!.Invoke(publication, [staging, fault]); }
            catch (TargetInvocationException ex) { error = ex.InnerException; }
            Assert(error != null, "Failed SMB publication reported success: " + mode);
            var backups = Directory.GetFiles(parent, ".fastexplorer-replaced-*");
            if (mode == "restore-blocked")
            {
                Assert(backups.Length == 1 && File.ReadAllText(backups[0]) == "original", $"Failed rollback discarded its backup: count={backups.Length}, renames={renames}, error={error}");
                Assert(error!.Message.Contains(backups[0]) && error.Message.Contains(target), "Recovery error lost either required path.");
                Assert(File.ReadAllText(target) == "concurrent save", "Rollback replaced another application's save.");
            }
            else Assert(backups.Length == 0 && File.ReadAllText(target) == "original" && File.ReadAllText(target + ":extra") == "original stream", "SMB failure did not restore the old name and streams: " + mode);
            Assert(File.ReadAllText(staging) == "incoming", "Failed publication consumed the prepared input: " + mode);
        }
    }
}

using System.Diagnostics;
using System.IO;
using FastExplorer.Helpers;

namespace FastExplorer.Services;

internal static class TerminalLauncher
{
    private static readonly StaWorkScheduler Worker = new(2);
    // 存在確認、PATH検索、Shell起動はいずれもネットワーク応答を待つことがある。
    internal static Task<bool> OpenAsync(string? path, Func<string, bool>? exists = null,
        Func<string?>? resolvePowerShell = null, Action<ProcessStartInfo>? start = null)
    {
        exists ??= Directory.Exists;
        resolvePowerShell ??= PowerShellPathHelper.GetPowerShellPath;
        start ??= info => Process.Start(info);
        return Worker.RunAsync(() =>
        {
            if (string.IsNullOrEmpty(path) || !exists(path)) return false;
            var powerShell = resolvePowerShell();
            start(new ProcessStartInfo
            {
                FileName = string.IsNullOrEmpty(powerShell)
                    ? Environment.GetEnvironmentVariable("COMSPEC") ?? "cmd.exe" : powerShell,
                Arguments = string.IsNullOrEmpty(powerShell) ? $"/K cd /d \"{path}\"" : string.Empty,
                WorkingDirectory = path,
                UseShellExecute = true
            });
            return true;
        });
    }
}

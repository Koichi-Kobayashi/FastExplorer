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
            start(string.IsNullOrEmpty(powerShell) ? CreateCmdStartInfo(path) : new ProcessStartInfo
            {
                FileName = powerShell,
                WorkingDirectory = path,
                UseShellExecute = true
            });
            return true;
        });
    }

    internal static ProcessStartInfo CreateCmdStartInfo(string path)
    {
        const string variable = "FASTEXPLORER_START_DIRECTORY";
        var executable = Environment.GetEnvironmentVariable("COMSPEC");
        var info = new ProcessStartInfo
        {
            FileName = string.IsNullOrWhiteSpace(executable) ? "cmd.exe" : executable,
            // cmd cannot retain a UNC working directory; pushd maps it for this session.
            // Expanding one variable preserves literal percent characters in its value.
            Arguments = $"/D /V:OFF /K pushd \"%{variable}%\"",
            WorkingDirectory = NetworkBrowserService.IsUnc(path)
                ? Environment.GetFolderPath(Environment.SpecialFolder.System) : path,
            UseShellExecute = false
        };
        info.Environment[variable] = path;
        return info;
    }
}

using System;
using System.IO;

namespace FastExplorer.Helpers;

/// <summary>
/// PowerShell の実行ファイルパス取得を共通化します。
/// </summary>
public static class PowerShellPathHelper
{
    /// <summary>
    /// PowerShell 7 (pwsh.exe) を優先し、見つからなければ PowerShell 5.1 (powershell.exe) を返します。
    /// 見つからない場合は null。
    /// </summary>
    public static string? GetPowerShellPath()
    {
        try
        {
            // PowerShell 7 (pwsh.exe) を優先的に探す
            var programFiles = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles);
            var programFilesX86 = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86);
            var localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);

            // PowerShell 7の一般的なパス
            var possiblePaths = new[]
            {
                Path.Combine(programFiles, "PowerShell", "7", "pwsh.exe"),
                Path.Combine(programFilesX86, "PowerShell", "7", "pwsh.exe"),
                Path.Combine(localAppData, "Microsoft", "WindowsApps", "pwsh.exe"),
                @"C:\Program Files\PowerShell\7\pwsh.exe",
                @"C:\Program Files (x86)\PowerShell\7\pwsh.exe"
            };

            foreach (var path in possiblePaths)
            {
                if (File.Exists(path))
                    return path;
            }

            // PowerShell 5.1 (powershell.exe) を探す
            var system32 = Environment.GetFolderPath(Environment.SpecialFolder.System);
            var powershellPath = Path.Combine(system32, "WindowsPowerShell", "v1.0", "powershell.exe");
            if (File.Exists(powershellPath))
                return powershellPath;

            // 環境変数PATHから探す
            var pathEnv = Environment.GetEnvironmentVariable("PATH");
            if (!string.IsNullOrEmpty(pathEnv))
            {
                var paths = pathEnv.Split(Path.PathSeparator);
                foreach (var path in paths)
                {
                    var pwshPath = Path.Combine(path, "pwsh.exe");
                    if (File.Exists(pwshPath))
                        return pwshPath;

                    var psPath = Path.Combine(path, "powershell.exe");
                    if (File.Exists(psPath))
                        return psPath;
                }
            }
        }
        catch (Exception)
        {
            // ログ出力は不要
        }

        return null;
    }
}


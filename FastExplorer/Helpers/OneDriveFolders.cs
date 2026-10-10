using Microsoft.Win32;
using System.IO;
using System.Security;

namespace FastExplorer.Helpers;

/// <summary>現在のユーザーが設定したOneDriveルートを読み取り専用で検出します。</summary>
internal static class OneDriveFolders
{
    internal static IReadOnlyList<(string Name, string Path)> GetFolders() => GetFolders(
        Environment.GetEnvironmentVariable, ReadAccountFolders, Directory.Exists);

    internal static IReadOnlyList<(string Name, string Path)> GetFolders(
        Func<string, EnvironmentVariableTarget, string?> getEnvironmentVariable,
        Func<IEnumerable<string?>> readAccountFolders,
        Func<string, bool> directoryExists)
    {
        var result = new List<(string Name, string Path)>();
        var paths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        void Add(string? candidate)
        {
            if (string.IsNullOrWhiteSpace(candidate))
                return;

            try
            {
                // 相対パスや壊れた設定から、無関係なフォルダーを表示しない。
                if (!Path.IsPathFullyQualified(candidate))
                    return;

                var path = Path.TrimEndingDirectorySeparator(Path.GetFullPath(candidate));
                if (!directoryExists(path) || !paths.Add(path))
                    return;

                var name = Path.GetFileName(path);
                result.Add((string.IsNullOrEmpty(name) ? "OneDrive" : name, path));
            }
            catch (Exception ex) when (IsUnavailable(ex) || ex is ArgumentException or NotSupportedException)
            {
                // 無効・アクセス不可の候補は他のアカウントの検出を妨げない。
            }
        }

        foreach (var name in new[] { "OneDriveConsumer", "OneDriveCommercial", "OneDrive" })
        {
            foreach (var target in new[] { EnvironmentVariableTarget.Process, EnvironmentVariableTarget.User })
            {
                try
                {
                    // 起動元プロセスに環境変数が反映されていない場合もユーザー設定を確認。
                    Add(getEnvironmentVariable(name, target));
                }
                catch (Exception ex) when (IsUnavailable(ex)) { }
            }
        }

        try
        {
            foreach (var path in readAccountFolders())
                Add(path);
        }
        catch (Exception ex) when (IsUnavailable(ex)) { }

        return result;
    }

    private static IEnumerable<string?> ReadAccountFolders()
    {
        var folders = new List<string?>();
        try
        {
            // 既知の設定キーだけを読み取り、レジストリ全体は走査しない。
            using var accounts = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\OneDrive\Accounts");
            if (accounts == null)
                return folders;

            foreach (var name in accounts.GetSubKeyNames().OrderBy(name => name, StringComparer.OrdinalIgnoreCase))
            {
                if (!IsAccountKey(name))
                    continue;

                try
                {
                    using var account = accounts.OpenSubKey(name);
                    folders.Add(account?.GetValue("UserFolder") as string);
                }
                catch (Exception ex) when (IsUnavailable(ex)) { }
            }
        }
        catch (Exception ex) when (IsUnavailable(ex)) { }
        return folders;
    }

    internal static bool IsAccountKey(string name) =>
        name.Equals("Personal", StringComparison.OrdinalIgnoreCase) ||
        (name.StartsWith("Business", StringComparison.OrdinalIgnoreCase) &&
         name.Length > "Business".Length && name["Business".Length..].All(char.IsAsciiDigit));

    private static bool IsUnavailable(Exception ex) =>
        ex is IOException or UnauthorizedAccessException or SecurityException;
}

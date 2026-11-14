using System.Runtime.InteropServices;
using Vanara.Windows.Shell;
using static Vanara.PInvoke.Shell32;

namespace FastExplorer.Services;

internal static class WindowsRecentFiles
{
    // エクスプローラーのクイックアクセス。Recent フォルダーとは別の Shell 名前空間。
    private const string QuickAccess = "shell:::{679F85CB-0220-4080-B29B-5540CC05AAB6}";

    internal static IEnumerable<string> EnumeratePaths(CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        using var folder = ShellItem.Open(QuickAccess);
        var items = folder.GetHandler<IEnumShellItems>(BHID.BHID_EnumItems);
        try
        {
            var buffer = new IShellItem[1];
            while (true)
            {
                cancellationToken.ThrowIfCancellationRequested();
                var result = items.Next(1, buffer, out uint fetched);
                result.ThrowIfFailed();
                if (fetched == 0) yield break;

                var item = buffer[0];
                string? path = null;
                try
                {
                    if ((item.GetAttributes(SFGAO.SFGAO_FOLDER) & SFGAO.SFGAO_FOLDER) == 0)
                        path = item.GetDisplayName(SIGDN.SIGDN_DESKTOPABSOLUTEEDITING);
                }
                catch (COMException)
                {
                    // 履歴から解決できなくなった項目は飛ばす。
                }
                finally
                {
                    Marshal.ReleaseComObject(item);
                }

                if (!string.IsNullOrWhiteSpace(path)) yield return path;
            }
        }
        finally
        {
            Marshal.ReleaseComObject(items);
        }
    }
}

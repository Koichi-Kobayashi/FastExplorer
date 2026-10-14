using System.Collections.Concurrent;
using System.Runtime.InteropServices;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using FastExplorer.Models;
using FastExplorer.Services;
using Vanara.Windows.Shell;
using static Vanara.PInvoke.Shell32;

namespace FastExplorer.Helpers;

internal static class NetworkResourceIcon
{
    private static readonly ConcurrentDictionary<FileSystemItemKind, ImageSource> Cache = new();
    public static ImageSource Get(FileSystemItem item, int size = 32)
    {
        if (string.IsNullOrWhiteSpace(item.ShellParsingName)) return Get(item.Kind);
        var identity = item.ShellParsingName;
        var kind = item.Kind;
        // Only a string crosses apartments; recreate/release the Shell item on the icon STA.
        return AsyncIconCache.Get($"network-shell-image:{size}:{identity}", size, () =>
        {
            try
            {
                using var child = new ShellItem(identity);
                // Shellの機器固有画像を取得する。仮想パスをファイル名として解釈しない。
                var factory = (IShellItemImageFactory)child.IShellItem;
                factory.GetImage(new Vanara.PInvoke.SIZE(size, size), SIIGBF.SIIGBF_ICONONLY | SIIGBF.SIIGBF_BIGGERSIZEOK, out var bitmap).ThrowIfFailed();
                using (bitmap)
                {
                    var image = Imaging.CreateBitmapSourceFromHBitmap(bitmap.DangerousGetHandle(), IntPtr.Zero,
                        System.Windows.Int32Rect.Empty, BitmapSizeOptions.FromEmptyOptions());
                    image.Freeze(); return image;
                }
            }
            catch (Exception ex) { System.Diagnostics.Trace.WriteLine($"Network Shell image: {ex.Message}"); }
            try
            {
                // ImageFactory非対応のShell実装では既存のShellアイコン取得へ戻す。
                using var child = new ShellItem(identity);
                using var icon = child.FileInfo?.GetIcon(ShellIconType.Large);
                if (icon == null || icon.IsInvalid) return Get(kind);
                var image = Imaging.CreateBitmapSourceFromHIcon(icon.DangerousGetHandle(), System.Windows.Int32Rect.Empty, BitmapSizeOptions.FromEmptyOptions());
                image.Freeze(); return image;
            }
            catch { return Get(kind); }
        });
    }
    public static ImageSource Get(FileSystemItemKind kind) => Cache.GetOrAdd(kind, k =>
    {
        var info = new SHSTOCKICONINFO { cbSize = (uint)Marshal.SizeOf<SHSTOCKICONINFO>() };
        SHGetStockIconInfo(k == FileSystemItemKind.NetworkComputer ? SHSTOCKICONID.SIID_SERVER :
            k == FileSystemItemKind.NetworkShare ? SHSTOCKICONID.SIID_SERVERSHARE : SHSTOCKICONID.SIID_MYNETWORK,
            SHGSI.SHGSI_ICON | SHGSI.SHGSI_LARGEICON, ref info).ThrowIfFailed();
        try
        {
            var image = Imaging.CreateBitmapSourceFromHIcon(info.hIcon.DangerousGetHandle(), System.Windows.Int32Rect.Empty, BitmapSizeOptions.FromEmptyOptions());
            image.Freeze();
            return image;
        }
        finally { Vanara.PInvoke.User32.DestroyIcon(info.hIcon); }
    });
}

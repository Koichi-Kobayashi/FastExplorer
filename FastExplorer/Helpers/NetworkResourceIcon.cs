using System.Collections.Concurrent;
using System.Runtime.InteropServices;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using FastExplorer.Models;
using static Vanara.PInvoke.Shell32;

namespace FastExplorer.Helpers;

internal static class NetworkResourceIcon
{
    private static readonly ConcurrentDictionary<FileSystemItemKind, ImageSource> Cache = new();
    public static ImageSource Get(FileSystemItemKind kind) => Cache.GetOrAdd(kind, k =>
    {
        var info = new SHSTOCKICONINFO { cbSize = (uint)Marshal.SizeOf<SHSTOCKICONINFO>() };
        SHGetStockIconInfo(k == FileSystemItemKind.NetworkComputer ? SHSTOCKICONID.SIID_SERVER : SHSTOCKICONID.SIID_SERVERSHARE,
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

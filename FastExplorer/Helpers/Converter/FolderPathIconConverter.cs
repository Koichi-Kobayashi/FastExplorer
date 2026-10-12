using System;
using FastExplorer.Services;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Windows.Data;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using FastExplorer.Models;

namespace FastExplorer.Helpers.Converter
{
    /// <summary>
    /// FavoriteItem(フォルダー/特殊フォルダー) の Path から、シェルが返す「実際の」アイコンを取得するコンバーター。
    /// - フォルダーの desktop.ini などのカスタムアイコンを反映します。
    /// - shell: で始まる特殊フォルダーも可能な範囲で反映します。
    /// </summary>
    public sealed class FolderPathIconConverter : IValueConverter
    {
        [DllImport("shell32.dll", CharSet = CharSet.Unicode)]
        private static extern IntPtr SHGetFileInfo(
            string pszPath,
            uint dwFileAttributes,
            ref SHFILEINFO psfi,
            uint cbFileInfo,
            uint uFlags);

        [DllImport("shell32.dll", CharSet = CharSet.Unicode)]
        private static extern IntPtr SHGetFileInfo(
            IntPtr pidl,
            uint dwFileAttributes,
            ref SHFILEINFO psfi,
            uint cbFileInfo,
            uint uFlags);

        [DllImport("shell32.dll", CharSet = CharSet.Unicode)]
        private static extern int SHParseDisplayName(
            [MarshalAs(UnmanagedType.LPWStr)] string pszName,
            IntPtr pbc,
            out IntPtr ppidl,
            uint sfgaoIn,
            out uint psfgaoOut);


        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool DestroyIcon(IntPtr hIcon);

        private const uint SHGFI_SYSICONINDEX = 0x00004000;
        private const uint SHGFI_USEFILEATTRIBUTES = 0x00000010;
        private const uint SHGFI_PIDL = 0x00000008;

        private const uint FILE_ATTRIBUTE_DIRECTORY = 0x00000010;

        private const int SHIL_SMALL = 0x1;       // 16
        private const int SHIL_LARGE = 0x0;       // 32
        private const int SHIL_EXTRALARGE = 0x2;  // 48
        private const int SHIL_JUMBO = 0x4;       // 256


        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private struct SHFILEINFO
        {
            public IntPtr hIcon;
            public int iIcon;
            public uint dwAttributes;

            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 260)]
            public string szDisplayName;

            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 80)]
            public string szTypeName;
        }

        public object? Convert(object value, Type targetType, object parameter, CultureInfo culture)
        {
            try
            {
                var path = value switch
                {
                    FavoriteItem item => item.Path,
                    string s => s,
                    _ => string.Empty
                };

                var requestedSize = ParseSize(parameter, fallback: 48);
                requestedSize = Math.Clamp(requestedSize, 16, 256);

                if (string.IsNullOrWhiteSpace(path))
                {
                    return AsyncIconCache.Get($"folder:default:{requestedSize}", requestedSize, () => GetDefaultFolderIcon(requestedSize));
                }

                var cacheKey = $"path:{path}:{requestedSize}";
                return AsyncIconCache.Get("folder:" + cacheKey, requestedSize, () => GetIconForPath(path, requestedSize) ?? GetDefaultFolderIcon(requestedSize));
            }
            catch
            {
                return null;
            }
        }

        public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture)
            => throw new NotImplementedException();


        private static int ParseSize(object parameter, int fallback)
        {
            if (parameter == null)
                return fallback;

            if (parameter is int i)
                return i;

            if (parameter is double d)
                return (int)Math.Round(d);

            if (parameter is string s && int.TryParse(s, out var parsed))
                return parsed;

            return fallback;
        }

        private static int GetImageListId(int requestedSize)
            => requestedSize <= 16 ? SHIL_SMALL
                : requestedSize <= 32 ? SHIL_LARGE
                : requestedSize <= 48 ? SHIL_EXTRALARGE
                : SHIL_JUMBO;

        private static ImageSource? GetIconForPath(string path, int requestedSize)
        {
            int index = TryGetSysIconIndex(path);
            return index < 0 ? null : ShellImageList.GetIcon(GetImageListId(requestedSize), index, requestedSize);
        }

        private static int TryGetSysIconIndex(string path)
        {
            try
            {
                var shfi = new SHFILEINFO();

                // shell: / CLSID などは PIDL 経由の方が成功率が高い
                if (path.StartsWith("shell:", StringComparison.OrdinalIgnoreCase) ||
                    path.StartsWith("::{", StringComparison.OrdinalIgnoreCase))
                {
                    var hr = SHParseDisplayName(path, IntPtr.Zero, out var pidl, 0, out _);
                    if (hr != 0 || pidl == IntPtr.Zero)
                        return -1;

                    try
                    {
                        _ = SHGetFileInfo(
                            pidl,
                            0,
                            ref shfi,
                            (uint)Marshal.SizeOf<SHFILEINFO>(),
                            SHGFI_SYSICONINDEX | SHGFI_PIDL);
                        return shfi.iIcon;
                    }
                    finally
                    {
                        Marshal.FreeCoTaskMem(pidl);
                    }
                }

                // 通常のフォルダーパス: 実体パスを直接渡す（USEFILEATTRIBUTES を付けない）
                _ = SHGetFileInfo(
                    path,
                    0,
                    ref shfi,
                    (uint)Marshal.SizeOf<SHFILEINFO>(),
                    SHGFI_SYSICONINDEX);
                return shfi.iIcon;
            }
            catch
            {
                return -1;
            }
        }

        private static ImageSource GetDefaultFolderIcon(int requestedSize)
        {
            var shfi = new SHFILEINFO();
            if (SHGetFileInfo("Folder", FILE_ATTRIBUTE_DIRECTORY, ref shfi, (uint)Marshal.SizeOf<SHFILEINFO>(),
                SHGFI_SYSICONINDEX | SHGFI_USEFILEATTRIBUTES) == IntPtr.Zero || shfi.iIcon < 0) return AsyncIconCache.Fallback(requestedSize);
            return ShellImageList.GetIcon(GetImageListId(requestedSize), shfi.iIcon, requestedSize) ?? AsyncIconCache.Fallback(requestedSize);
        }
    }
}


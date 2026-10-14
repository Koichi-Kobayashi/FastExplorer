using FastExplorer.Models;
using System;
using FastExplorer.Services;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Data;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace FastExplorer.Helpers.Converter
{
    /// <summary>
    /// FileSystemItem と要求サイズから、なるべく「そのサイズに近い」シェルアイコンを取得するコンバーター。
    /// - アイコン表示で拡大縮小によるボケを抑えるため、ShellのImageList(ExtraLarge/Jumbo)を優先します。
    /// - 失敗時は従来のSHGetFileInfo(LargeIcon)相当へフォールバックします。
    /// </summary>
    public class FileIconWithSizeConverter : IMultiValueConverter
    {
        [DllImport("shell32.dll", CharSet = CharSet.Auto)]
        private static extern IntPtr SHGetFileInfo(string pszPath, uint dwFileAttributes, ref SHFILEINFO psfi, uint cbSizeFileInfo, uint uFlags);


        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool DestroyIcon(IntPtr hIcon);

        private const uint SHGFI_SYSICONINDEX = 0x4000;
        private const uint SHGFI_USEFILEATTRIBUTES = 0x10;

        private const uint FILE_ATTRIBUTE_DIRECTORY = 0x10;
        private const uint FILE_ATTRIBUTE_NORMAL = 0x80;

        private const int SHIL_SMALL = 0x1;       // 16
        private const int SHIL_LARGE = 0x0;       // 32
        private const int SHIL_EXTRALARGE = 0x2;  // 48
        private const int SHIL_JUMBO = 0x4;       // 256


        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Auto)]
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

        public object? Convert(object[] values, Type targetType, object parameter, CultureInfo culture)
        {
            try
            {
                if (values == null || values.Length < 2)
                    return null;

                if (values[0] is not FileSystemItem item)
                    return null;
                var requestedSize = 48;
                if (values[1] is double d)
                    requestedSize = (int)Math.Round(d);
                else if (values[1] is int i)
                    requestedSize = i;

                requestedSize = Math.Clamp(requestedSize, 16, 256);
                if (item.IsNetworkResource) return NetworkResourceIcon.Get(item, requestedSize);

                var cacheKey = BuildCacheKey(item, requestedSize);
                var snapshot = new FileSystemItem { FullPath = item.FullPath, Extension = item.Extension, IsDirectory = item.IsDirectory };
                return AsyncIconCache.Get("sized:" + cacheKey, requestedSize, () => GetIcon(snapshot, requestedSize) ?? GetFallbackIcon(snapshot));
            }
            catch
            {
                return null;
            }
        }

        public object[] ConvertBack(object value, Type[] targetTypes, object parameter, CultureInfo culture)
            => throw new NotImplementedException();

        private static string BuildCacheKey(FileSystemItem item, int size)
        {
            if (item.IsDirectory)
                return $"dir:{size}";

            var ext = (item.Extension ?? string.Empty).Trim();
            if (string.IsNullOrEmpty(ext))
                ext = ".noext";

            // exe/lnk/ico は個別（パス）キャッシュ。頻度は少ない想定
            if (ext.Equals(".exe", StringComparison.OrdinalIgnoreCase) ||
                ext.Equals(".lnk", StringComparison.OrdinalIgnoreCase) ||
                ext.Equals(".ico", StringComparison.OrdinalIgnoreCase))
            {
                return $"path:{item.FullPath ?? string.Empty}:{size}";
            }

            return $"ext:{ext.ToLowerInvariant()}:{size}";
        }

        private ImageSource? GetIcon(FileSystemItem item, int requestedSize)
        {
            var shfi = new SHFILEINFO();
            var (path, attrs, useFileAttrs) = GetShellQuery(item);
            uint flags = SHGFI_SYSICONINDEX | (useFileAttrs ? SHGFI_USEFILEATTRIBUTES : 0);
            if (SHGetFileInfo(path, attrs, ref shfi, (uint)Marshal.SizeOf(shfi), flags) == IntPtr.Zero || shfi.iIcon < 0) return null;
            int list = requestedSize <= 16 ? SHIL_SMALL : requestedSize <= 32 ? SHIL_LARGE : requestedSize <= 48 ? SHIL_EXTRALARGE : SHIL_JUMBO;
            return ShellImageList.GetIcon(list, shfi.iIcon, requestedSize);
        }

        private static (string path, uint attrs, bool useFileAttrs) GetShellQuery(FileSystemItem item)
        {
            if (item.IsDirectory)
            {
                return ("Folder", FILE_ATTRIBUTE_DIRECTORY, true);
            }

            var fullPath = item.FullPath ?? string.Empty;
            var ext = (item.Extension ?? string.Empty).Trim();
            if (string.IsNullOrEmpty(ext))
                ext = ".noext";

            // exe/lnk/ico は実体から（変化しやすいので）
            if (ext.Equals(".exe", StringComparison.OrdinalIgnoreCase) ||
                ext.Equals(".lnk", StringComparison.OrdinalIgnoreCase) ||
                ext.Equals(".ico", StringComparison.OrdinalIgnoreCase))
            {
                if (!string.IsNullOrEmpty(fullPath))
                    return (fullPath, 0, false);
            }

            // それ以外は拡張子＋属性で
            return (ext, FILE_ATTRIBUTE_NORMAL, true);
        }

        private ImageSource? GetFallbackIcon(FileSystemItem item)
        {
            // 従来互換：LargeIcon相当（32）を返す
            // FileIconConverterの実装と重複するが、例外時のフォールバックとして最小実装にする
            try
            {
                var shfi = new SHFILEINFO();
                var (path, attrs, useFileAttrs) = GetShellQuery(item);
                uint flags = 0x100 /*SHGFI_ICON*/ | 0x0 /*SHGFI_LARGEICON*/ | (useFileAttrs ? SHGFI_USEFILEATTRIBUTES : 0);
                _ = SHGetFileInfo(path, attrs, ref shfi, (uint)Marshal.SizeOf(shfi), flags);
                if (shfi.hIcon == IntPtr.Zero)
                    return null;

                try
                {
                    var bs = Imaging.CreateBitmapSourceFromHIcon(
                        shfi.hIcon,
                        System.Windows.Int32Rect.Empty,
                        BitmapSizeOptions.FromWidthAndHeight(32, 32));
                    return bs;
                }
                finally
                {
                    _ = DestroyIcon(shfi.hIcon);
                }
            }
            catch
            {
                return null;
            }
        }
    }
}


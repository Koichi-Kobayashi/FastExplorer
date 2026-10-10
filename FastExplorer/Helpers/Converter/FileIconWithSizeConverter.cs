using FastExplorer.Models;
using System;
using System.Collections.Concurrent;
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

        [DllImport("shell32.dll", EntryPoint = "#727")]
        private static extern int SHGetImageList(int iImageList, ref Guid riid, out IImageList ppv);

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

        private const int ILD_TRANSPARENT = 0x1;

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

        [ComImport]
        [Guid("46EB5926-582E-4017-9FDF-E8998DAA0950")]
        [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        private interface IImageList
        {
            [PreserveSig] int Add(IntPtr hbmImage, IntPtr hbmMask, ref int pi);
            [PreserveSig] int ReplaceIcon(int i, IntPtr hicon, ref int pi);
            [PreserveSig] int SetOverlayImage(int iImage, int iOverlay);
            [PreserveSig] int Replace(int i, IntPtr hbmImage, IntPtr hbmMask);
            [PreserveSig] int AddMasked(IntPtr hbmImage, int crMask, ref int pi);
            [PreserveSig] int Draw(ref IMAGELISTDRAWPARAMS pimldp);
            [PreserveSig] int Remove(int i);
            [PreserveSig] int GetIcon(int i, int flags, out IntPtr picon);
            // 以降は未使用のため省略（定義不要）
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct IMAGELISTDRAWPARAMS
        {
            public int cbSize;
            public IntPtr himl;
            public int i;
            public IntPtr hdcDst;
            public int x;
            public int y;
            public int cx;
            public int cy;
            public int xBitmap;
            public int yBitmap;
            public int rgbBk;
            public int rgbFg;
            public int fStyle;
            public int dwRop;
            public int fState;
            public int Frame;
            public int crEffect;
        }

        private static readonly ConcurrentDictionary<string, ImageSource> _cache = new(StringComparer.OrdinalIgnoreCase);

        public object? Convert(object[] values, Type targetType, object parameter, CultureInfo culture)
        {
            try
            {
                if (values == null || values.Length < 2)
                    return null;

                if (values[0] is not FileSystemItem item)
                    return null;
                if (item.IsNetworkResource) return NetworkResourceIcon.Get(item.Kind);

                var requestedSize = 48;
                if (values[1] is double d)
                    requestedSize = (int)Math.Round(d);
                else if (values[1] is int i)
                    requestedSize = i;

                requestedSize = Math.Clamp(requestedSize, 16, 256);

                var cacheKey = BuildCacheKey(item, requestedSize);
                if (_cache.TryGetValue(cacheKey, out var cached))
                    return cached;

                var created = GetIcon(item, requestedSize) ?? GetFallbackIcon(item);
                if (created != null)
                {
                    created.Freeze();
                    _cache.TryAdd(cacheKey, created);
                }
                return created;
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
            // サイズはバケット化（32/48/256）でキャッシュを増やしすぎない
            var bucket = size <= 16 ? 16 : size <= 32 ? 32 : size <= 48 ? 48 : 256;

            if (item.IsDirectory)
                return $"dir:{bucket}";

            var ext = (item.Extension ?? string.Empty).Trim();
            if (string.IsNullOrEmpty(ext))
                ext = ".noext";

            // exe/lnk/ico は個別（パス）キャッシュ。頻度は少ない想定
            if (ext.Equals(".exe", StringComparison.OrdinalIgnoreCase) ||
                ext.Equals(".lnk", StringComparison.OrdinalIgnoreCase) ||
                ext.Equals(".ico", StringComparison.OrdinalIgnoreCase))
            {
                return $"path:{item.FullPath ?? string.Empty}:{bucket}";
            }

            return $"ext:{ext.ToLowerInvariant()}:{bucket}";
        }

        private ImageSource? GetIcon(FileSystemItem item, int requestedSize)
        {
            // 1) アイコンインデックス取得（実体パス or 拡張子/属性）
            var shfi = new SHFILEINFO();
            var (path, attrs, useFileAttrs) = GetShellQuery(item);
            uint flags = SHGFI_SYSICONINDEX | (useFileAttrs ? SHGFI_USEFILEATTRIBUTES : 0);
            _ = SHGetFileInfo(path, attrs, ref shfi, (uint)Marshal.SizeOf(shfi), flags);

            if (shfi.iIcon < 0)
                return null;

            // 2) 要求サイズに近いImageListを選ぶ
            var listId = requestedSize <= 16 ? SHIL_SMALL
                : requestedSize <= 32 ? SHIL_LARGE
                : requestedSize <= 48 ? SHIL_EXTRALARGE
                : SHIL_JUMBO;

            var iid = new Guid("46EB5926-582E-4017-9FDF-E8998DAA0950");
            if (SHGetImageList(listId, ref iid, out var imageList) != 0 || imageList == null)
                return null;

            // 3) ImageListからHICON取得
            if (imageList.GetIcon(shfi.iIcon, ILD_TRANSPARENT, out var hIcon) != 0 || hIcon == IntPtr.Zero)
                return null;

            try
            {
                // 4) 目的サイズに合わせてBitmapSource化（Jumbo→128等の縮小でボケを抑える）
                var bs = Imaging.CreateBitmapSourceFromHIcon(
                    hIcon,
                    System.Windows.Int32Rect.Empty,
                    BitmapSizeOptions.FromWidthAndHeight(requestedSize, requestedSize));
                return bs;
            }
            finally
            {
                _ = DestroyIcon(hIcon);
            }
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


using System;
using System.Collections.Concurrent;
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

        [DllImport("shell32.dll", EntryPoint = "#727")]
        private static extern int SHGetImageList(int iImageList, ref Guid riid, out IImageList ppv);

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

        private const int ILD_TRANSPARENT = 0x1;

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
            [PreserveSig] int Draw(ref object pimldp);
            [PreserveSig] int Remove(int i);
            [PreserveSig] int GetIcon(int i, int flags, out IntPtr picon);
        }

        private static readonly ConcurrentDictionary<string, ImageSource> _cache = new(StringComparer.OrdinalIgnoreCase);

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
                var bucket = BucketSize(requestedSize);

                if (string.IsNullOrWhiteSpace(path))
                {
                    return GetCachedOrCreate($"folder:default:{bucket}", () => GetDefaultFolderIcon(requestedSize));
                }

                // キャッシュキーは bucket を使用して増えすぎないようにする
                var cacheKey = $"path:{path}:{bucket}";
                return GetCachedOrCreate(cacheKey, () => GetIconForPath(path, requestedSize) ?? GetDefaultFolderIcon(requestedSize));
            }
            catch
            {
                return null;
            }
        }

        public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture)
            => throw new NotImplementedException();

        private static ImageSource GetCachedOrCreate(string key, Func<ImageSource> factory)
        {
            if (_cache.TryGetValue(key, out var cached))
                return cached;

            var created = factory();
            created.Freeze();
            _cache.TryAdd(key, created);
            return created;
        }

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

        private static int BucketSize(int requestedSize)
            => requestedSize <= 16 ? 16 : requestedSize <= 32 ? 32 : requestedSize <= 48 ? 48 : 256;

        private static int GetImageListId(int requestedSize)
            => requestedSize <= 16 ? SHIL_SMALL
                : requestedSize <= 32 ? SHIL_LARGE
                : requestedSize <= 48 ? SHIL_EXTRALARGE
                : SHIL_JUMBO;

        private static ImageSource? GetIconForPath(string path, int requestedSize)
        {
            // 1) sysiconindex を得る（可能なら実体パス/特殊フォルダーを反映）
            var iconIndex = TryGetSysIconIndex(path);
            if (iconIndex < 0)
                return null;

            // 2) ImageList から要求サイズに近いアイコンを取得
            var listId = GetImageListId(requestedSize);
            var iid = new Guid("46EB5926-582E-4017-9FDF-E8998DAA0950");
            if (SHGetImageList(listId, ref iid, out var imageList) != 0 || imageList == null)
                return null;

            if (imageList.GetIcon(iconIndex, ILD_TRANSPARENT, out var hIcon) != 0 || hIcon == IntPtr.Zero)
                return null;

            try
            {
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
            // フォルダー属性のみで sysiconindex を得て ImageList から取り出す
            var shfi = new SHFILEINFO();
            _ = SHGetFileInfo(
                "Folder",
                FILE_ATTRIBUTE_DIRECTORY,
                ref shfi,
                (uint)Marshal.SizeOf<SHFILEINFO>(),
                SHGFI_SYSICONINDEX | SHGFI_USEFILEATTRIBUTES);

            var iconIndex = shfi.iIcon;
            if (iconIndex < 0)
            {
                // どうしても取れない場合は空（呼び出し側で null 許容のため）
                return BitmapSource.Create(1, 1, 96, 96, PixelFormats.Bgra32, null, new byte[] { 0, 0, 0, 0 }, 4);
            }

            var listId = GetImageListId(requestedSize);
            var iid = new Guid("46EB5926-582E-4017-9FDF-E8998DAA0950");
            if (SHGetImageList(listId, ref iid, out var imageList) != 0 || imageList == null)
            {
                return BitmapSource.Create(1, 1, 96, 96, PixelFormats.Bgra32, null, new byte[] { 0, 0, 0, 0 }, 4);
            }

            if (imageList.GetIcon(iconIndex, ILD_TRANSPARENT, out var hIcon) != 0 || hIcon == IntPtr.Zero)
            {
                return BitmapSource.Create(1, 1, 96, 96, PixelFormats.Bgra32, null, new byte[] { 0, 0, 0, 0 }, 4);
            }

            try
            {
                return Imaging.CreateBitmapSourceFromHIcon(
                    hIcon,
                    System.Windows.Int32Rect.Empty,
                    BitmapSizeOptions.FromWidthAndHeight(requestedSize, requestedSize));
            }
            finally
            {
                _ = DestroyIcon(hIcon);
            }
        }
    }
}


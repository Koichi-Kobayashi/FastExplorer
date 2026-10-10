using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Data;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using FastExplorer.Models;

namespace FastExplorer.Helpers.Converter
{
    /// <summary>
    /// ファイルパスから実際のファイルアイコンを取得するコンバーター
    /// </summary>
    public class FileIconConverter : IValueConverter
    {
        [DllImport("shell32.dll", CharSet = CharSet.Auto)]
        private static extern IntPtr SHGetFileInfo(string pszPath, uint dwFileAttributes, ref SHFILEINFO psfi, uint cbSizeFileInfo, uint uFlags);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool DestroyIcon(IntPtr hIcon);

        private const uint SHGFI_ICON = 0x100;
        private const uint SHGFI_LARGEICON = 0x0;
        private const uint SHGFI_SMALLICON = 0x1;
        private const uint SHGFI_USEFILEATTRIBUTES = 0x10;

        private const uint FILE_ATTRIBUTE_DIRECTORY = 0x10;
        private const uint FILE_ATTRIBUTE_NORMAL = 0x80;

        [StructLayout(LayoutKind.Sequential)]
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

        // Binding / Converter が将来的に非同期化されても安全なようにスレッドセーフにしておく
        private static readonly ConcurrentDictionary<string, ImageSource> _iconCache = new(StringComparer.OrdinalIgnoreCase);

        public object? Convert(object value, Type targetType, object parameter, CultureInfo culture)
        {
            try
            {
                // パフォーマンス重視：ディスクアクセス(Exists)を避け、FileSystemItemの情報で判定する
                if (value is FileSystemItem item)
                {
                    if (item.IsNetworkResource) return NetworkResourceIcon.Get(item.Kind);
                    if (item.IsDirectory)
                    {
                        return GetCachedOrCreate("folder", () =>
                            GetIconFromShell(
                                path: "Folder",
                                dwFileAttributes: FILE_ATTRIBUTE_DIRECTORY,
                                useFileAttributes: true));
                    }

                    var fullPath = item.FullPath ?? string.Empty;
                    var ext = (item.Extension ?? string.Empty).Trim();
                    if (string.IsNullOrEmpty(ext))
                        ext = ".noext";

                    // exe/lnk/ico は “拡張子だけ” だとアイコンが変わりやすいので個別に拾う（件数が多くない想定）
                    if (ext.Equals(".exe", StringComparison.OrdinalIgnoreCase) ||
                        ext.Equals(".lnk", StringComparison.OrdinalIgnoreCase) ||
                        ext.Equals(".ico", StringComparison.OrdinalIgnoreCase))
                    {
                        var key = $"path:{fullPath}";
                        return GetCachedOrCreate(key, () =>
                            GetIconFromShell(
                                path: fullPath,
                                dwFileAttributes: 0,
                                useFileAttributes: false));
                    }

                    var typeKey = $"ext:{ext.ToLowerInvariant()}";
                    return GetCachedOrCreate(typeKey, () =>
                        GetIconFromShell(
                            path: ext,
                            dwFileAttributes: FILE_ATTRIBUTE_NORMAL,
                            useFileAttributes: true));
                }

                // 後方互換：stringが来た場合でも、基本は拡張子ベースに寄せて固まりを避ける
                if (value is string fullPathStr && !string.IsNullOrEmpty(fullPathStr))
                {
                    var ext = Path.GetExtension(fullPathStr);
                    if (string.IsNullOrEmpty(ext))
                        ext = ".noext";

                    var typeKey = $"ext:{ext.ToLowerInvariant()}";
                    return GetCachedOrCreate(typeKey, () =>
                        GetIconFromShell(
                            path: ext,
                            dwFileAttributes: FILE_ATTRIBUTE_NORMAL,
                            useFileAttributes: true));
                }
            }
            catch
            {
                // エラー時はデフォルトアイコンを返す
            }

            return GetDefaultIcon();
        }

        private ImageSource GetCachedOrCreate(string cacheKey, Func<ImageSource> factory)
        {
            if (_iconCache.TryGetValue(cacheKey, out var cached))
                return cached;

            var created = factory();
            _iconCache.TryAdd(cacheKey, created);
            return created;
        }

        private ImageSource GetIconFromShell(string path, uint dwFileAttributes, bool useFileAttributes)
        {
            SHFILEINFO shfi = new SHFILEINFO();
            // より高解像度のアイコンを取得するため、SHGFI_LARGEICONを使用
            uint flags = SHGFI_ICON | SHGFI_LARGEICON;
            if (useFileAttributes)
            {
                flags |= SHGFI_USEFILEATTRIBUTES;
            }

            IntPtr hIcon = SHGetFileInfo(path, dwFileAttributes, ref shfi, (uint)Marshal.SizeOf(shfi), flags);
            
            if (hIcon != IntPtr.Zero && shfi.hIcon != IntPtr.Zero)
            {
                try
                {
                    // Icon.FromHandle はハンドルの所有権を持たないため、CreateBitmapSourceFromHIcon 後に DestroyIcon が必要
                    using var icon = Icon.FromHandle(shfi.hIcon);
                    ImageSource imageSource = Imaging.CreateBitmapSourceFromHIcon(
                        icon.Handle,
                        System.Windows.Int32Rect.Empty,
                        BitmapSizeOptions.FromEmptyOptions());

                    imageSource.Freeze(); // フリーズしてスレッドセーフにする
                    return imageSource;
                }
                catch
                {
                    return GetDefaultIcon();
                }
                finally
                {
                    // リソースリーク防止（大量表示時の固まり/劣化を抑える）
                    _ = DestroyIcon(shfi.hIcon);
                }
            }

            return GetDefaultIcon();
        }

        private ImageSource GetDefaultIcon()
        {
            // デフォルトアイコンを返す（ドキュメントアイコン）
            const string cacheKey = "ext:.default";
            return GetCachedOrCreate(cacheKey, () =>
                GetIconFromShell(
                    path: ".txt",
                    dwFileAttributes: FILE_ATTRIBUTE_NORMAL,
                    useFileAttributes: true));
        }

        public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture)
        {
            throw new NotImplementedException();
        }
    }
}


using System;
using System.Collections.Generic;
using System.Drawing;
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
    /// ファイルパスから実際のファイルアイコンを取得するコンバーター
    /// </summary>
    public class FileIconConverter : IValueConverter
    {
        [DllImport("shell32.dll", CharSet = CharSet.Auto)]
        private static extern IntPtr SHGetFileInfo(string pszPath, uint dwFileAttributes, ref SHFILEINFO psfi, uint cbSizeFileInfo, uint uFlags);

        private const uint SHGFI_ICON = 0x100;
        private const uint SHGFI_LARGEICON = 0x0;
        private const uint SHGFI_SMALLICON = 0x1;
        private const uint SHGFI_USEFILEATTRIBUTES = 0x10;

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

        private static readonly Dictionary<string, ImageSource> _iconCache = new Dictionary<string, ImageSource>();

        public object? Convert(object value, Type targetType, object parameter, CultureInfo culture)
        {
            if (value is not string fullPath || string.IsNullOrEmpty(fullPath))
            {
                return GetDefaultIcon();
            }

            // キャッシュをチェック
            string cacheKey = fullPath.ToLowerInvariant();
            if (_iconCache.TryGetValue(cacheKey, out ImageSource? cachedIcon))
            {
                return cachedIcon;
            }

            try
            {
                // ディレクトリの場合は実際のパスを使用
                if (Directory.Exists(fullPath))
                {
                    return GetIconFromShell(fullPath, isDirectory: true);
                }

                // ファイルの場合は実際のパスを使用
                if (File.Exists(fullPath))
                {
                    return GetIconFromShell(fullPath, isDirectory: false);
                }

                // ファイルが存在しない場合は拡張子からアイコンを取得
                string extension = Path.GetExtension(fullPath).ToLowerInvariant();
                if (!string.IsNullOrEmpty(extension))
                {
                    return GetIconFromShell(extension, isDirectory: false, useFileAttributes: true);
                }
            }
            catch
            {
                // エラー時はデフォルトアイコンを返す
            }

            return GetDefaultIcon();
        }

        private ImageSource GetIconFromShell(string path, bool isDirectory, bool useFileAttributes = false)
        {
            SHFILEINFO shfi = new SHFILEINFO();
            // より高解像度のアイコンを取得するため、SHGFI_LARGEICONを使用
            uint flags = SHGFI_ICON | SHGFI_LARGEICON;
            if (useFileAttributes)
            {
                flags |= SHGFI_USEFILEATTRIBUTES;
            }

            IntPtr hIcon = SHGetFileInfo(path, 0, ref shfi, (uint)Marshal.SizeOf(shfi), flags);
            
            if (hIcon != IntPtr.Zero && shfi.hIcon != IntPtr.Zero)
            {
                try
                {
                    using (Icon icon = Icon.FromHandle(shfi.hIcon))
                    {
                        ImageSource imageSource = Imaging.CreateBitmapSourceFromHIcon(
                            icon.Handle,
                            System.Windows.Int32Rect.Empty,
                            BitmapSizeOptions.FromEmptyOptions());
                        
                        imageSource.Freeze(); // フリーズしてスレッドセーフにする
                        
                        // キャッシュに保存
                        string cacheKey = path.ToLowerInvariant();
                        if (!_iconCache.ContainsKey(cacheKey))
                        {
                            _iconCache[cacheKey] = imageSource;
                        }
                        
                        return imageSource;
                    }
                }
                catch
                {
                    return GetDefaultIcon();
                }
            }

            return GetDefaultIcon();
        }

        private ImageSource GetDefaultIcon()
        {
            // デフォルトアイコンを返す（ドキュメントアイコン）
            string cacheKey = ".default";
            if (_iconCache.TryGetValue(cacheKey, out ImageSource? cachedIcon))
            {
                return cachedIcon;
            }

            ImageSource defaultIcon = GetIconFromShell(".txt", isDirectory: false, useFileAttributes: true);
            if (!_iconCache.ContainsKey(cacheKey))
            {
                _iconCache[cacheKey] = defaultIcon;
            }
            return defaultIcon;
        }

        public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture)
        {
            throw new NotImplementedException();
        }
    }
}


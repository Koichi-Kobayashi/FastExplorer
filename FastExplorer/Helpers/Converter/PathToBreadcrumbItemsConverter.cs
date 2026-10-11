using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Windows.Data;
using Cysharp.Text;
using FastExplorer.Models;

namespace FastExplorer.Helpers.Converter
{
    /// <summary>
    /// パスをパンくずリスト用のアイテムコレクションに変換するコンバーター
    /// </summary>
    public class PathToBreadcrumbItemsConverter : IValueConverter
    {
        // 文字列定数（メモリ割り当てを削減）
        private static readonly char DirectorySeparator = Path.DirectorySeparatorChar;
        private static readonly char AltDirectorySeparator = Path.AltDirectorySeparatorChar;

        /// <summary>
        /// 値を変換します
        /// </summary>
        /// <param name="value">変換する値（string型のパス）</param>
        /// <param name="targetType">変換先の型</param>
        /// <param name="parameter">変換パラメータ</param>
        /// <param name="culture">カルチャ情報</param>
        /// <returns>パンくずリスト用のアイテムコレクション</returns>
        public object Convert(object value, Type targetType, object parameter, CultureInfo culture)
        {
            if (value is not string path || string.IsNullOrEmpty(path))
            {
                return new List<BreadcrumbItem>(0);
            }

            // リストの容量を事前に確保（平均的なパス深度を想定）
            var items = new List<BreadcrumbItem>(8);
            
            try
            {
                if (path.StartsWith("tag:", StringComparison.OrdinalIgnoreCase))
                {
                    items.Add(new BreadcrumbItem { Name = path.Substring(4), Path = path });
                    return items;
                }
                if (FastExplorer.Services.NetworkBrowserService.TryGetUncParts(path, out var uncParts))
                {
                    items.Add(new BreadcrumbItem { Name = LocalizationHelper.GetString("Network", "ネットワーク"), Path = FastExplorer.Services.NetworkBrowserService.RootPath });
                    var uncPath = @"\\" + uncParts[0];
                    items.Add(new BreadcrumbItem { Name = uncParts[0], Path = uncPath });
                    foreach (var part in uncParts.Skip(1))
                    {
                        uncPath += "\\" + part;
                        items.Add(new BreadcrumbItem { Name = part, Path = uncPath });
                    }
                    return items;
                }
                // shell: の特殊パスは正規化しない（作業ディレクトリに解決されてしまうため）
                if (path.StartsWith("shell:", StringComparison.OrdinalIgnoreCase))
                {
                    items.Add(new BreadcrumbItem
                    {
                        Name = GetLocalizedFolderName(path, path),
                        Path = path
                    });
                    return items;
                }

                // パスを正規化
                var normalizedPath = Path.GetFullPath(path);
                
                // ルートディレクトリを取得
                var root = Path.GetPathRoot(normalizedPath);
                if (string.IsNullOrEmpty(root))
                {
                    // ルートがない場合は、パスを分割して処理
                    var parts = normalizedPath.Split(DirectorySeparator, AltDirectorySeparator, StringSplitOptions.RemoveEmptyEntries);
                    if (parts.Length == 0)
                    {
                        return items;
                    }

                    // リストの容量を事前に確保
                    items.Capacity = parts.Length;
                    
                    var currentPath = string.Empty;
                    foreach (var part in parts)
                    {
                        if (string.IsNullOrEmpty(currentPath))
                        {
                            currentPath = part;
                        }
                        else
                        {
                            currentPath = Path.Combine(currentPath, part);
                        }
                        // パスを正規化して、完全なパスを取得
                        if (!string.IsNullOrEmpty(currentPath))
                        {
                            try
                            {
                                currentPath = Path.GetFullPath(currentPath);
                            }
                            catch
                            {
                                // パスが無効な場合は、そのまま使用
                            }
                        }
                        items.Add(new BreadcrumbItem { Name = GetLocalizedFolderName(part, currentPath), Path = currentPath });
                    }
                }
                else
                {
                    // ルートを追加
                    var rootTrimmed = root.TrimEnd(DirectorySeparator, AltDirectorySeparator);
                    items.Add(new BreadcrumbItem { Name = GetLocalizedFolderName(rootTrimmed, root), Path = root });
                    
                    // ルートを除いた部分を取得
                    var relativePath = normalizedPath.Substring(root.Length);
                    var parts = relativePath.Split(DirectorySeparator, AltDirectorySeparator, StringSplitOptions.RemoveEmptyEntries);
                    
                    if (parts.Length == 0)
                    {
                        return items;
                    }

                    // リストの容量を事前に確保
                    items.Capacity = items.Count + parts.Length;
                    
                    var currentPath = root;
                    
                    foreach (var part in parts)
                    {
                        // Path.Combineを使用してパスを正しく結合
                        // Path.Combineはルートディレクトリの場合でも正しく動作する
                        currentPath = Path.Combine(currentPath, part);
                        // パスを正規化して、完全なパスを取得
                        currentPath = Path.GetFullPath(currentPath);
                        items.Add(new BreadcrumbItem { Name = GetLocalizedFolderName(part, currentPath), Path = currentPath });
                    }
                }
            }
            catch
            {
                // パスが無効な場合は、パスを分割して処理
                var parts = path.Split(DirectorySeparator, AltDirectorySeparator, StringSplitOptions.RemoveEmptyEntries);
                if (parts.Length == 0)
                {
                    return items;
                }

                // リストの容量を事前に確保
                items.Capacity = parts.Length;
                
                var currentPath = string.Empty;
                foreach (var part in parts)
                {
                    if (string.IsNullOrEmpty(currentPath))
                    {
                        currentPath = part;
                    }
                    else
                    {
                        currentPath = Path.Combine(currentPath, part);
                    }
                    // パスを正規化して、完全なパスを取得
                    if (!string.IsNullOrEmpty(currentPath))
                    {
                        try
                        {
                            currentPath = Path.GetFullPath(currentPath);
                        }
                        catch
                        {
                            // パスが無効な場合は、そのまま使用
                        }
                    }
                    items.Add(new BreadcrumbItem { Name = part, Path = currentPath });
                }
            }
            
            return items;
        }

        /// <summary>
        /// 特殊フォルダー名を多言語化された名前に変換します
        /// </summary>
        /// <param name="folderName">フォルダー名</param>
        /// <param name="fullPath">完全なパス</param>
        /// <returns>多言語化されたフォルダー名</returns>
        private static string GetLocalizedFolderName(string folderName, string fullPath)
        {
            try
            {
                // 特殊フォルダーのパスをチェック
                if (string.Equals(fullPath, Environment.GetFolderPath(Environment.SpecialFolder.Desktop), StringComparison.OrdinalIgnoreCase))
                {
                    return LocalizationHelper.GetString("Desktop");
                }
                if (string.Equals(fullPath, Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), "Downloads"), StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(fullPath, Environment.GetFolderPath(Environment.SpecialFolder.UserProfile) + "\\Downloads", StringComparison.OrdinalIgnoreCase))
                {
                    return LocalizationHelper.GetString("Downloads");
                }
                if (string.Equals(fullPath, Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), StringComparison.OrdinalIgnoreCase))
                {
                    return LocalizationHelper.GetString("Documents");
                }
                if (string.Equals(fullPath, Environment.GetFolderPath(Environment.SpecialFolder.MyPictures), StringComparison.OrdinalIgnoreCase))
                {
                    return LocalizationHelper.GetString("Pictures");
                }
                if (string.Equals(fullPath, Environment.GetFolderPath(Environment.SpecialFolder.MyMusic), StringComparison.OrdinalIgnoreCase))
                {
                    return LocalizationHelper.GetString("Music");
                }
                if (string.Equals(fullPath, Environment.GetFolderPath(Environment.SpecialFolder.MyVideos), StringComparison.OrdinalIgnoreCase))
                {
                    return LocalizationHelper.GetString("Videos");
                }
                if (string.Equals(fullPath, "shell:RecycleBinFolder", StringComparison.OrdinalIgnoreCase))
                {
                    return LocalizationHelper.GetString("RecycleBin");
                }
                if (string.Equals(fullPath, "shell:NetworkPlacesFolder", StringComparison.OrdinalIgnoreCase))
                {
                    return LocalizationHelper.GetString("Network");
                }
                
                // ドライブ名の処理（例：C: → ローカルディスク (C:)）
                if (folderName.Length == 2 && folderName[1] == ':')
                {
                    try
                    {
                        var driveInfo = new DriveInfo(folderName);
                        if (driveInfo.IsReady)
                        {
                            var driveLetter = folderName.TrimEnd('\\');
                            var volumeLabel = driveInfo.VolumeLabel;
                            if (string.IsNullOrEmpty(volumeLabel))
                            {
                                return LocalizationHelper.GetString("LocalDisk", new object[] { driveLetter });
                            }
                            return $"{volumeLabel} ({driveLetter})";
                        }
                    }
                    catch
                    {
                        // ドライブ情報の取得に失敗した場合は、元の名前を返す
                    }
                }
            }
            catch
            {
                // エラーが発生した場合は、元の名前を返す
            }
            
            return folderName;
        }

        /// <summary>
        /// 値を逆変換します（実装されていません）
        /// </summary>
        /// <param name="value">逆変換する値</param>
        /// <param name="targetType">変換先の型</param>
        /// <param name="parameter">変換パラメータ</param>
        /// <param name="culture">カルチャ情報</param>
        /// <returns>常に<see cref="NotImplementedException"/>をスローします</returns>
        /// <exception cref="NotImplementedException">常にスローされます</exception>
        public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture)
        {
            throw new NotImplementedException();
        }
    }

    /// <summary>
    /// パンくずリストのアイテムを表すクラス
    /// </summary>
    public class BreadcrumbItem : System.ComponentModel.INotifyPropertyChanged
    {
        private string _name = string.Empty;
        private string _path = string.Empty;
        public event System.ComponentModel.PropertyChangedEventHandler? PropertyChanged;
        /// <summary>
        /// 表示名を取得または設定します
        /// </summary>
        public string Name
        {
            get => _name;
            set { if (_name == value) return; _name = value; PropertyChanged?.Invoke(this, new(nameof(Name))); }
        }

        /// <summary>
        /// パスを取得または設定します
        /// </summary>
        public string Path
        {
            get => _path;
            set { if (_path == value) return; _path = value; PropertyChanged?.Invoke(this, new(nameof(Path))); }
        }
    }
}


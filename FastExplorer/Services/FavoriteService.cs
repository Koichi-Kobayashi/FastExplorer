using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.Json;
using Cysharp.Text;
using FastExplorer.Helpers;
using FastExplorer.Models;

namespace FastExplorer.Services
{
    /// <summary>
    /// お気に入りの管理を行うサービス。
    /// 意図：ピン留めフォルダー（お気に入り）を favorites.json に永続化し、ExplorerViewModel のホームやサイドバーに表示する。
    /// 必要性：ExplorerPageViewModel がオプションで受け取り、各 ExplorerViewModel が GetFavorites 等で参照する。null の場合はお気に入り機能を無効にする。
    /// </summary>
    public class FavoriteService
    {
        #region フィールド

        private readonly string _favoritesFilePath;
        private List<FavoriteItem> _favorites = new();

        #endregion

        #region コンストラクタ

        /// <summary>
        /// <see cref="FavoriteService"/>クラスの新しいインスタンスを初期化します。
        /// 意図：LocalApplicationData\FastExplorer\favorites.json からお気に入りを読み込み、Add/Remove 時に保存する。
        /// 必要性：起動時に LoadFavorites で読み込み、以降はメモリ上の _favorites を参照する。
        /// </summary>
        public FavoriteService()
        {
            var appDataPath = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "FastExplorer");
            Directory.CreateDirectory(appDataPath);
            _favoritesFilePath = Path.Combine(appDataPath, "favorites.json");
            LoadFavorites();
        }

        #endregion

        #region お気に入り取得

        /// <summary>
        /// すべてのお気に入りを取得します
        /// </summary>
        /// <returns>お気に入りのコレクション</returns>
        public IList<FavoriteItem> GetFavorites()
        {
            // IListを直接返すことで、呼び出し側でのToList()を回避（メモリ割り当てを削減）
            return _favorites;
        }

        #endregion

        #region お気に入り操作

        /// <summary>
        /// お気に入りを追加します
        /// </summary>
        /// <param name="name">表示名</param>
        /// <param name="path">パス</param>
        public void AddFavorite(string name, string path)
        {
            if (string.IsNullOrWhiteSpace(path))
                return;

            // 既に同じパスが存在する場合は追加しない（Any()を最適化）
            foreach (var existingFavorite in _favorites)
            {
                if (existingFavorite.Path.Equals(path, StringComparison.OrdinalIgnoreCase))
                    return;
            }

            var favorite = new FavoriteItem
            {
                Name = string.IsNullOrWhiteSpace(name) ? Path.GetFileName(path) ?? path : name,
                Path = path
            };

            _favorites.Add(favorite);
            SaveFavorites();
        }

        /// <summary>
        /// お気に入りを削除します
        /// </summary>
        /// <param name="id">削除するお気に入りのID</param>
        public void RemoveFavorite(string id)
        {
            // LINQのFirstOrDefault()を直接ループに置き換え（メモリ割り当てを削減）
            FavoriteItem? favoriteToRemove = null;
            foreach (var favorite in _favorites)
            {
                if (favorite.Id == id)
                {
                    favoriteToRemove = favorite;
                    break;
                }
            }
            if (favoriteToRemove != null)
            {
                _favorites.Remove(favoriteToRemove);
                SaveFavorites();
            }
        }

        /// <summary>
        /// パスでお気に入りを削除します
        /// </summary>
        /// <param name="path">削除するお気に入りのパス</param>
        public void RemoveFavoriteByPath(string path)
        {
            // LINQのFirstOrDefault()を直接ループに置き換え（メモリ割り当てを削減）
            FavoriteItem? favoriteToRemove = null;
            foreach (var favorite in _favorites)
            {
                if (favorite.Path.Equals(path, StringComparison.OrdinalIgnoreCase))
                {
                    favoriteToRemove = favorite;
                    break;
                }
            }
            if (favoriteToRemove != null)
            {
                _favorites.Remove(favoriteToRemove);
                SaveFavorites();
            }
        }

        #endregion

        #region ファイル操作

        /// <summary>
        /// お気に入りを保存します
        /// </summary>
        private void SaveFavorites()
        {
            try
            {
                var json = JsonSerializer.Serialize(_favorites, new JsonSerializerOptions { WriteIndented = true });
                File.WriteAllText(_favoritesFilePath, json);
            }
            catch
            {
                // エラーハンドリング
            }
        }

        /// <summary>
        /// お気に入りを読み込みます
        /// </summary>
        private void LoadFavorites()
        {
            try
            {
                if (File.Exists(_favoritesFilePath))
                {
                    var json = File.ReadAllText(_favoritesFilePath);
                    _favorites = JsonSerializer.Deserialize<List<FavoriteItem>>(json) ?? new List<FavoriteItem>();
                }
                else
                {
                    // 初回起動時はデフォルトのお気に入りを追加
                    InitializeDefaultFavorites();
                }
            }
            catch
            {
                _favorites = new List<FavoriteItem>();
                InitializeDefaultFavorites();
            }
        }

        #endregion

        #region 初期化

        /// <summary>
        /// デフォルトのお気に入りを初期化します
        /// </summary>
        private void InitializeDefaultFavorites()
        {
            _favorites.Clear();

            // 標準的なWindowsフォルダを追加
            AddDefaultFolder(LocalizationHelper.GetString("Desktop"), Environment.GetFolderPath(Environment.SpecialFolder.Desktop));
            AddDefaultFolder(LocalizationHelper.GetString("Downloads"), Environment.GetFolderPath(Environment.SpecialFolder.UserProfile) + "\\Downloads");
            AddDefaultFolder(LocalizationHelper.GetString("Documents"), Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments));
            AddDefaultFolder(LocalizationHelper.GetString("Pictures"), Environment.GetFolderPath(Environment.SpecialFolder.MyPictures));
            AddDefaultFolder(LocalizationHelper.GetString("Music"), Environment.GetFolderPath(Environment.SpecialFolder.MyMusic));
            AddDefaultFolder(LocalizationHelper.GetString("Videos"), Environment.GetFolderPath(Environment.SpecialFolder.MyVideos));

            // ごみ箱（特殊なパス）
            AddDefaultFolder(LocalizationHelper.GetString("RecycleBin"), "shell:RecycleBinFolder");

            // ドライブを追加
            try
            {
                var drives = Directory.GetLogicalDrives();
                foreach (var drive in drives)
                {
                    try
                    {
                        var driveInfo = new DriveInfo(drive);
                        if (driveInfo.IsReady)
                        {
                            // 文字列補間を最適化（ZString.Concatを使用してボクシングを回避）
                            var driveLetter = drive.TrimEnd('\\');
                            var driveName = string.IsNullOrEmpty(driveInfo.VolumeLabel) 
                                ? LocalizationHelper.GetString("LocalDisk", new object[] { driveLetter })
                                : ZString.Concat(driveInfo.VolumeLabel, " (", driveLetter, ")");
                            AddDefaultFolder(driveName, drive);
                        }
                    }
                    catch
                    {
                        // ドライブにアクセスできない場合はスキップ
                        continue;
                    }
                }
            }
            catch
            {
                // エラーハンドリング
            }

            // OneDriveを追加（存在する場合）
            var oneDrivePath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), "OneDrive");
            if (Directory.Exists(oneDrivePath))
            {
                AddDefaultFolder("OneDrive", oneDrivePath);
            }

            // ネットワークを追加
            AddDefaultFolder(LocalizationHelper.GetString("Network"), "shell:NetworkPlacesFolder");

            SaveFavorites();
        }

        /// <summary>
        /// デフォルトフォルダを追加します（存在する場合のみ）
        /// </summary>
        /// <param name="name">フォルダ名</param>
        /// <param name="path">フォルダパス</param>
        private void AddDefaultFolder(string name, string path)
        {
            // shell:で始まるパスは常に追加（ごみ箱、ネットワークなど）
            if (path.StartsWith("shell:"))
            {
                _favorites.Add(new FavoriteItem
                {
                    Name = name,
                    Path = path
                });
                return;
            }

            // 通常のパスの場合は存在確認
            if (Directory.Exists(path))
            {
                _favorites.Add(new FavoriteItem
                {
                    Name = name,
                    Path = path
                });
            }
        }

        #endregion

    }
}


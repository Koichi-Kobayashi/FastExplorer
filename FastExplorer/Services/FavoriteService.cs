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
    /// お気に入りとナビゲーションへのピン留め状態を favorites.json に永続化する。
    /// 必要性：ExplorerPageViewModel がオプションで受け取り、各 ExplorerViewModel が GetFavorites 等で参照する。null の場合はお気に入り機能を無効にする。
    /// </summary>
    public class FavoriteService
    {
        #region フィールド

        private readonly string _favoritesFilePath;
        private List<FavoriteItem> _favorites = new();
        private bool _preserveUnreadFavorites;

        public event EventHandler? FavoritesChanged;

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

            path = NormalizeFavoritePath(path);

            // 既に同じパスが存在する場合は追加しない（Any()を最適化）
            foreach (var existingFavorite in _favorites)
            {
                if (existingFavorite.Path.Equals(path, StringComparison.OrdinalIgnoreCase))
                    return;
            }

            var favorite = new FavoriteItem
            {
                Name = string.IsNullOrWhiteSpace(name) ? GetFavoriteName(path) : name,
                Path = path,
                IsPinned = false
            };

            _favorites.Add(favorite);
            OnFavoritesChanged();
        }

        public void SetPinned(string id, bool isPinned)
        {
            var favorite = _favorites.Find(item => item.Id == id);
            if (favorite == null || favorite.IsPinned == isPinned) return;

            favorite.IsPinned = isPinned;
            OnFavoritesChanged();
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
                OnFavoritesChanged();
            }
        }

        /// <summary>
        /// パスでお気に入りを削除します
        /// </summary>
        /// <param name="path">削除するお気に入りのパス</param>
        public void RemoveFavoriteByPath(string path)
        {
            if (string.IsNullOrWhiteSpace(path)) return;
            path = NormalizeFavoritePath(path);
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
                OnFavoritesChanged();
            }
        }

        private void OnFavoritesChanged()
        {
            SaveFavorites();
            FavoritesChanged?.Invoke(this, EventArgs.Empty);
        }

        #endregion

        #region ファイル操作

        private static string NormalizeFavoritePath(string path)
        {
            try
            {
                if (Path.IsPathFullyQualified(path))
                    return Path.TrimEndingDirectorySeparator(Path.GetFullPath(path));
            }
            catch (Exception ex) when (ex is ArgumentException or NotSupportedException or IOException) { }
            // Keep shell/tag paths and other virtual identifiers unchanged.
            return path;
        }

        private static string GetFavoriteName(string path)
        {
            var name = Path.GetFileName(Path.TrimEndingDirectorySeparator(path));
            return string.IsNullOrEmpty(name) ? path : name;
        }

        /// <summary>
        /// お気に入りを保存します
        /// </summary>
        private void SaveFavorites()
        {
            if (_preserveUnreadFavorites) return;
            string? tempPath = null;
            try
            {
                var json = JsonSerializer.Serialize(_favorites, new JsonSerializerOptions { WriteIndented = true });
                tempPath = _favoritesFilePath + ".tmp." + Guid.NewGuid().ToString("N");
                File.WriteAllText(tempPath, json);
                File.Move(tempPath, _favoritesFilePath, overwrite: true);
            }
            catch
            {
                // エラーハンドリング
            }
            finally
            {
                if (tempPath != null)
                    try { File.Delete(tempPath); } catch (IOException) { } catch (UnauthorizedAccessException) { }
            }
        }

        /// <summary>
        /// お気に入りを読み込みます
        /// </summary>
        private void LoadFavorites()
        {
            _preserveUnreadFavorites = false;
            try
            {
                if (File.Exists(_favoritesFilePath))
                {
                    var json = File.ReadAllText(_favoritesFilePath);
                    var loaded = JsonSerializer.Deserialize<List<FavoriteItem>>(json) ?? new List<FavoriteItem>();
                    _favorites = new List<FavoriteItem>();
                    var paths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    var ids = new HashSet<string>(StringComparer.Ordinal);
                    foreach (var favorite in loaded)
                    {
                        if (favorite == null || string.IsNullOrWhiteSpace(favorite.Path)) continue;
                        favorite.Path = NormalizeFavoritePath(favorite.Path);
                        if (!paths.Add(favorite.Path)) continue;
                        if (string.IsNullOrWhiteSpace(favorite.Id) || !ids.Add(favorite.Id))
                        {
                            favorite.Id = Guid.NewGuid().ToString();
                            ids.Add(favorite.Id);
                        }
                        if (string.IsNullOrWhiteSpace(favorite.Name)) favorite.Name = GetFavoriteName(favorite.Path);
                        _favorites.Add(favorite);
                    }
                }
                else
                {
                    // 初回起動時はデフォルトのお気に入りを追加
                    InitializeDefaultFavorites();
                }
            }
            catch (JsonException)
            {
                _favorites = new List<FavoriteItem>();
                // Never replace the only copy of a damaged user file.
                bool backedUp = false;
                try
                {
                    File.Copy(_favoritesFilePath, _favoritesFilePath + ".bak." + Guid.NewGuid().ToString("N"));
                    backedUp = true;
                }
                catch (IOException) { }
                catch (UnauthorizedAccessException) { }
                _preserveUnreadFavorites = !backedUp;
                InitializeDefaultFavorites(save: backedUp);
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                _favorites = new List<FavoriteItem>();
                _preserveUnreadFavorites = true;
                InitializeDefaultFavorites(save: false);
            }
        }

        #endregion

        #region 初期化

        /// <summary>
        /// デフォルトのお気に入りを初期化します
        /// </summary>
        private void InitializeDefaultFavorites(bool save = true)
        {
            _favorites.Clear();

            // 標準的なWindowsフォルダを追加
            AddDefaultFolder(LocalizationHelper.GetString("Desktop"), Environment.GetFolderPath(Environment.SpecialFolder.Desktop));
            AddDefaultFolder(LocalizationHelper.GetString("Downloads"), KnownFolderDisplayNames.GetPath("Downloads"));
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

            if (save) SaveFavorites();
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


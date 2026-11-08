using System;
using System.Collections.ObjectModel;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;
using Wpf.Ui;
using Wpf.Ui.Controls;
using MessageBox = Wpf.Ui.Controls.MessageBox;
using MessageBoxResult = Wpf.Ui.Controls.MessageBoxResult;

namespace FastExplorer.ViewModels.Pages
{
    /// <summary>
    /// ファイル仕分けダイアログのViewModel
    /// </summary>
    public partial class FileSortDialogViewModel : ObservableObject
    {
        private readonly FavoriteService? _favoriteService;
        private readonly FileSystemService _fileSystemService;
        private readonly string _desktopPath;
        private readonly string _documentsPath;

        /// <summary>
        /// 仕分け候補フォルダーのコレクション
        /// </summary>
        [ObservableProperty]
        private ObservableCollection<SortFolderItem> _sortFolders = new();

        /// <summary>
        /// 選択されたフォルダー
        /// </summary>
        [ObservableProperty]
        private SortFolderItem? _selectedFolder;

        /// <summary>
        /// 移動するファイルのパス
        /// </summary>
        public string? SourceFilePath { get; set; }

        public FileSortDialogViewModel(FileSystemService fileSystemService, FavoriteService? favoriteService = null)
            : this(fileSystemService, favoriteService, Environment.GetFolderPath(Environment.SpecialFolder.Desktop),
                Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments)) { }

        internal FileSortDialogViewModel(FileSystemService fileSystemService, FavoriteService? favoriteService,
            string desktopPath, string documentsPath)
        {
            _fileSystemService = fileSystemService;
            _favoriteService = favoriteService;
            _desktopPath = desktopPath;
            _documentsPath = documentsPath;
            LoadSortFolders();
        }

        /// <summary>
        /// 仕分け候補フォルダーを読み込みます
        /// </summary>
        private void LoadSortFolders()
        {
            SortFolders.Clear();

            // よく使うフォルダー（お気に入りから取得、最大5つ）
            if (_favoriteService != null)
            {
                var favorites = _favoriteService.GetFavorites()
                    .Where(f => !string.IsNullOrEmpty(f.Path) && 
                                !f.Path.StartsWith("shell:", StringComparison.OrdinalIgnoreCase) &&
                                Directory.Exists(f.Path))
                    .Take(5)
                    .ToList();

                foreach (var favorite in favorites)
                {
                    SortFolders.Add(new SortFolderItem
                    {
                        Name = favorite.DisplayName,
                        Path = favorite.Path,
                        Category = LocalizationHelper.GetString("FrequentlyUsedFolders", "よく使うフォルダー")
                    });
                }
            }

            // ドキュメントフォルダー
            var documentsPath = _documentsPath;
            if (Directory.Exists(documentsPath))
            {
                SortFolders.Add(new SortFolderItem
                {
                    Name = LocalizationHelper.GetString("Documents", "ドキュメント"),
                    Path = documentsPath,
                    Category = LocalizationHelper.GetString("SystemFolders", "システムフォルダー")
                });
            }

            // Show the destination as a candidate; MoveItemAsync creates it only after selection.
            if (string.IsNullOrWhiteSpace(_desktopPath)) return;
            var todayOnlyText = LocalizationHelper.GetString("TodayOnly", "今日だけ");
            CultureInfo culture;
            try { culture = CultureInfo.GetCultureInfo(LocalizationHelper.CurrentLanguageCode); }
            catch (CultureNotFoundException) { culture = CultureInfo.CurrentCulture; }
            var date = DateTime.Now.ToString(culture.DateTimeFormat.ShortDatePattern, culture).Replace('/', '-');
            var name = $"{todayOnlyText} ({date})";
            SortFolders.Add(new SortFolderItem
            {
                Name = name,
                Path = Path.Combine(_desktopPath, name),
                Category = todayOnlyText
            });
        }

        /// <summary>
        /// 選択されたフォルダーにファイルを移動します
        /// </summary>
        [RelayCommand]
        private async Task MoveToSelectedFolder()
        {
            if (SelectedFolder == null || string.IsNullOrEmpty(SourceFilePath))
                return;

            if (!File.Exists(SourceFilePath) && !Directory.Exists(SourceFilePath))
                return;

            if (string.IsNullOrEmpty(SelectedFolder.Path))
                return;

            // 同じフォルダーに移動しようとしている場合は何もしない
            var sourceDirectory = Path.GetDirectoryName(SourceFilePath);
            if (!string.IsNullOrEmpty(sourceDirectory) && 
                string.Equals(sourceDirectory, SelectedFolder.Path, StringComparison.OrdinalIgnoreCase))
            {
                return;
            }

            // MoveItemAsyncを使用して移動（Windows標準の動作に合わせてフォルダーマージに対応）
            // フォルダーが存在する場合は確認ダイアログを表示せずに自動的にマージ
            // ファイルが存在する場合のみ確認ダイアログを表示
            await _fileSystemService.MoveItemAsync(SourceFilePath, SelectedFolder.Path);
        }
    }

    /// <summary>
    /// 仕分けフォルダーアイテム
    /// </summary>
    public class SortFolderItem
    {
        public string Name { get; set; } = string.Empty;
        public string Path { get; set; } = string.Empty;
        public string Category { get; set; } = string.Empty;
    }
}

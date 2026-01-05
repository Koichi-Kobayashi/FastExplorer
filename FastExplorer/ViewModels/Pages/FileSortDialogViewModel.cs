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
        {
            _fileSystemService = fileSystemService;
            _favoriteService = favoriteService;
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
                        Name = favorite.Name,
                        Path = favorite.Path,
                        Category = LocalizationHelper.GetString("FrequentlyUsedFolders", "よく使うフォルダー")
                    });
                }
            }

            // ドキュメントフォルダー
            var documentsPath = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
            if (Directory.Exists(documentsPath))
            {
                SortFolders.Add(new SortFolderItem
                {
                    Name = LocalizationHelper.GetString("Documents", "ドキュメント"),
                    Path = documentsPath,
                    Category = LocalizationHelper.GetString("SystemFolders", "システムフォルダー")
                });
            }

            // デスクトップの「今日だけ」フォルダー
            var desktopPath = Environment.GetFolderPath(Environment.SpecialFolder.Desktop);
            var todayOnlyText = LocalizationHelper.GetString("TodayOnly", "今日だけ");
            // アプリの言語設定からカルチャーを導き出して日付フォーマットを取得
            try
            {
                var languageCode = LocalizationHelper.CurrentLanguageCode;
                var culture = new CultureInfo(languageCode);
                var dateFormat = culture.DateTimeFormat.ShortDatePattern;
                var dateString = DateTime.Now.ToString(dateFormat, culture);
                // 日付の/を-に置き換えてフォルダー名を作成
                var todayFolderName = $"{todayOnlyText} ({dateString.Replace('/', '-')})";
                var todayFolderPath = Path.Combine(desktopPath, todayFolderName);
                
                // フォルダーが存在しない場合は作成
                if (!Directory.Exists(todayFolderPath))
                {
                    try
                    {
                        Directory.CreateDirectory(todayFolderPath);
                    }
                    catch
                    {
                        // フォルダー作成に失敗した場合はスキップ
                    }
                }

                if (Directory.Exists(todayFolderPath))
                {
                    SortFolders.Add(new SortFolderItem
                    {
                        Name = todayFolderName,
                        Path = todayFolderPath,
                        Category = todayOnlyText
                    });
                }
            }
            catch
            {
                // カルチャーの作成に失敗した場合は、デフォルトのカルチャーを使用
                var dateFormat = CultureInfo.CurrentCulture.DateTimeFormat.ShortDatePattern;
                var dateString = DateTime.Now.ToString(dateFormat);
                // 日付の/を-に置き換えてフォルダー名を作成
                var todayFolderName = $"{todayOnlyText} ({dateString.Replace('/', '-')})";
                var todayFolderPath = Path.Combine(desktopPath, todayFolderName);
                
                // フォルダーが存在しない場合は作成
                if (!Directory.Exists(todayFolderPath))
                {
                    try
                    {
                        Directory.CreateDirectory(todayFolderPath);
                    }
                    catch
                    {
                        // フォルダー作成に失敗した場合はスキップ
                    }
                }

                if (Directory.Exists(todayFolderPath))
                {
                    SortFolders.Add(new SortFolderItem
                    {
                        Name = todayFolderName,
                        Path = todayFolderPath,
                        Category = todayOnlyText
                    });
                }
            }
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

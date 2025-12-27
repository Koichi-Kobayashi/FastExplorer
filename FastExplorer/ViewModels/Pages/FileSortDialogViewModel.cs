using System;
using System.Collections.ObjectModel;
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
                        Category = "よく使うフォルダー"
                    });
                }
            }

            // ドキュメントフォルダー
            var documentsPath = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
            if (Directory.Exists(documentsPath))
            {
                SortFolders.Add(new SortFolderItem
                {
                    Name = "ドキュメント",
                    Path = documentsPath,
                    Category = "システムフォルダー"
                });
            }

            // デスクトップの「今日だけ」フォルダー
            var desktopPath = Environment.GetFolderPath(Environment.SpecialFolder.Desktop);
            var todayFolderName = $"今日だけ ({DateTime.Now:yyyy-MM-dd})";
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
                    Category = "今日だけ"
                });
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

            // 移動先のパスを構築
            var sourceFileName = Path.GetFileName(SourceFilePath);
            var destinationPath = Path.Combine(SelectedFolder.Path, sourceFileName);

            // 移動先に同じ名前のファイル/フォルダーが既に存在する場合は上書き確認
            if (File.Exists(destinationPath) || Directory.Exists(destinationPath))
            {
                // 上書き確認メッセージを表示（WPF-UIのContentDialogを使用）
                var result = await await Application.Current.Dispatcher.InvokeAsync(async () =>
                {
                    var mainWindow = Application.Current.MainWindow;
                    if (mainWindow == null)
                        return "No";

                    // MainWindowからRootContentDialogを取得
                    var contentPresenter = mainWindow.FindName("RootContentDialog") as ContentPresenter;
                    if (contentPresenter != null)
                    {
                        try
                        {
                            if (!Application.Current.Dispatcher.CheckAccess() || contentPresenter.Parent == null)
                                throw new InvalidOperationException();

                            var dialogService = new ContentDialogService();
                            dialogService.SetDialogHost(contentPresenter);

                            var dialog = new ContentDialog
                            {
                                Title = LocalizationHelper.GetString("FileOverwriteConfirmTitle", "ファイルの上書き確認"),
                                PrimaryButtonText = LocalizationHelper.GetString("Yes", "はい"),
                                SecondaryButtonText = LocalizationHelper.GetString("No", "いいえ"),
                                CloseButtonText = LocalizationHelper.GetString("YesToAll", "すべて『はい』"),
                                DefaultButton = ContentDialogButton.Secondary,
                                Content = new System.Windows.Controls.TextBlock
                                {
                                    Text = string.Format(
                                        LocalizationHelper.GetString("FileOverwriteConfirmMessage", "同じ名前のファイルが既に存在します。\n\nコピー元: {0}\nコピー先: {1}\n\n上書きしますか？"),
                                        SourceFilePath, destinationPath),
                                    TextWrapping = System.Windows.TextWrapping.Wrap,
                                    Margin = new Thickness(10)
                                }
                            };

                            var dialogResult = await dialogService.ShowAsync(dialog, System.Threading.CancellationToken.None);

                            return dialogResult == ContentDialogResult.Primary ? "Yes" :
                                   dialogResult == ContentDialogResult.Secondary ? "No" : "YesToAll";
                        }
                        catch
                        {
                            // フォールバック: 標準のWPF MessageBoxを使用
                        }
                    }

                    // フォールバック: WPF-UIのMessageBoxを使用
                    var messageBox = new MessageBox
                    {
                        Title = LocalizationHelper.GetString("FileOverwriteConfirmTitle", "ファイルの上書き確認"),
                        Content = string.Format(
                            LocalizationHelper.GetString("FileOverwriteConfirmMessageFallback", 
                                "同じ名前のファイルが既に存在します。\n\nコピー元: {0}\nコピー先: {1}\n\n上書きしますか？\n\n（すべて上書きする場合は「はい」を選択してください）"),
                            SourceFilePath, destinationPath),
                        PrimaryButtonText = LocalizationHelper.GetString("Yes", "はい"),
                        CloseButtonText = LocalizationHelper.GetString("No", "いいえ"),
                        Owner = mainWindow
                    };
                    var msgResult = await messageBox.ShowDialogAsync();

                    return msgResult == MessageBoxResult.Primary ? "Yes" : "No";
                });

                // ユーザーが「いいえ」を選択した場合は処理を中断
                if (result == "No")
                {
                    return;
                }

                // 既存のファイル/フォルダーを削除
                try
                {
                    if (File.Exists(destinationPath))
                    {
                        File.Delete(destinationPath);
                    }
                    else if (Directory.Exists(destinationPath))
                    {
                        Directory.Delete(destinationPath, recursive: true);
                    }
                }
                catch
                {
                    // 削除に失敗した場合は処理を中断
                    return;
                }
            }

            // ファイルを移動
            _fileSystemService.MoveItem(SourceFilePath, SelectedFolder.Path);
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

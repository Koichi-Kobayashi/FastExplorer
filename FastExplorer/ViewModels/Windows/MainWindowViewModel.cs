using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Threading;
using CommunityToolkit.Mvvm.Input;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;
using Wpf.Ui;
using Wpf.Ui.Controls;

namespace FastExplorer.ViewModels.Windows
{
    /// <summary>
    /// メインウィンドウのViewModel
    /// </summary>
    public partial class MainWindowViewModel : ObservableObject
    {
        #region フィールド

        private readonly FavoriteService _favoriteService;
        private readonly FileSystemService? _fileSystemService;
        private INavigationService? _navigationService;
        
        // 型をキャッシュ（パフォーマンス向上）
        private static readonly Type ExplorerPageType = typeof(Views.Pages.ExplorerPage);
        private static readonly Type ExplorerPageViewModelType = typeof(ViewModels.Pages.ExplorerPageViewModel);
        
        // ViewModelをキャッシュ（パフォーマンス向上）
        private ViewModels.Pages.ExplorerPageViewModel? _cachedExplorerPageViewModel;
        
        // ホームアイテムをキャッシュ（パフォーマンス向上）
        private NavigationViewItem? _homeMenuItem;
        
        // グループヘッダーをキャッシュ（展開可能なNavigationViewItemとして）
        private NavigationViewItem? _pinnedGroup;
        private NavigationViewItem? _drivesGroup;
        private NavigationViewItem? _cloudDrivesGroup;
        
        // Application.Currentをキャッシュ（パフォーマンス向上）
        private static System.Windows.Application? _cachedApplication;

        #endregion

        #region プロパティ

        /// <summary>
        /// アプリケーションのタイトル
        /// </summary>
        [ObservableProperty]
        private string _applicationTitle = LocalizationHelper.GetString("ApplicationTitle", "FastExplorer");

        /// <summary>
        /// ナビゲーションメニューアイテム（お気に入り）
        /// </summary>
        [ObservableProperty]
        private ObservableCollection<object> _menuItems = new();

        /// <summary>
        /// ステータスバーに表示するテキスト
        /// </summary>
        [ObservableProperty]
        private string _statusBarText = LocalizationHelper.GetString("Ready", "準備完了");

        /// <summary>
        /// <see cref="MainWindowViewModel"/>クラスの新しいインスタンスを初期化します
        /// </summary>
        /// <param name="favoriteService">お気に入りサービス</param>
        /// <param name="fileSystemService">ファイルシステムサービス</param>
        public MainWindowViewModel(FavoriteService favoriteService, FileSystemService? fileSystemService = null)
        {
            _favoriteService = favoriteService;
            _fileSystemService = fileSystemService;
            
            // 起動時の高速化のため、基本的なメニュー構造のみ先に追加
            InitializeMenuStructure();
            
            // お気に入りを読み込み（標準フォルダーの後にカスタムお気に入りを追加）
            LoadFavorites();
            
            // ドライブやクラウドドライブの読み込みはBackground優先度で遅延実行
            var app = _cachedApplication ?? (_cachedApplication = System.Windows.Application.Current);
            app?.Dispatcher.BeginInvoke(new System.Action(() =>
            {
                LoadDrives();
                LoadCloudDrives();
            }), System.Windows.Threading.DispatcherPriority.Background);
        }

        /// <summary>
        /// ナビゲーションサービスを設定します
        /// </summary>
        /// <param name="navigationService">ナビゲーションサービス</param>
        public void SetNavigationService(INavigationService navigationService)
        {
            _navigationService = navigationService;
        }

        #endregion

        #region メニュー構造初期化

        /// <summary>
        /// メニュー構造を初期化します
        /// </summary>
        private void InitializeMenuStructure()
        {
            MenuItems.Clear();

            // ホームアイテム
            _homeMenuItem = new NavigationViewItem()
            {
                Content = LocalizationHelper.GetString("Home", "ホーム"),
                Icon = new SymbolIcon { Symbol = SymbolRegular.Home24 },
                Tag = "HOME"
            };
            _homeMenuItem.Click += (s, e) => NavigateToHome();
            MenuItems.Add(_homeMenuItem);

            // ピン留めグループ（展開可能）
            _pinnedGroup = new NavigationViewItem()
            {
                Content = LocalizationHelper.GetString("Pinned", "ピン留め"),
                Icon = new SymbolIcon { Symbol = SymbolRegular.Pin24 },
                Tag = "PINNED_GROUP",
                IsExpanded = true // デフォルトで展開
            };
            MenuItems.Add(_pinnedGroup);

            // ピン留めされたフォルダーを追加
            AddPinnedFolders();

            // ドライブグループ（展開可能）
            _drivesGroup = new NavigationViewItem()
            {
                Content = LocalizationHelper.GetString("Drives", "ドライブ"),
                Icon = new SymbolIcon { Symbol = SymbolRegular.HardDrive24 },
                Tag = "DRIVES_GROUP",
                IsExpanded = true // デフォルトで展開
            };
            MenuItems.Add(_drivesGroup);

            // ドライブは後で読み込む（プレースホルダーを追加）
            var drivesPlaceholder = new NavigationViewItem()
            {
                Content = LocalizationHelper.GetString("Loading", "読み込み中..."),
                IsEnabled = false,
                Tag = "DRIVES_PLACEHOLDER"
            };
            _drivesGroup.MenuItems.Add(drivesPlaceholder);

            // クラウドドライブグループ（展開可能）
            _cloudDrivesGroup = new NavigationViewItem()
            {
                Content = LocalizationHelper.GetString("CloudDrives", "クラウドドライブ"),
                Icon = new SymbolIcon { Symbol = SymbolRegular.Cloud24 },
                Tag = "CLOUD_DRIVES_GROUP",
                IsExpanded = true // デフォルトで展開
            };
            MenuItems.Add(_cloudDrivesGroup);

            // クラウドドライブは後で読み込む（プレースホルダーを追加）
            var cloudDrivesPlaceholder = new NavigationViewItem()
            {
                Content = LocalizationHelper.GetString("Loading", "読み込み中..."),
                IsEnabled = false,
                Tag = "CLOUD_DRIVES_PLACEHOLDER"
            };
            _cloudDrivesGroup.MenuItems.Add(cloudDrivesPlaceholder);

            // ネットワークアイテム
            var networkItem = new NavigationViewItem()
            {
                Content = LocalizationHelper.GetString("Network", "ネットワーク"),
                Icon = new SymbolIcon { Symbol = SymbolRegular.Globe24 },
                Tag = "NETWORK"
            };
            networkItem.Click += (s, e) => NavigateToPath("shell:NetworkPlacesFolder");
            MenuItems.Add(networkItem);
        }

        /// <summary>
        /// ピン留めされたフォルダーを追加します
        /// </summary>
        private void AddPinnedFolders()
        {
            if (_pinnedGroup == null)
                return;

            // 標準的なWindowsフォルダーを追加
            var pinnedFolders = new[]
            {
                new { Name = LocalizationHelper.GetString("Desktop", "デスクトップ"), Path = Environment.GetFolderPath(Environment.SpecialFolder.Desktop), Icon = SymbolRegular.Desktop24 },
                new { Name = LocalizationHelper.GetString("Downloads", "ダウンロード"), Path = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), "Downloads"), Icon = SymbolRegular.ArrowDownload24 },
                new { Name = LocalizationHelper.GetString("Documents", "ドキュメント"), Path = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), Icon = SymbolRegular.Document24 },
                new { Name = LocalizationHelper.GetString("Pictures", "ピクチャ"), Path = Environment.GetFolderPath(Environment.SpecialFolder.MyPictures), Icon = SymbolRegular.Image24 },
                new { Name = LocalizationHelper.GetString("Music", "ミュージック"), Path = Environment.GetFolderPath(Environment.SpecialFolder.MyMusic), Icon = SymbolRegular.MusicNote124 },
                new { Name = LocalizationHelper.GetString("Videos", "ビデオ"), Path = Environment.GetFolderPath(Environment.SpecialFolder.MyVideos), Icon = SymbolRegular.Video24 },
                new { Name = LocalizationHelper.GetString("RecycleBin", "ごみ箱"), Path = "shell:RecycleBinFolder", Icon = SymbolRegular.Delete24 }
            };

            foreach (var folder in pinnedFolders)
            {
                // パスが存在する場合のみ追加
                if (folder.Path.StartsWith("shell:", StringComparison.OrdinalIgnoreCase) || Directory.Exists(folder.Path))
                {
                    var item = new NavigationViewItem()
                    {
                        Content = folder.Name,
                        Icon = new SymbolIcon { Symbol = folder.Icon },
                        Tag = folder.Path
                    };
                    item.Click += (s, e) => NavigateToPath(folder.Path);
                    _pinnedGroup.MenuItems.Add(item);
                }
            }
        }

        /// <summary>
        /// ドライブを読み込みます
        /// </summary>
        private void LoadDrives()
        {
            if (_fileSystemService == null || _drivesGroup == null)
                return;

            // プレースホルダーを削除
            var placeholder = _drivesGroup.MenuItems.OfType<NavigationViewItem>().FirstOrDefault(item => item.Tag is string tag && tag == "DRIVES_PLACEHOLDER");
            if (placeholder != null)
            {
                _drivesGroup.MenuItems.Remove(placeholder);
            }

            try
            {
                var drives = _fileSystemService.GetDrives();
                var osDrive = new List<DriveInfoModel>();
                var otherDrives = new List<DriveInfoModel>();

                foreach (var drive in drives)
                {
                    try
                    {
                        var driveInfo = new DriveInfo(drive);
                        if (driveInfo.IsReady)
                        {
                            var driveLetter = drive.TrimEnd('\\');
                            var driveModel = new DriveInfoModel
                            {
                                Name = string.IsNullOrEmpty(driveInfo.VolumeLabel)
                                    ? LocalizationHelper.GetString("LocalDisk", new object[] { driveLetter })
                                    : $"{driveInfo.VolumeLabel} ({driveLetter})",
                                Path = driveInfo.RootDirectory.FullName,
                                VolumeLabel = driveInfo.VolumeLabel,
                                TotalSize = driveInfo.TotalSize,
                                FreeSpace = driveInfo.AvailableFreeSpace
                            };

                            // OSドライブ（通常はC:）とその他のドライブを分ける
                            if (drive.Equals("C:\\", StringComparison.OrdinalIgnoreCase))
                            {
                                osDrive.Add(driveModel);
                            }
                            else
                            {
                                otherDrives.Add(driveModel);
                            }
                        }
                    }
                    catch
                    {
                        // ドライブにアクセスできない場合はスキップ
                        continue;
                    }
                }

                // OSドライブを追加
                foreach (var drive in osDrive)
                {
                    var item = new NavigationViewItem()
                    {
                        Content = "OS (C:)",
                        Icon = new SymbolIcon { Symbol = SymbolRegular.HardDrive24 },
                        Tag = drive.Path
                    };
                    item.Click += (s, e) => NavigateToPath(drive.Path);
                    _drivesGroup.MenuItems.Add(item);
                }

                // その他のドライブを追加
                foreach (var drive in otherDrives)
                {
                    var item = new NavigationViewItem()
                    {
                        Content = drive.Name,
                        Icon = new SymbolIcon { Symbol = SymbolRegular.HardDrive24 },
                        Tag = drive.Path
                    };
                    item.Click += (s, e) => NavigateToPath(drive.Path);
                    _drivesGroup.MenuItems.Add(item);
                }
            }
            catch
            {
                // エラーハンドリング
            }
        }

        /// <summary>
        /// クラウドドライブを読み込みます
        /// </summary>
        private void LoadCloudDrives()
        {
            if (_cloudDrivesGroup == null)
                return;

            // プレースホルダーを削除
            var placeholder = _cloudDrivesGroup.MenuItems.OfType<NavigationViewItem>().FirstOrDefault(item => item.Tag is string tag && tag == "CLOUD_DRIVES_PLACEHOLDER");
            if (placeholder != null)
            {
                _cloudDrivesGroup.MenuItems.Remove(placeholder);
            }

            try
            {
                // OneDriveを検出
                var oneDrivePath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), "OneDrive");
                if (Directory.Exists(oneDrivePath))
                {
                    var oneDriveItem = new NavigationViewItem()
                    {
                        Content = "OneDrive",
                        Icon = new SymbolIcon { Symbol = SymbolRegular.Cloud24 },
                        Tag = oneDrivePath
                    };
                    oneDriveItem.Click += (s, e) => NavigateToPath(oneDrivePath);
                    _cloudDrivesGroup.MenuItems.Add(oneDriveItem);
                }

                // iCloud Photosを検出
                var iCloudPhotosPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), "Pictures", "iCloud Photos");
                if (Directory.Exists(iCloudPhotosPath))
                {
                    var iCloudItem = new NavigationViewItem()
                    {
                        Content = "iCloud Photos",
                        Icon = new SymbolIcon { Symbol = SymbolRegular.Cloud24 },
                        Tag = iCloudPhotosPath
                    };
                    iCloudItem.Click += (s, e) => NavigateToPath(iCloudPhotosPath);
                    _cloudDrivesGroup.MenuItems.Add(iCloudItem);
                }

                // Google Driveを検出（G:ドライブとしてマウントされている場合）
                var googleDrivePath = "G:\\";
                if (Directory.Exists(googleDrivePath))
                {
                    var googleDriveItem = new NavigationViewItem()
                    {
                        Content = "Google Drive",
                        Icon = new SymbolIcon { Symbol = SymbolRegular.Cloud24 },
                        Tag = googleDrivePath
                    };
                    googleDriveItem.Click += (s, e) => NavigateToPath(googleDrivePath);
                    _cloudDrivesGroup.MenuItems.Add(googleDriveItem);
                }
            }
            catch
            {
                // エラーハンドリング
            }
        }

        /// <summary>
        /// 指定されたパスにナビゲートします（アクティブなペインのタブを使用）
        /// </summary>
        /// <param name="path">ナビゲートするパス</param>
        private async void NavigateToPath(string path)
        {
            if (_navigationService != null)
            {
                _navigationService.Navigate(ExplorerPageType);
                
                var pathCopy = path;
                var app = _cachedApplication ?? (_cachedApplication = System.Windows.Application.Current);
                
                // UIスレッドでViewModelを取得してナビゲート
                if (app != null)
                {
                    await app.Dispatcher.InvokeAsync(async () =>
                    {
                        await NavigateToPathInternal(pathCopy);
                    }, System.Windows.Threading.DispatcherPriority.Loaded);
                }
            }
        }

        /// <summary>
        /// パスにナビゲートする内部処理
        /// </summary>
        /// <param name="path">ナビゲートするパス</param>
        private async Task NavigateToPathInternal(string path)
        {
            if (_cachedExplorerPageViewModel == null)
            {
                _cachedExplorerPageViewModel = App.Services.GetService(ExplorerPageViewModelType) as ViewModels.Pages.ExplorerPageViewModel;
            }
            
            if (_cachedExplorerPageViewModel != null)
            {
                // アクティブなペインのタブを取得
                Models.ExplorerTab? targetTab = GetOrCreateTargetTab(_cachedExplorerPageViewModel, path);
                
                // タブが存在する場合、パスにナビゲート（非同期）
                if (targetTab != null && targetTab.ViewModel != null)
                {
                    // IAsyncRelayCommandの場合はExecuteAsyncを使用、それ以外はExecuteを使用
                    if (targetTab.ViewModel.NavigateToPathCommand is IAsyncRelayCommand<string?> asyncCommand)
                    {
                        // 非同期で実行（awaitしてUIスレッドをブロックしない）
                        await asyncCommand.ExecuteAsync(path);
                    }
                    else
                    {
                        targetTab.ViewModel.NavigateToPathCommand.Execute(path);
                    }
                }
            }
        }

        /// <summary>
        /// ターゲットタブを取得または作成します
        /// </summary>
        /// <param name="viewModel">ExplorerPageViewModel</param>
        /// <param name="path">ナビゲートするパス</param>
        /// <returns>ターゲットタブ</returns>
        private Models.ExplorerTab? GetOrCreateTargetTab(ViewModels.Pages.ExplorerPageViewModel viewModel, string path)
        {
            Models.ExplorerTab? targetTab = null;
            
            // 分割ペインモードが有効な場合
            if (viewModel.IsSplitPaneEnabled)
            {
                var activePane = viewModel.ActivePane;
                
                // ActivePaneが未設定（-1）の場合は、左ペインをデフォルトとして使用
                if (activePane == -1)
                {
                    // 左ペインが存在する場合は左、存在しない場合は右
                    if (viewModel.SelectedLeftPaneTab != null)
                    {
                        targetTab = viewModel.SelectedLeftPaneTab;
                        viewModel.ActivePane = 0; // ActivePaneLeft
                    }
                    else if (viewModel.SelectedRightPaneTab != null)
                    {
                        targetTab = viewModel.SelectedRightPaneTab;
                        viewModel.ActivePane = 2; // ActivePaneRight
                    }
                }
                else
                {
                    // ActivePaneに基づいてタブを選択
                    targetTab = activePane == 0 
                        ? viewModel.SelectedLeftPaneTab 
                        : viewModel.SelectedRightPaneTab;
                }
            }
            else
            {
                // 分割ペインモードが無効な場合は、SelectedTabを使用
                targetTab = viewModel.SelectedTab;
            }
            
            // タブが存在しない場合は、新しいタブを作成
            if (targetTab == null)
            {
                targetTab = CreateNewTabForPath(viewModel, path);
            }
            
            return targetTab;
        }

        /// <summary>
        /// 指定されたパスの新しいタブを作成します
        /// </summary>
        /// <param name="viewModel">ExplorerPageViewModel</param>
        /// <param name="path">ナビゲートするパス</param>
        /// <returns>作成されたタブ</returns>
        private Models.ExplorerTab? CreateNewTabForPath(ViewModels.Pages.ExplorerPageViewModel viewModel, string path)
        {
            // 分割ペインモードが有効な場合
            if (viewModel.IsSplitPaneEnabled)
            {
                var activePane = viewModel.ActivePane;
                
                // ActivePaneが未設定の場合は、左ペインをデフォルト
                if (activePane == -1)
                {
                    activePane = 0; // ActivePaneLeft
                    viewModel.ActivePane = activePane;
                }
                
                // アクティブなペインに新しいタブを作成
                // CreateTabInternalを使用してタブを作成し、適切なコレクションに追加
                var newTab = viewModel.CreateTabInternal(path);
                if (activePane == 0)
                {
                    viewModel.LeftPaneTabs.Add(newTab);
                    viewModel.SelectedLeftPaneTab = newTab;
                    return newTab;
                }
                else
                {
                    viewModel.RightPaneTabs.Add(newTab);
                    viewModel.SelectedRightPaneTab = newTab;
                    return newTab;
                }
            }
            else
            {
                // 分割ペインモードが無効な場合は、通常のタブを作成
                var newTab = viewModel.CreateTabInternal(path);
                viewModel.Tabs.Add(newTab);
                viewModel.SelectedTab = newTab;
                return newTab;
            }
        }

        #endregion

        #region お気に入り管理

        /// <summary>
        /// お気に入りを読み込みます
        /// </summary>
        public void LoadFavorites()
        {
            if (_pinnedGroup == null)
                return;

            // FavoriteServiceから取得したお気に入りを取得
            var favorites = _favoriteService.GetFavorites();
            
            // 標準フォルダーのパスリスト（重複を防ぐため）
            var standardPaths = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                Environment.GetFolderPath(Environment.SpecialFolder.Desktop),
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), "Downloads"),
                Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),
                Environment.GetFolderPath(Environment.SpecialFolder.MyPictures),
                Environment.GetFolderPath(Environment.SpecialFolder.MyMusic),
                Environment.GetFolderPath(Environment.SpecialFolder.MyVideos),
                "shell:RecycleBinFolder"
            };

            // 既存のカスタムお気に入りアイテムを削除（標準フォルダー以外）
            var itemsToRemove = new List<NavigationViewItem>();
            foreach (NavigationViewItem item in _pinnedGroup.MenuItems)
            {
                if (item.Tag is string path && !standardPaths.Contains(path))
                {
                    itemsToRemove.Add(item);
                }
            }
            foreach (var item in itemsToRemove)
            {
                _pinnedGroup.MenuItems.Remove(item);
            }

            // カスタムお気に入りを追加（標準フォルダー以外で、存在するパスのみ）
            foreach (var favorite in favorites)
            {
                // 標準フォルダーは既に表示されているのでスキップ
                if (standardPaths.Contains(favorite.Path))
                    continue;

                // パスが存在する場合、またはshell:で始まる場合のみ追加
                if (favorite.Path.StartsWith("shell:", StringComparison.OrdinalIgnoreCase) || Directory.Exists(favorite.Path))
                {
                    // 既に追加されているかチェック
                    bool alreadyExists = false;
                    foreach (NavigationViewItem existingItem in _pinnedGroup.MenuItems)
                    {
                        if (existingItem.Tag is string existingPath && 
                            existingPath.Equals(favorite.Path, StringComparison.OrdinalIgnoreCase))
                        {
                            alreadyExists = true;
                            break;
                        }
                    }

                    if (!alreadyExists)
                    {
                        var item = CreateFavoriteNavigationItem(favorite);
                        // ごみ箱の後に追加（標準フォルダーの後）
                        _pinnedGroup.MenuItems.Add(item);
                    }
                }
            }
        }

        /// <summary>
        /// お気に入りからNavigationViewItemを作成します
        /// </summary>
        /// <param name="favorite">お気に入りアイテム</param>
        /// <returns>NavigationViewItem</returns>
        private NavigationViewItem CreateFavoriteNavigationItem(FavoriteItem favorite)
        {
            var item = new NavigationViewItem()
            {
                Content = favorite.Name,
                Icon = new SymbolIcon { Symbol = SymbolRegular.Folder24 },
                Tag = favorite.Path // パスをTagに保存
            };

            // クリックイベントを設定（ItemInvokedイベントが発火しない場合のフォールバック）
            item.Click += (s, e) =>
            {
                NavigateToFavorite(favorite.Path);
            };

            // コンテキストメニューを追加（右クリックで削除）
            var contextMenu = new System.Windows.Controls.ContextMenu();
            var deleteMenuItem = new System.Windows.Controls.MenuItem
            {
                Header = "削除",
                Icon = new SymbolIcon { Symbol = SymbolRegular.Delete24 }
            };
            deleteMenuItem.Click += (s, e) =>
            {
                RemoveFavoriteByPath(favorite.Path);
            };
            contextMenu.Items.Add(deleteMenuItem);
            item.ContextMenu = contextMenu;

            return item;
        }

        #endregion

        #region ナビゲーション

        /// <summary>
        /// ホームページにナビゲートします
        /// </summary>
        private void NavigateToHome()
        {
            // エクスプローラーページにナビゲート
            if (_navigationService != null)
            {
                _navigationService.Navigate(ExplorerPageType);
                
                // ページが読み込まれるのを待ってからホームページを表示
                // DispatcherPriority.Loadedを使用することで、レイアウトが完了してから実行される
                // Application.Currentをキャッシュ（パフォーマンス向上）
                var app = _cachedApplication ?? (_cachedApplication = System.Windows.Application.Current);
                app?.Dispatcher.BeginInvoke(new System.Action(() =>
                {
                    // ViewModelをキャッシュから取得（なければ取得してキャッシュ）
                    if (_cachedExplorerPageViewModel == null)
                    {
                        _cachedExplorerPageViewModel = App.Services.GetService(ExplorerPageViewModelType) as ViewModels.Pages.ExplorerPageViewModel;
                    }
                    
                    if (_cachedExplorerPageViewModel != null)
                    {
                        // 分割ペインモードを考慮してホームにナビゲート
                        if (_cachedExplorerPageViewModel.NavigateToHomeInActivePaneCommand?.CanExecute(null) == true)
                        {
                            _cachedExplorerPageViewModel.NavigateToHomeInActivePaneCommand.Execute(null);
                        }
                    }
                }), System.Windows.Threading.DispatcherPriority.Loaded);
            }
        }

        /// <summary>
        /// お気に入りのパスにナビゲートします
        /// </summary>
        /// <param name="path">ナビゲートするパス</param>
        private async void NavigateToFavorite(string path)
        {
            // NavigateToPathと同じロジックを使用（分割ペインモードを考慮）
            NavigateToPath(path);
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
            _favoriteService.AddFavorite(name, path);
            LoadFavorites();
        }

        /// <summary>
        /// お気に入りを削除します
        /// </summary>
        /// <param name="id">削除するお気に入りのID</param>
        public void RemoveFavorite(string id)
        {
            _favoriteService.RemoveFavorite(id);
            LoadFavorites();
        }

        /// <summary>
        /// パスでお気に入りを削除します
        /// </summary>
        /// <param name="path">削除するお気に入りのパス</param>
        private void RemoveFavoriteByPath(string path)
        {
            _favoriteService.RemoveFavoriteByPath(path);
            LoadFavorites();
        }

        #endregion

        #region グループ管理

        /// <summary>
        /// すべてのグループを展開します
        /// </summary>
        public void ExpandAllGroups()
        {
            if (_pinnedGroup != null)
            {
                _pinnedGroup.IsExpanded = true;
            }
            if (_drivesGroup != null)
            {
                _drivesGroup.IsExpanded = true;
            }
            if (_cloudDrivesGroup != null)
            {
                _cloudDrivesGroup.IsExpanded = true;
            }
        }

        #endregion

        #region その他のプロパティ

        [ObservableProperty]
        private ObservableCollection<object> _footerMenuItems = new()
        {
            new NavigationViewItem()
            {
                Content = LocalizationHelper.GetString("Settings", "設定"),
                Icon = new SymbolIcon { Symbol = SymbolRegular.Settings24 },
                Tag = "SETTINGS" // 設定ページを識別するためのTag
            }
        };

        [ObservableProperty]
        private ObservableCollection<System.Windows.Controls.MenuItem> _trayMenuItems = new()
        {
            new System.Windows.Controls.MenuItem { Header = "Home", Tag = "tray_home" }
        };

        #endregion
    }
}

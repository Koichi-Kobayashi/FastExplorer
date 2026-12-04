using FastExplorer.Data;
using FastExplorer.Controls;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;
using FluentIcons.Common;
using System.Collections.ObjectModel;
using System.IO;
using System.Windows.Media;
using System.Windows.Threading;
using Wpf.Ui;
using Wpf.Ui.Controls;

namespace FastExplorer.ViewModels.Windows;

/// <summary>
/// メインウィンドウのViewModel。
/// 意図：MainWindow の背後でナビゲーションメニュー（お気に入り・ドライブ・タグ等）・ステータスバー・アプリタイトルを管理する。
/// 必要性：FavoriteService からお気に入りを読み込み、メニュー構造を構築する。ExplorerPageViewModel のステータス更新をステータスバーに反映する。
/// </summary>
public partial class MainWindowViewModel : ObservableObject
{
    #region フィールド

    private readonly FavoriteService _favoriteService;
    private readonly FileSystemService? _fileSystemService;
    private readonly TagDatabaseService _tagDatabase;
    private int _tagLoadRevision;
    private bool _tagDatabaseInitialized;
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
    private NavigationViewItem? _tagsGroup;
    
    // Application.Currentをキャッシュ（パフォーマンス向上）
    private static System.Windows.Application? _cachedApplication;

    // ウィンドウ再アクティブ化時のホーム再読込を間引く（Activatedは連続で発火することがある）
    private long _lastHomeRefreshTick;

    #endregion

    internal FavoriteService Favorites => _favoriteService;
    internal event Action<NavigationViewItem>? FavoritesRequested;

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
    /// <see cref="MainWindowViewModel"/>クラスの新しいインスタンスを初期化します。
    /// 意図：FavoriteService・FileSystemService を受け取り、InitializeMenuStructure でメニューを構築する。
    /// 必要性：ドライブ・タグ等は Background 優先度で遅延読み込みし、起動直後の UI 応答性を保つ。TagChangeNotifier を購読してタグ一覧を更新する。
    /// </summary>
    /// <param name="favoriteService">お気に入りサービス</param>
    /// <param name="fileSystemService">ファイルシステムサービス</param>
    public MainWindowViewModel(FavoriteService favoriteService, FileSystemService? fileSystemService = null, TagDatabaseService? tagDatabase = null)
    {
        _favoriteService = favoriteService;
        _fileSystemService = fileSystemService;
        _tagDatabase = tagDatabase ?? new();
        
        // 起動時の高速化のため、基本的なメニュー構造のみ先に追加
        InitializeMenuStructure();
        
        RefreshPinnedFavorites();
        _favoriteService.FavoritesChanged += (_, _) => RefreshPinnedFavorites();
        
        // ドライブやクラウドドライブの読み込みはBackground優先度で遅延実行
        var app = _cachedApplication ?? (_cachedApplication = System.Windows.Application.Current);
        app?.Dispatcher.BeginInvoke(new System.Action(() =>
        {
            _ = LoadTagsAsync();
            _ = LoadDrivesAsync();
            _ = LoadCloudDrivesAsync();
        }), System.Windows.Threading.DispatcherPriority.Background);

        // タグキー（tag_keys）変更通知で、ナビのタグ一覧も更新
        TagChangeNotifier.TagsChanged -= TagChangeNotifier_TagsChanged;
        TagChangeNotifier.TagsChanged += TagChangeNotifier_TagsChanged;
    }

    private void TagChangeNotifier_TagsChanged(object? sender, EventArgs e)
    {
        var app = _cachedApplication ?? (_cachedApplication = System.Windows.Application.Current);
        app?.Dispatcher.BeginInvoke(new System.Action(() =>
        {
            _ = LoadTagsAsync();
        }), DispatcherPriority.Background);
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

        var favoritesItem = new NavigationViewItem
        {
            Content = LocalizationHelper.GetString("Favorites", "Favorites"),
            Icon = new SymbolIcon { Symbol = SymbolRegular.Star24 }
        };
        favoritesItem.Click += (_, _) => FavoritesRequested?.Invoke(favoritesItem);
        MenuItems.Add(favoritesItem);

        // ピン留めグループ（展開可能）
        _pinnedGroup = new NavigationViewItem()
        {
            Content = LocalizationHelper.GetString("Pinned", "ピン留め"),
            Icon = new SymbolIcon { Symbol = SymbolRegular.Pin24 },
            Tag = "PINNED_GROUP",
            IsExpanded = true // デフォルトで展開
        };
        MenuItems.Add(_pinnedGroup);

        // ドライブグループ（展開可能）
        _drivesGroup = new NavigationViewItem()
        {
            Content = LocalizationHelper.GetString("Drives", "ドライブ"),
            Icon = new FluentIconElement
            {
                Icon = FluentIcons.Common.Icon.HardDrive,
                IconVariant = IconVariant.Regular,
                FontSize = 20
            },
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

        // タググループ（展開可能）
        // NOTE: Tag を string にすると MainWindow 側の ItemInvoked ロジックに拾われる可能性があるため、Tag は null にしておく
        _tagsGroup = new NavigationViewItem()
        {
            Content = LocalizationHelper.GetString("Tags", "タグ"),
            Icon = new FluentIconElement
            {
                Icon = FluentIcons.Common.Icon.Tag,
                IconVariant = IconVariant.Regular,
                FontSize = 20
            },
            Tag = null,
            IsExpanded = true
        };
        MenuItems.Add(_tagsGroup);

        // タグは後で読み込む（プレースホルダーを追加）
        var tagsPlaceholder = new NavigationViewItem()
        {
            Content = LocalizationHelper.GetString("Loading", "読み込み中..."),
            IsEnabled = false,
            Tag = "TAGS_PLACEHOLDER"
        };
        _tagsGroup.MenuItems.Add(tagsPlaceholder);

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
            Tag = NetworkBrowserService.RootPath
        };
        // Path-only items need Click on the supported WPF-UI versions (no TargetPageType).
        networkItem.Click += (s, e) => NavigateToPathInActivePane(NetworkBrowserService.RootPath);
        MenuItems.Add(networkItem);
    }

    /// <summary>
    /// 登録済みのタグキー一覧を読み込み、ナビゲーションメニューへ反映します。
    /// </summary>
    private async Task LoadTagsAsync(CancellationToken cancellationToken = default)
    {
        var group = _tagsGroup;
        var app = _cachedApplication ?? (_cachedApplication = System.Windows.Application.Current);
        if (group == null || app == null) return;
        int revision = Interlocked.Increment(ref _tagLoadRevision);
        bool IsCurrent() => revision == Volatile.Read(ref _tagLoadRevision) && !cancellationToken.IsCancellationRequested && !app.Dispatcher.HasShutdownStarted;
        try
        {
            // 起動時のDB作成もSQLiteのロック待ちもUI側では実行しない。
            if (!_tagDatabaseInitialized)
            {
                await _tagDatabase.EnsureAsync(cancellationToken);
                _tagDatabaseInitialized = true;
            }
            var keys = await _tagDatabase.ReadAsync((conn, ct) => TagKeysRepository.GetAllTagKeysAsync(conn, null, ct),
                (IReadOnlyList<TagKeyDto>)Array.Empty<TagKeyDto>(), cancellationToken);
            int index = 0;
            bool first = true;
            do
            {
                bool current = await app.Dispatcher.InvokeAsync(() =>
                {
                    if (!IsCurrent()) return false;
                    if (first) { group.MenuItems.Clear(); first = false; }
                    if (keys.Count == 0)
                    {
                        AddEmptyTagItem(group);
                        return true;
                    }
                    var timer = System.Diagnostics.Stopwatch.StartNew();
                    int end = Math.Min(index + 32, keys.Count);
                    do
                    {
                        var tag = keys[index++];
                        var path = $"tag:{tag.key}";
                        var item = new NavigationViewItem
                        {
                            Content = tag.displayName,
                            Icon = new FluentIconElement
                            {
                                Icon = FluentIcons.Common.Icon.Tag, IconVariant = IconVariant.Filled,
                                FontSize = 20, Foreground = CreateTagBrush(tag.color)
                            },
                            Tag = path
                        };
                        item.Click += (_, _) => NavigateToPathInActivePane(path);
                        group.MenuItems.Add(item);
                    } while (index < end && timer.ElapsedMilliseconds < 8);
                    return true;
                }, DispatcherPriority.Background);
                if (!current) return;
            } while (index < keys.Count);
        }
        catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested) { }
        catch
        {
            _tagDatabaseInitialized = false;
            if (app.Dispatcher.HasShutdownStarted) return;
            await app.Dispatcher.InvokeAsync(() =>
            {
                if (!IsCurrent()) return;
                group.MenuItems.Clear();
                AddEmptyTagItem(group);
            }, DispatcherPriority.Background);
        }
    }

    private static void AddEmptyTagItem(NavigationViewItem group)
    {
        group.MenuItems.Add(new NavigationViewItem
        {
            Content = LocalizationHelper.GetString("NoTags", "タグなし"),
            IsEnabled = false, Tag = "TAGS_EMPTY"
        });
    }

    private static Brush CreateTagBrush(string? colorHex)
    {
        SolidColorBrush? brush = null;
        try
        {
            if (!string.IsNullOrWhiteSpace(colorHex))
            {
                var obj = ColorConverter.ConvertFromString(colorHex);
                if (obj is Color c)
                {
                    brush = new SolidColorBrush(c);
                    brush.Freeze();
                }
            }
        }
        catch
        {
            // フォールバック（テーマ既定の色）
        }

        return (Brush)(brush ?? Brushes.DodgerBlue);
    }

    /// <summary>
    /// ドライブを読み込みます
    /// </summary>
    private async Task LoadDrivesAsync()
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
            var driveItems = await Task.Run(() =>
            {
                var result = new List<(string Name, string Path, bool IsOsDrive)>();
                var drives = _fileSystemService.GetDrives();

                foreach (var drive in drives)
                {
                    try
                    {
                        var driveInfo = new DriveInfo(drive);
                        if (!driveInfo.IsReady)
                        {
                            continue;
                        }

                        var driveLetter = drive.TrimEnd('\\');
                        var name = string.IsNullOrEmpty(driveInfo.VolumeLabel)
                            ? LocalizationHelper.GetString("LocalDisk", new object[] { driveLetter })
                            : $"{driveInfo.VolumeLabel} ({driveLetter})";
                        result.Add((name, driveInfo.RootDirectory.FullName, drive.Equals("C:\\", StringComparison.OrdinalIgnoreCase)));
                    }
                    catch
                    {
                        // ドライブにアクセスできない場合はスキップ
                    }
                }

                return result;
            }).ConfigureAwait(false);

            var app = _cachedApplication ?? (_cachedApplication = System.Windows.Application.Current);
            app?.Dispatcher.Invoke(() =>
            {
                if (_drivesGroup == null)
                {
                    return;
                }

                foreach (var drive in driveItems.Where(x => x.IsOsDrive))
                {
                    var item = new NavigationViewItem()
                    {
                        Content = "OS (C:)",
                        Icon = new SymbolIcon { Symbol = SymbolRegular.HardDrive24 },
                        Tag = drive.Path
                    };
                    item.Click += (s, e) => NavigateToPathInActivePane(drive.Path);
                    _drivesGroup.MenuItems.Add(item);
                }

                foreach (var drive in driveItems.Where(x => !x.IsOsDrive))
                {
                    var item = new NavigationViewItem()
                    {
                        Content = drive.Name,
                        Icon = new SymbolIcon { Symbol = SymbolRegular.HardDrive24 },
                        Tag = drive.Path
                    };
                    item.Click += (s, e) => NavigateToPathInActivePane(drive.Path);
                    _drivesGroup.MenuItems.Add(item);
                }
            });
        }
        catch
        {
            // エラーハンドリング
        }
    }

    /// <summary>
    /// クラウドドライブを読み込みます
    /// </summary>
    private async Task LoadCloudDrivesAsync()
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
            var oneDriveFolders = await OneDriveRoots.GetAsync().ConfigureAwait(false);
            var cloudDriveItems = await Task.Run(() =>
            {
                var result = new List<(string Name, string Path)>();
                result.AddRange(oneDriveFolders);

                var iCloudPhotosPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), "Pictures", "iCloud Photos");
                if (Directory.Exists(iCloudPhotosPath))
                {
                    result.Add(("iCloud Photos", iCloudPhotosPath));
                }

                var googleDrivePath = "G:\\";
                if (Directory.Exists(googleDrivePath))
                {
                    result.Add(("Google Drive", googleDrivePath));
                }

                return result;
            }).ConfigureAwait(false);

            var app = _cachedApplication ?? (_cachedApplication = System.Windows.Application.Current);
            app?.Dispatcher.Invoke(() =>
            {
                if (_cloudDrivesGroup == null)
                {
                    return;
                }

                foreach (var cloudDrive in cloudDriveItems)
                {
                    var cloudDrivePath = cloudDrive.Path;
                    var item = new NavigationViewItem()
                    {
                        Content = cloudDrive.Name,
                        Icon = new SymbolIcon { Symbol = SymbolRegular.Cloud24 },
                        Tag = cloudDrivePath
                    };
                    item.Click += (s, e) => NavigateToPathInActivePane(cloudDrivePath);
                    _cloudDrivesGroup.MenuItems.Add(item);
                }
            });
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
    /// <summary>
    /// 指定されたパスにナビゲートします（分割ペインの場合はアクティブなペインのタブを使用）
    /// </summary>
    /// <param name="path">ナビゲートするパス</param>
    public void NavigateToPathInActivePane(string path) => NavigateToPathInActivePane(path, reportError: false);

    private async void NavigateToPathInActivePane(string path, bool reportError, bool openInNewTab = false)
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
                    await NavigateToPathInternal(pathCopy, reportError, openInNewTab);
                }, System.Windows.Threading.DispatcherPriority.Loaded).Task.Unwrap();
            }
        }
    }

    /// <summary>
    /// パスにナビゲートする内部処理
    /// </summary>
    /// <param name="path">ナビゲートするパス</param>
    private async Task NavigateToPathInternal(string path, bool reportError, bool openInNewTab)
    {
        if (_cachedExplorerPageViewModel == null)
        {
            _cachedExplorerPageViewModel = App.Services.GetService(ExplorerPageViewModelType) as ViewModels.Pages.ExplorerPageViewModel;
        }
        
        if (_cachedExplorerPageViewModel != null)
        {
            if (openInNewTab)
            {
                var (opened, errorReported) = await _cachedExplorerPageViewModel.TryOpenFavoriteInNewTabAsync(path);
                if (!opened && !errorReported) await ShowFavoritePathErrorAsync(path);
                return;
            }

            // アクティブなペインのタブを取得
            var targetTab = GetOrCreateTargetTab(_cachedExplorerPageViewModel, path);
            
            // タブが存在する場合、パスにナビゲート
            if (targetTab != null && targetTab.ViewModel != null)
            {
                bool success = await targetTab.ViewModel.TryNavigateToPathAsync(path);
                if (reportError && !success && !targetTab.ViewModel.NavigationErrorReported)
                    await ShowFavoritePathErrorAsync(path);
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
            var newTab = viewModel.CreateTabInternal(skipInitialNavigation: true);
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
            var newTab = viewModel.CreateTabInternal(skipInitialNavigation: true);
            viewModel.Tabs.Add(newTab);
            viewModel.SelectedTab = newTab;
            return newTab;
        }
    }

    #endregion

    #region お気に入り管理

    private void RefreshPinnedFavorites()
    {
        if (_pinnedGroup == null) return;

        var favorites = _favoriteService.GetFavorites().Where(item => item.IsPinned).ToArray();
        var paths = favorites.Select(item => item.Path).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var items = _pinnedGroup.MenuItems;
        for (int index = items.Count - 1; index >= 0; index--)
        {
            if (items[index] is NavigationViewItem { Tag: string path } && !paths.Contains(path))
                items.RemoveAt(index);
        }

        // 登録順で差分を挿入し、残る項目のインスタンスと展開状態を保つ。
        for (int index = 0; index < favorites.Length; index++)
        {
            var favorite = favorites[index];
            if (index == items.Count || !Equals(((NavigationViewItem)items[index]!).Tag, favorite.Path))
                items.Insert(index, CreateFavoriteNavigationItem(favorite));
        }
    }

    private NavigationViewItem CreateFavoriteNavigationItem(FavoriteItem favorite)
    {
        var item = new NavigationViewItem
        {
            Content = favorite.DisplayName,
            Icon = new SymbolIcon { Symbol = SymbolRegular.Folder24 },
            Tag = favorite.Path,
            ToolTip = favorite.Path
        };
        item.Click += (_, _) => NavigateToFavorite(favorite.Path);

        // ピン留め一覧を先に表示できるよう、個々の右クリック項目は使うときに作る。
        var contextMenu = new System.Windows.Controls.ContextMenu();
        item.ContextMenu = contextMenu;
        item.ContextMenuOpening += PopulateMenu;
        return item;

        void PopulateMenu(object sender, System.Windows.Controls.ContextMenuEventArgs args)
        {
            item.ContextMenuOpening -= PopulateMenu;
            PopulateFavoriteContextMenu(contextMenu, favorite);
        }
    }

    private void PopulateFavoriteContextMenu(System.Windows.Controls.ContextMenu contextMenu, FavoriteItem favorite)
    {
        var unpin = new System.Windows.Controls.MenuItem
        {
            Header = LocalizationHelper.GetString("UnpinFavorite", "Unpin from sidebar"),
            Icon = new SymbolIcon { Symbol = SymbolRegular.PinOff24 }
        };
        unpin.Click += (_, _) => _favoriteService.SetPinned(favorite.Id, false);
        var openInNewTab = new System.Windows.Controls.MenuItem
        {
            Header = LocalizationHelper.GetString("OpenFavoriteInNewTab", "Open in new tab")
        };
        openInNewTab.Click += (_, _) => OpenFavoriteInNewTab(favorite.Path);
        var remove = new System.Windows.Controls.MenuItem
        {
            Header = LocalizationHelper.GetString("RemoveFavorite", "Remove from favorites"),
            Icon = new SymbolIcon { Symbol = SymbolRegular.Delete24 }
        };
        remove.Click += (_, _) => _favoriteService.RemoveFavorite(favorite.Id);
        contextMenu.Items.Add(openInNewTab);
        contextMenu.Items.Add(unpin);
        contextMenu.Items.Add(remove);
    }

    #endregion

    #region ナビゲーション

    /// <summary>
    /// メインウィンドウがアクティブ化されたときに呼び出します。
    /// ホーム画面表示中のタブについて、ドライブ情報などを再取得します。
    /// </summary>
    public void OnMainWindowActivated()
    {
        // Activated が短時間に連続発火するケースがあるため、最低限の間引き
        var now = Environment.TickCount64;
        var last = System.Threading.Interlocked.Read(ref _lastHomeRefreshTick);
        if (now - last < 750)
            return;
        System.Threading.Interlocked.Exchange(ref _lastHomeRefreshTick, now);

        // ExplorerPageViewModel を取得（キャッシュ優先）
        if (_cachedExplorerPageViewModel == null)
        {
            _cachedExplorerPageViewModel = App.Services.GetService(ExplorerPageViewModelType) as ViewModels.Pages.ExplorerPageViewModel;
        }

        var explorerPageViewModel = _cachedExplorerPageViewModel;
        if (explorerPageViewModel == null)
            return;

        try
        {
            // 分割ペイン/単一ペイン両対応で、ホーム表示中タブのみ再読込
            RefreshHomeIfNeeded(explorerPageViewModel.SelectedTab?.ViewModel);
            RefreshHomeIfNeeded(explorerPageViewModel.SelectedLeftPaneTab?.ViewModel);
            RefreshHomeIfNeeded(explorerPageViewModel.SelectedRightPaneTab?.ViewModel);
        }
        catch
        {
            // ここで例外が上がっても UI を落とさない
        }

        static void RefreshHomeIfNeeded(ViewModels.Pages.ExplorerViewModel? viewModel)
        {
            if (viewModel?.IsHomePage == true)
                viewModel.RefreshHomePageDataOnActivated();
        }
    }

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

    internal void NavigateToFavorite(string path) => NavigateToPathInActivePane(path, reportError: true);

    internal void OpenFavoriteInNewTab(string path) =>
        NavigateToPathInActivePane(path, reportError: true, openInNewTab: true);

    private static async Task ShowFavoritePathErrorAsync(string path)
    {
        var dialog = new Wpf.Ui.Controls.MessageBox
        {
            Title = LocalizationHelper.GetString("Error", "Error"),
            Content = LocalizationHelper.GetString("PathNotFoundError", "The specified path was not found.\n{0}", path),
            PrimaryButtonText = LocalizationHelper.GetString("OK", "OK")
        };
        await dialog.ShowCenteredAsync();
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
        if (_tagsGroup != null)
        {
            _tagsGroup.IsExpanded = true;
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

    /// <summary>
    /// 閉じたナビゲーションに子項目の高さが残らないよう、すべてのグループを折りたたみます。
    /// </summary>
    public void CollapseAllGroups()
    {
        if (_pinnedGroup != null) _pinnedGroup.IsExpanded = false;
        if (_tagsGroup != null) _tagsGroup.IsExpanded = false;
        if (_drivesGroup != null) _drivesGroup.IsExpanded = false;
        if (_cloudDrivesGroup != null) _cloudDrivesGroup.IsExpanded = false;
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

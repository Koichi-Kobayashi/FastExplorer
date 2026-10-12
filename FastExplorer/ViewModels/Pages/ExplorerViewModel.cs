using Cysharp.Text;
using FastExplorer.Data;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.Views.Windows;
using Microsoft.Data.Sqlite;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using Wpf.Ui.Abstractions.Controls;
using Wpf.Ui.Controls;
using System.Threading;
using MessageBox = Wpf.Ui.Controls.MessageBox;
using MessageBoxResult = Wpf.Ui.Controls.MessageBoxResult;
using ViewMode = FastExplorer.Models.ViewMode;

namespace FastExplorer.ViewModels.Pages
{
    /// <summary>
    /// エクスプローラーページのViewModel。
    /// 意図：1 タブ分のフォルダ一覧・ナビゲーション・プレビュー・ホーム・ごみ箱等の状態を管理する。ExplorerPageViewModel の各タブがこれを持つ。
    /// 必要性：ExplorerPage と FileSystemService の間に立ち、ナビゲーション履歴・FileSystemWatcher・ソート・フィルター等を担当する。
    /// </summary>
    public partial class ExplorerViewModel : ObservableObject, INavigationAware
    {
        #region フィールド

        private readonly FileSystemService _fileSystemService;
        private readonly FavoriteService? _favoriteService;
        private readonly WindowSettingsService? _windowSettingsService;
        private bool _isInitialized = false;
        private bool _isQuickAccessRestored = false;
        private readonly Stack<string> _backHistory = new();
        private readonly Stack<string> _forwardHistory = new();
        private bool _isNavigating = false;
        private volatile bool _isClosed;
        private readonly List<FileSystemItem> _recentFiles = new();
        private readonly Dictionary<string, QuickAccessFolderUsage> _quickAccessFolderUsages = new(StringComparer.OrdinalIgnoreCase);
        private CancellationTokenSource? _navigationCancellationTokenSource;
        
        // 非同期処理の最適化（Dispatcherのキャッシュ）
        private System.Windows.Threading.Dispatcher? _cachedDispatcher;

        // ローディング表示の遅延制御（短い処理で ProgressRing が点滅しないようにする）
        private int _loadingIndicatorNonce = 0;

        // タグ色ブラシのキャッシュ（一覧のタグアイコン用）
        private readonly System.Collections.Concurrent.ConcurrentDictionary<string, SolidColorBrush> _tagBrushCache = new(StringComparer.OrdinalIgnoreCase);
        
        // 文字列定数（メモリ割り当てを削減）
        private const string ShellPrefix = "shell:";
        private const string TagPrefix = "tag:";
        
        // FileSystemWatcher関連
        private FileSystemWatcher? _fileSystemWatcher;
        private System.Windows.Threading.DispatcherTimer? _refreshTimer;
        private bool _refreshPending = false;
        private bool _isRenaming = false; // リネーム処理中フラグ（FileSystemWatcherの更新を一時的に無効化するため）
        private bool _isBulkUpdatingItems = false; // Items一括更新中フラグ（ApplyFilter連打を抑止してちらつきを減らす）
        
        // プログレスリング表示制御
        private bool _showProgressRing = true;

        // クリップボード操作用の定数
        private const string FastExplorerClipboardFormat = "FastExplorer.FileOperation";
        private const string FastExplorerCutFormat = "FastExplorer.CutOperation";

        // 検索・フィルター関連
        private CollectionViewSource? _itemsViewSource;

        // プレビュー関連の最適化
        private static readonly HashSet<string> ImageExtensions = new(StringComparer.OrdinalIgnoreCase)
        {
            ".jpg", ".jpeg", ".png", ".gif", ".bmp", ".ico", ".webp", ".svg", ".tiff", ".tif"
        };

        private static readonly HashSet<string> TextExtensions = new(StringComparer.OrdinalIgnoreCase)
        {
            ".txt", ".log", ".json", ".xml", ".csv", ".md", ".cs", ".cpp", ".h", ".hpp", ".js", ".ts", ".html", ".css", ".py", ".java", ".rb", ".php", ".sh", ".bat", ".ps1", ".yml", ".yaml", ".ini", ".cfg", ".conf"
        };

        private string? _lastPreviewedFilePath = null;
        private CancellationTokenSource? _previewCancellationTokenSource;


        #endregion

        #region プロパティ

        /// <summary>
        /// 現在表示しているファイルシステムアイテムのコレクション
        /// </summary>
        [ObservableProperty]
        private ObservableCollection<FileSystemItem> _items = new();

        [ObservableProperty]
        private bool _showHiddenFiles = true;

        partial void OnShowHiddenFilesChanged(bool value) => ApplyFilter();

        [RelayCommand]
        private void ToggleHiddenFiles() => ShowHiddenFiles = !ShowHiddenFiles;

        /// <summary>
        /// 現在表示しているパス
        /// </summary>
        [ObservableProperty]
        private string _currentPath = string.Empty;

        /// <summary>
        /// タグ（tag:）の仮想パス表示中かどうか
        /// </summary>
        [ObservableProperty]
        private bool _isTagView;

        /// <summary>
        /// ごみ箱（shell:RecycleBinFolder）表示中かどうか
        /// </summary>
        [ObservableProperty]
        private bool _isRecycleBinView;

        /// <summary>
        /// ダウンロードフォルダー表示中かどうか（更新日時ソート時にフォルダー優先を無効化）
        /// </summary>
        [ObservableProperty]
        private bool _isDownloadsView;

        /// <summary>
        /// 現在の一覧から指定アイテムを取り除きます（ごみ箱の即時反映用）。
        /// 意図：ごみ箱でアイテムを完全削除した直後に、まだ FileSystemWatcher の通知が届く前に一覧から取り除く。
        /// 必要性：FileSystemWatcher は即座に反応しないことがあり、ユーザーが削除を実行したらすぐに一覧から消すと体験が良くなる。
        /// </summary>
        public void RemoveItemsFromView(IEnumerable<FileSystemItem> items)
        {
            if (items == null)
                return;

            foreach (var item in items.ToList())
            {
                if (item == null)
                    continue;
                Items.Remove(item);
            }
        }
        
        /// <summary>
        /// CurrentPathが変更されたときに呼び出されます
        /// </summary>
        partial void OnCurrentPathChanged(string value)
        {
            // FileSystemWatcherを更新
            UpdateFileSystemWatcher(value);
        }

        public void UpdatePathsAfterRename(string oldPath, string newPath)
        {
            oldPath = Path.TrimEndingDirectorySeparator(oldPath);
            newPath = Path.TrimEndingDirectorySeparator(newPath);
            string ReplacePath(string path) =>
                path.Equals(oldPath, StringComparison.OrdinalIgnoreCase) ||
                path.StartsWith(oldPath + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase)
                    ? newPath + path.Substring(oldPath.Length) : path;

            foreach (var item in Items.Concat(SelectedItems).Concat(SelectedItem == null
                         ? Enumerable.Empty<FileSystemItem>() : new[] { SelectedItem }).Distinct())
                item.FullPath = ReplacePath(item.FullPath);
            foreach (var history in new[] { _backHistory, _forwardHistory })
            {
                var paths = history.Reverse().Select(ReplacePath).ToArray();
                history.Clear();
                foreach (var path in paths) history.Push(path);
            }
            CurrentPath = ReplacePath(CurrentPath);
            FilteredItemsView?.Refresh();
            if (IsPreviewPaneVisible) UpdatePreview();
        }

        /// <summary>
        /// 選択されているアイテム
        /// </summary>
        [ObservableProperty]
        private FileSystemItem? _selectedItem;

        /// <summary>
        /// SelectedItemが変更されたときに呼び出されます
        /// </summary>
        partial void OnSelectedItemChanged(FileSystemItem? value)
        {
            RefreshStatusBar();
            if (IsPreviewPaneVisible)
            {
                UpdatePreview();
            }
        }

        /// <summary>
        /// 選択されているアイテムのコレクション（複数選択用）
        /// </summary>
        [ObservableProperty]
        private ObservableCollection<FileSystemItem> _selectedItems = new();

        /// <summary>
        /// SelectedItemsが変更されたときに呼び出されます
        /// </summary>
        partial void OnSelectedItemsChanging(ObservableCollection<FileSystemItem> value)
        {
            _selectedItems.CollectionChanged -= OnSelectedItemsCollectionChanged;
        }

        partial void OnSelectedItemsChanged(ObservableCollection<FileSystemItem> value)
        {
            value.CollectionChanged += OnSelectedItemsCollectionChanged;
            RefreshStatusBar();
            if (IsPreviewPaneVisible)
            {
                UpdatePreview();
            }
        }

        private void OnSelectedItemsCollectionChanged(object? sender, System.Collections.Specialized.NotifyCollectionChangedEventArgs e)
        {
            RefreshStatusBar();
            if (IsPreviewPaneVisible) UpdatePreview();
        }

        /// <summary>
        /// プレビューペインを表示するかどうか
        /// </summary>
        [ObservableProperty]
        private bool _isPreviewPaneVisible = false;

        /// <summary>
        /// プレビュー対象のアイテム
        /// </summary>
        [ObservableProperty]
        private FileSystemItem? _previewItem;

        /// <summary>
        /// プレビューコンテンツ（画像）
        /// </summary>
        [ObservableProperty]
        private BitmapImage? _previewImage;

        /// <summary>
        /// プレビューテキストコンテンツ
        /// </summary>
        [ObservableProperty]
        private string _previewText = string.Empty;

        /// <summary>
        /// プレビュータイプ（Image, Text, None）
        /// </summary>
        [ObservableProperty]
        private PreviewType _previewType = PreviewType.None;

        /// <summary>
        /// 読み込み中かどうかを示す値
        /// </summary>
        [ObservableProperty]
        private bool _isLoading;

        /// <summary>
        /// ピン留めされたフォルダーのコレクション
        /// </summary>
        [ObservableProperty]
        private ObservableCollection<FavoriteItem> _pinnedFolders = new();

        /// <summary>
        /// ドライブ情報のコレクション
        /// </summary>
        [ObservableProperty]
        private ObservableCollection<DriveInfoModel> _drives = new();

        /// <summary>
        /// 最近使用したファイルのコレクション
        /// </summary>
        [ObservableProperty]
        private ObservableCollection<FileSystemItem> _recentFilesList = new();

        /// <summary>
        /// 最近使用したフォルダーのコレクション
        /// </summary>
        [ObservableProperty]
        private ObservableCollection<FavoriteItem> _recentFoldersList = new();

        /// <summary>
        /// ホームページを表示するかどうか
        /// </summary>
        [ObservableProperty]
        private bool _isHomePage = true;

        /// <summary>
        /// ホームの「ネットワークの場所」ウィジェットを表示するかどうか
        /// </summary>
        [ObservableProperty]
        private bool _isNetworkPlacesWidgetEnabled = true;

        /// <summary>
        /// ホームの「クイックアクセス」ウィジェットを表示するかどうか
        /// </summary>
        [ObservableProperty]
        private bool _isQuickAccessWidgetEnabled = true;

        /// <summary>
        /// ホームの「最近使用したファイル」ウィジェットを表示するかどうか
        /// </summary>
        [ObservableProperty]
        private bool _isRecentFilesWidgetEnabled = true;

        /// <summary>
        /// 戻る操作が可能かどうか（WPFUIのNavigationViewと同様）
        /// </summary>
        [ObservableProperty]
        private bool _canGoBack = false;

        /// <summary>
        /// 進む操作が可能かどうか（WPFUIのNavigationViewと同様）
        /// </summary>
        [ObservableProperty]
        private bool _canGoForward = false;

        /// <summary>
        /// CanGoBackとCanGoForwardプロパティを更新します（最適化のため共通メソッド化）。
        /// 意図：ナビゲーション後に戻る/進むボタンの有効/無効を切り替える。履歴スタックの Count で判定する。
        /// 必要性：複数箇所で同じ更新ロジックが必要なため共通化し、プロパティ変更の重複を避ける。
        /// </summary>
        private void UpdateNavigationButtonsState()
        {
            CanGoBack = _backHistory.Count > 0;
            CanGoForward = _forwardHistory.Count > 0;
        }
        
        /// <summary>
        /// 現在のパスを履歴に追加します（最適化のため共通メソッド化）。
        /// 意図：ナビゲーション前の CurrentPath を戻る用または進む用のスタックに積む。ホーム時は空文字を積む。
        /// 必要性：戻る/進むで同じパスを再利用できるようにするため、遷移前に必ず積む。空パスはホームを表す。
        /// </summary>
        private void PushCurrentPathToHistory(Stack<string> historyStack)
        {
            if (!string.IsNullOrEmpty(CurrentPath))
            {
                historyStack.Push(CurrentPath);
            }
            else if (IsHomePage)
            {
                historyStack.Push(string.Empty); // ホームページの状態を履歴に追加
            }
        }

        /// <summary>
        /// ステータスバーに表示するテキスト
        /// </summary>
        [ObservableProperty]
        private string _statusBarText = LocalizationHelper.GetString("Ready");

        /// <summary>
        /// 現在のソート列（"Name", "Size", "Extension", "LastModified"）
        /// </summary>
        private string _sortColumn = "Name";

        /// <summary>
        /// ソート方向（true: 昇順、false: 降順）
        /// </summary>
        private bool _sortAscending = true;

        /// <summary>
        /// グループ化の種類（"None", "Name", "Type", "DateModified"）
        /// </summary>
        private string _groupBy = "None";

        /// <summary>
        /// グループ化が有効かどうかを示す値
        /// </summary>
        [ObservableProperty]
        private bool _isGroupingEnabled = false;


        /// <summary>
        /// 表示モード（デフォルト: 詳細表示）
        /// </summary>
        [ObservableProperty]
        private Models.ViewMode _viewMode = Models.ViewMode.Details;

        /// <summary>
        /// アイコンサイズ（ピクセル単位、デフォルト: 48）
        /// </summary>
        [ObservableProperty]
        private double _iconSize = 48.0;

        /// <summary>
        /// ViewModeが変更されたときに呼び出されます
        /// </summary>
        partial void OnViewModeChanged(ViewMode value)
        {
            // 表示モードに応じてアイコンサイズを更新
            IconSize = value switch
            {
                ViewMode.LargeIcons => 128.0,
                ViewMode.MediumIcons => 64.0,
                ViewMode.SmallIcons => 32.0,
                ViewMode.Tiles => 48.0,
                ViewMode.Content => 128.0,
                _ => IconSize // 他のモードでは変更しない
            };
        }

        /// <summary>
        /// 検索テキスト
        /// </summary>
        [ObservableProperty]
        private string _searchText = string.Empty;

        /// <summary>
        /// SearchTextが変更されたときに呼び出されます
        /// </summary>
        partial void OnSearchTextChanged(string value)
        {
            ApplyFilter();
        }

        /// <summary>
        /// ファイルのみを表示するかどうか
        /// </summary>
        [ObservableProperty]
        private bool _showFilesOnly = false;

        /// <summary>
        /// ShowFilesOnlyが変更されたときに呼び出されます
        /// </summary>
        partial void OnShowFilesOnlyChanged(bool value)
        {
            if (value && ShowFoldersOnly)
            {
                ShowFoldersOnly = false;
            }
            ApplyFilter();
        }

        /// <summary>
        /// フォルダーのみを表示するかどうか
        /// </summary>
        [ObservableProperty]
        private bool _showFoldersOnly = false;

        /// <summary>
        /// ShowFoldersOnlyが変更されたときに呼び出されます
        /// </summary>
        partial void OnShowFoldersOnlyChanged(bool value)
        {
            if (value && ShowFilesOnly)
            {
                ShowFilesOnly = false;
            }
            ApplyFilter();
        }

        /// <summary>
        /// フィルターされたアイテムのコレクションビュー
        /// </summary>
        public ICollectionView? FilteredItemsView { get; private set; }

        #endregion

        #region コンストラクタ

        /// <summary>
        /// <see cref="ExplorerViewModel"/>クラスの新しいインスタンスを初期化します
        /// </summary>
        /// <param name="fileSystemService">ファイルシステムサービス</param>
        /// <param name="favoriteService">お気に入りサービス</param>
        /// <param name="windowSettingsService">ウィンドウ設定サービス（クイックアクセス設定用）</param>
        public ExplorerViewModel(FileSystemService fileSystemService, FavoriteService? favoriteService = null, WindowSettingsService? windowSettingsService = null)
        {
            DirectoryPathChange.Register(this);
            _selectedItems.CollectionChanged += OnSelectedItemsCollectionChanged;
            Items.CollectionChanged += OnStatusItemsChanged;
            LocalizationHelper.LanguageChanged += OnStatusLanguageChanged;
            RefreshStatusBar();
            _fileSystemService = fileSystemService;
            _favoriteService = favoriteService;
            _windowSettingsService = windowSettingsService;
            ApplyDisplayDensity(windowSettingsService?.GetSettings().DisplayDensity ?? DisplayDensity.Standard);

            // 起動直後などで Dispatcher が未キャッシュのままだと、
            // ホームのドライブ読み込み完了処理（_isNavigating解除）が走らず UI が更新されないことがあるため、
            // ここで UI Dispatcher を先にキャッシュしておく。
            _cachedDispatcher ??= System.Windows.Application.Current?.Dispatcher;

            // タブ用 ViewModel は InitializeViewModel() が呼ばれずに NavigateToHome() へ直行するため、
            // ここで一度だけクイックアクセス（よく使うフォルダー）を復元しておく。
            EnsureQuickAccessRestored();

            // ホームウィジェット設定も先に反映
            LoadHomeWidgetSettingsIfNeeded();
            
            // CollectionViewSourceを初期化
            _itemsViewSource = new CollectionViewSource
            {
                Source = Items
            };
            FilteredItemsView = _itemsViewSource.View;
            FilteredItemsView.Filter = FilterItem;
            
            // Itemsコレクションが変更されたときにフィルターを再適用
            Items.CollectionChanged += (s, e) =>
            {
                if (!_isBulkUpdatingItems)
                {
                    ApplyFilter();
                }
            };
            
            // グループ化を初期化
            UpdateGrouping();
        }

        #endregion

        #region ナビゲーション

        /// <summary>
        /// ページにナビゲートされたときに呼び出されます
        /// </summary>
        /// <returns>完了を表すタスク</returns>
        public Task OnNavigatedToAsync()
        {
            // タブのViewModelとして使用される場合は、OnNavigatedToAsyncは呼ばれない
            // そのため、初期化はCreateNewTabで行う
            if (!_isInitialized && Items.Count == 0)
            {
                InitializeViewModel();
            }

            return Task.CompletedTask;
        }

        /// <summary>
        /// ページから離れるときに呼び出されます
        /// </summary>
        /// <returns>完了を表すタスク</returns>
        public Task OnNavigatedFromAsync()
        {
            // FileSystemWatcherをクリーンナップ
            CleanupFileSystemWatcher();
            return Task.CompletedTask;
        }

        #endregion

        #region 初期化

        /// <summary>
        /// ViewModelを初期化します
        /// </summary>
        private void InitializeViewModel()
        {
            // デフォルトでホームページを表示
            if (!_isInitialized)
            {
                // 起動時にクイックアクセス（よく使うフォルダー）を復元してからホームを表示
                EnsureQuickAccessRestored();
                NavigateToHome();
                _isInitialized = true;
            }
        }

        #endregion

        #region パスナビゲーション

        /// <summary>
        /// 指定されたパスにナビゲートします
        /// </summary>
        /// <param name="path">ナビゲートするパス。nullまたは空の場合はホームページを表示</param>
        [RelayCommand]
        private async Task NavigateToPath(string? path)
        {
            
            // IsNullOrWhiteSpaceでIsNullOrEmptyもカバーされるため、1回のチェックで十分
            if (string.IsNullOrWhiteSpace(path))
            {
                NavigateToHome();
                return;
            }

            var trimmedPath = path.Trim();

            // 環境変数（%AppData% など）を展開
            trimmedPath = Environment.ExpandEnvironmentVariables(trimmedPath);

            // shell:で始まる特殊なパス（ごみ箱、ネットワークなど）の処理
            // アプリケーション内で処理するため、NavigateToDirectoryに渡す
            // 履歴に追加する（WPFUIのナビゲーション履歴管理と同様）
            await NavigateToDirectoryAsync(trimmedPath, addToHistory: true);
        }

        /// <summary>
        /// 指定されたパスにナビゲートを試み、成功したかどうかを返します。
        /// アドレスバーからのナビゲーション時に、成功/失敗に応じたUI制御のために使用します。
        /// </summary>
        /// <param name="path">ナビゲートするパス</param>
        /// <returns>ナビゲーションに成功した場合はtrue、パスが無効等で失敗した場合はfalse</returns>
        public async Task<bool> TryNavigateToPathAsync(string? path)
        {
            if (string.IsNullOrWhiteSpace(path))
            {
                NavigateToHome();
                return true;
            }

            var trimmedPath = path.Trim();
            trimmedPath = Environment.ExpandEnvironmentVariables(trimmedPath);

            if (NetworkBrowserService.IsUnc(trimmedPath))
            {
                await NavigateToDirectoryAsync(trimmedPath);
                return string.Equals(CurrentPath, trimmedPath, StringComparison.OrdinalIgnoreCase);
            }
            bool isShellPath = trimmedPath.StartsWith(ShellPrefix, StringComparison.OrdinalIgnoreCase);
            bool isTagPath = trimmedPath.StartsWith(TagPrefix, StringComparison.OrdinalIgnoreCase);

            if (!isShellPath && !isTagPath)
            {
                var isValid = await Task.Run(() => _fileSystemService.IsValidPath(trimmedPath));
                if (!isValid)
                    return false;
            }

            await NavigateToDirectoryAsync(trimmedPath, addToHistory: true);
            return true;
        }

        #endregion

        #region 履歴ナビゲーション

        /// <summary>
        /// 親ディレクトリにナビゲートします
        /// </summary>
        [RelayCommand]
        private void NavigateToParent()
        {
            // 戻る履歴がある場合は、履歴から戻る
            if (_backHistory.Count > 0)
            {
                // 現在のパスを進む履歴に追加
                PushCurrentPathToHistory(_forwardHistory);

                var previousPath = _backHistory.Pop();
                
                // CanGoBackとCanGoForwardプロパティを更新（WPFUIのNavigationViewと同様）
                UpdateNavigationButtonsState();
                
                if (string.IsNullOrEmpty(previousPath))
                {
                    NavigateToHome(addToHistory: false);
                }
                else
                {
                    NavigateToDirectory(previousPath, addToHistory: false);
                }
                return;
            }

            // 履歴がない場合は、親ディレクトリに移動
            if (string.IsNullOrEmpty(CurrentPath))
            {
                NavigateToHome();
                return;
            }

            // 現在のパスを進む履歴に追加（最適化のため共通メソッドを使用）
            PushCurrentPathToHistory(_forwardHistory);
            
            // CanGoForwardプロパティを更新（WPFUIのNavigationViewと同様）
            UpdateNavigationButtonsState();

            var parentPath = NetworkBrowserService.GetParent(CurrentPath) ?? _fileSystemService.GetParentPath(CurrentPath);
            if (!string.IsNullOrEmpty(parentPath))
            {
                NavigateToDirectory(parentPath, addToHistory: false);
            }
            else
            {
                NavigateToDrives(addToHistory: false);
            }
        }

        /// <summary>
        /// 親ディレクトリに直接移動します（履歴を使わない）
        /// </summary>
        [RelayCommand]
        private void NavigateToParentDirectory()
        {
            if (string.IsNullOrEmpty(CurrentPath))
            {
                NavigateToHome();
                return;
            }

            var parentPath = NetworkBrowserService.GetParent(CurrentPath) ?? _fileSystemService.GetParentPath(CurrentPath);
            if (!string.IsNullOrEmpty(parentPath))
            {
                NavigateToDirectory(parentPath, addToHistory: true);
            }
            else
            {
                NavigateToDrives(addToHistory: true);
            }
        }

        /// <summary>
        /// 進む履歴の次のパスにナビゲートします
        /// </summary>
        [RelayCommand]
        private void NavigateForward()
        {
            if (_forwardHistory.Count == 0)
                return;

            // 現在のパスを戻る履歴に追加
            PushCurrentPathToHistory(_backHistory);

            var nextPath = _forwardHistory.Pop();
            
            // CanGoBackとCanGoForwardプロパティを更新（WPFUIのNavigationViewと同様）
            UpdateNavigationButtonsState();
            
            if (string.IsNullOrEmpty(nextPath))
            {
                NavigateToHome(addToHistory: false);
            }
            else
            {
                NavigateToDirectory(nextPath, addToHistory: false);
            }
        }

        #endregion

        #region アイテムナビゲーション

        /// <summary>
        /// 指定されたアイテムにナビゲートします（ディレクトリの場合は開く、ファイルの場合は実行）
        /// </summary>
        /// <param name="item">ナビゲートするアイテム</param>
        [RelayCommand]
        private void NavigateToItem(FileSystemItem? item)
        {
            if (item == null)
                return;

            if (item.IsDirectory)
            {
                NavigateToDirectory(item.FullPath);
            }
            else
            {
                // ファイルの場合は開く
                try
                {
                    // 最近使用したファイルに追加
                    AddToRecentFiles(item.FullPath);

                    System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo
                    {
                        FileName = item.FullPath,
                        UseShellExecute = true
                    });
                }
                catch (Exception)
                {
                    // エラーハンドリング
                }
            }
        }

        #endregion

        #region ディレクトリ操作

        /// <summary>
        /// 現在のディレクトリを更新します
        /// </summary>
        /// <param name="showProgressRing">プログレスリングを表示するかどうか</param>
        public async Task Refresh(bool showProgressRing = true)
        {
            if (string.IsNullOrEmpty(CurrentPath))
            {
                NavigateToHome();
            }
            else
            {
                // 強制的にリフレッシュするため、forceRefreshパラメータを使用
                var currentPath = CurrentPath;
                await NavigateToDirectoryAsync(currentPath, addToHistory: false, forceRefresh: true, showProgressRing: showProgressRing);
            }
        }

        /// <summary>
        /// リフレッシュコマンド（パラメータなし、プログレスリングを表示）
        /// RelayCommand属性により、RefreshCommandプロパティが生成される
        /// </summary>
        [RelayCommand]
        public async Task RefreshCommand()
        {
            await Refresh(showProgressRing: true);
        }

        /// <summary>
        /// 指定されたディレクトリにナビゲートします（非同期版）
        /// </summary>
        /// <param name="path">ナビゲートするディレクトリのパス</param>
        /// <param name="addToHistory">履歴に追加するかどうか</param>
        /// <param name="forceRefresh">強制的にリフレッシュするかどうか</param>
        /// <param name="showProgressRing">プログレスリングを表示するかどうか</param>
        public Task NavigateToDirectoryAsync(string path, bool addToHistory = true, bool forceRefresh = false, bool showProgressRing = true)
        {
            var task = NavigateToDirectoryCoreAsync(path, addToHistory, forceRefresh, showProgressRing);
            _activeNavigationTask = task;
            return task;
        }

        private async Task NavigateToDirectoryCoreAsync(string path, bool addToHistory, bool forceRefresh, bool showProgressRing)
        {
            if (_isClosed) return;
            bool navigationFinalized = false;
            // 既に同じパスにいる場合は、何もしない（ListViewを再構築しない）
            // ただし、forceRefreshがtrueの場合は強制的にリフレッシュ
            if (!forceRefresh && CurrentPath == path && Items.Count > 0)
            {
                return;
            }


            // Establish ownership before any slow validation, so a later navigation wins.
            CancelPendingUiWork();
            _navigationCancellationTokenSource?.Cancel();
            _navigationCancellationTokenSource?.Dispose();
            _navigationCancellationTokenSource = new CancellationTokenSource();
            var cancellationToken = _navigationCancellationTokenSource.Token;
            _loadingIndicatorNonce++;
            IsLoading = false;
            _isNavigating = false;
            _isBulkUpdatingItems = false;
            bool isNetworkContainer = NetworkBrowserService.IsNetworkContainer(path);
            // shell:で始まる特殊なパス（ごみ箱、ネットワークなど）の場合は、パス検証をスキップ
            bool isShellPath = path.StartsWith(ShellPrefix, StringComparison.OrdinalIgnoreCase);
            bool isTagPath = path.StartsWith(TagPrefix, StringComparison.OrdinalIgnoreCase);
            bool isRecycleBinPath = string.Equals(path, "shell:RecycleBinFolder", StringComparison.OrdinalIgnoreCase);
            var userProfilePath = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
            var downloadsPath = Path.Combine(userProfilePath, "Downloads");
            // パスの末尾のバックスラッシュを削除して比較（ユーザーが手動でパスを入力した場合などに対応）
            var normalizedPath = path.TrimEnd('\\', '/');
            bool isDownloadsPath = string.Equals(normalizedPath, downloadsPath, StringComparison.OrdinalIgnoreCase);
            
            // パス検証を非同期で実行（ネットワークドライブなどの場合にUIをブロックしないようにする）
            // 高速化：IsValidPath内で既にDirectory.Existsを呼び出しているため、重複チェックを削除
            if (!isShellPath && !isTagPath && !isNetworkContainer)
            {
                if (NetworkBrowserService.IsUnc(path))
                {
                    _isNavigating = true;
                    _showProgressRing = showProgressRing;
                    if (showProgressRing) StartLoadingIndicatorDelay(cancellationToken);
                }
                bool isValid;
                try
                {
                    var validation = Task.Run(() => _fileSystemService.IsValidPath(path));
                    isValid = NetworkBrowserService.IsUnc(path)
                        ? await validation.WaitAsync(NetworkBrowserService.EnumerationTimeout, cancellationToken)
                        : await validation.WaitAsync(cancellationToken);
                }
                catch (OperationCanceledException) { return; }
                catch (TimeoutException)
                {
                    if (!cancellationToken.IsCancellationRequested)
                    {
                        _loadingIndicatorNonce++;
                        IsLoading = false;
                        _isNavigating = false;
                        await NetworkErrorNotifier("ネットワークへの接続がタイムアウトしました。");
                    }
                    return;
                }
                if (!isValid)
                {
                    if (NetworkBrowserService.IsUnc(path) && !cancellationToken.IsCancellationRequested)
                    {
                        _loadingIndicatorNonce++;
                        IsLoading = false;
                        _isNavigating = false;
                        await NetworkErrorNotifier("共有フォルダーへアクセスできません。接続状態とアクセス権を確認してください。");
                    }
                    return;
                }
            }

            if (_isClosed || cancellationToken.IsCancellationRequested) return;

            _isNavigating = true;

            // 履歴に追加する場合、現在のパスを戻る履歴に追加し、進む履歴をクリア
            // WPFUIのナビゲーション履歴管理と同様に、ホームページの状態も履歴に追加する
            if (addToHistory && CurrentPath != path)
            {
                // 現在のパスを戻る履歴に追加（最適化のため共通メソッドを使用）
                PushCurrentPathToHistory(_backHistory);
                _forwardHistory.Clear();
                
                // CanGoBackとCanGoForwardプロパティを更新（WPFUIのNavigationViewと同様）
                UpdateNavigationButtonsState();
            }

            // 最近使用したフォルダーに追加（ホームページ以外の場合）
            if (!isTagPath && !string.IsNullOrEmpty(path) && path != CurrentPath)
            {
                AddToRecentFolders(path);
            }

            // プロパティ変更を最適化（値が実際に変更された場合のみ通知）
            if (CurrentPath != path)
            {
                CurrentPath = path;
            }
            if (IsHomePage)
            {
                IsHomePage = false;
            }

            // tag: ビューに切り替えたときは、検索/フィルターで空表示になりやすいので一旦クリアする
            if (isTagPath)
            {
                ClearSearch();
            }
            
            // リフレッシュ（同一パスへの forceRefresh）は「取得完了まで既存一覧を保持」して
            // 最後に差し替えることで、DataGrid が一瞬 0 件になってちらつくのを防ぐ。
            // - FileSystemWatcher: showProgressRing=false
            // - 手動リフレッシュ: showProgressRing=true
            // 既存一覧がある場合は「空にせず」ロード完了後に差し替える（ナビゲーション時のちらつき防止）
            // ※forceRefresh（リフレッシュ）だけでなく、通常のパス移動でも適用する
            bool replaceInsteadOfAppend = Items.Count > 0;
            if (isNetworkContainer)
            {
                CleanupFileSystemWatcher();
                Items.Clear();
                SelectedItems.Clear();
                SelectedItem = null;
                replaceInsteadOfAppend = false;
            }

            // FullPath列（IsTagView）/ごみ箱列（IsRecycleBinView）は「一覧の差し替え」と同時に切り替えたい。
            // 既存一覧を保持している間に切り替えると、列だけ先に増減して見えてしまうため。
            if (!replaceInsteadOfAppend)
            {
                IsTagView = isTagPath;
                IsRecycleBinView = isRecycleBinPath;
                IsDownloadsView = isDownloadsPath;
            }

            // UIを即座に更新してプログレスリングを表示（起動時の高速化：PropertyChangedを削減）
            // IsLoadingとItems.Clear()を直接設定（UIスレッドで実行されることを前提）
            _showProgressRing = showProgressRing;
            // 既存一覧がある場合はロード中も表示を維持し、完了後に差し替える
            if (!replaceInsteadOfAppend)
            {
                Items.Clear();
                OnPropertyChanged(nameof(Items));
            }

            // ProgressRing は短時間だと「点滅してチラつく」ので遅延表示にする
            if (showProgressRing)
            {
                StartLoadingIndicatorDelay(cancellationToken);
            }
            
            // Dispatcherをキャッシュ（パフォーマンス向上、Task.Yieldを削除して高速化）
            if (_cachedDispatcher == null)
            {
                _cachedDispatcher = System.Windows.Application.Current?.Dispatcher;
            }
            var dispatcher = _cachedDispatcher;
            if (dispatcher == null)
            {
                if (_showProgressRing)
                {
                    IsLoading = false;
                }
                _isNavigating = false;
                navigationFinalized = true;
                return;
            }

            // 非同期でファイル一覧を読み込み（UIスレッドをブロックしない）
            IEnumerable<FileSystemItem> fileItems;
            try
            {
                if (isNetworkContainer)
                {
                    fileItems = await NetworkItemsLoader(path, cancellationToken);
                }
                else if (isTagPath)
                {
                    // SQLiteのAsync APIも同期処理するため、DB照会と実体の確認をUIから離す。
                    fileItems = await Task.Run(() => GetTaggedItemsAsync(path, cancellationToken), cancellationToken);
                }
                else
                {
                    // 同期的な処理をTask.Runでラップし、その後UI更新を非同期で行う
                    // shell:はSTAスレッドで処理（MTAだとNameSpaceがnullになる環境がある）
                    if (isShellPath)
                    {
                        fileItems = await GetShellFolderItemsAsync(path, cancellationToken);
                    }
                    else
                    {
                        // GetItemsは同期的なメソッドなので、Task.Runでラップして非同期化
                        var load = Task.Run(() => _fileSystemService.GetItems(path, throwOnError: NetworkBrowserService.IsUnc(path)), cancellationToken);
                        fileItems = NetworkBrowserService.IsUnc(path)
                            ? await load.WaitAsync(NetworkBrowserService.EnumerationTimeout, cancellationToken)
                            : await load;
                    }
                }
            }
            catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested)
            {
                return;
            }
            catch (Exception ex) when (isNetworkContainer || NetworkBrowserService.IsUnc(path))
            {
                if (cancellationToken.IsCancellationRequested) return;
                Items.Clear();
                ApplyFilter();
                _loadingIndicatorNonce++;
                IsLoading = false;
                _isNavigating = false;
                await NetworkErrorNotifier(ex.Message);
                return;
            }

            // キャンセルされた場合は処理を中断
            if (cancellationToken.IsCancellationRequested) return;

            // 超高速化：IEnumerableを直接Listに変換（メモリ割り当てを削減）
            // リストの容量を事前に確保（平均的なディレクトリサイズを想定、1024に増やしてメモリ再割り当てを削減）
            List<FileSystemItem> itemList;
            if (fileItems is ICollection<FileSystemItem> collection)
            {
                // 既にコレクションの場合は容量を事前に確保
                itemList = new List<FileSystemItem>(collection.Count);
                itemList.AddRange(collection);
            }
            else
            {
                // IEnumerableの場合は最適化されたループを使用
                itemList = new List<FileSystemItem>(1024);
                foreach (var item in fileItems)
                {
                    if (cancellationToken.IsCancellationRequested) return;
                    itemList.Add(item);
                }
            }
            var itemCount = itemList.Count;
            
            // キャンセルされた場合は処理を中断
            if (cancellationToken.IsCancellationRequested) return;

            if (NetworkBrowserService.IsRoot(path))
            {
                _sortColumn = "Name";
                _sortAscending = true;
            }
            // ごみ箱は削除日時の降順を初期ソートとして適用
            if (isRecycleBinPath)
            {
                _sortColumn = "DeletedDate";
                _sortAscending = false;
                IsRecycleBinView = true;
                IsDownloadsView = false;
            }
            // ダウンロードは更新日時の降順を初期ソートとして適用（フォルダー優先を無効化してファイル・フォルダー混在で表示）
            else if (isDownloadsPath)
            {
                _sortColumn = "LastModified";
                _sortAscending = false;
                IsRecycleBinView = false;
                IsDownloadsView = true;
            }
            else
            {
                IsRecycleBinView = false;
                IsDownloadsView = false;
            }

            // アイテムをソート（ListView表示の高速化：ソート処理を非同期化しつつ、UI表示をブロックしない）
            // 大量のアイテムがある場合は並列ソートを使用
            // ソート処理を開始しつつ、UI更新を先に開始してListViewの表示を高速化
            Task? sortTask = null;
            if (itemList.Count > 1000)
            {
                sortTask = Task.Run(() => SortItemListParallel(itemList));
            }
            else if (itemList.Count > 0)
            {
                sortTask = Task.Run(() => SortItemList(itemList));
            }
            
            // ソート処理が完了するまで待機（コレクション変更エラーを防ぐ）
            if (sortTask != null)
            {
                await sortTask;
            }

            // キャンセルされた場合は処理を中断
            if (cancellationToken.IsCancellationRequested) return;

            // SQLiteのAsync APIはUIスレッドを明け渡すとは限らない。
            // パスの一括投入・照会・バッジ作成を明示的にワーカーで実行する。
            if (!isNetworkContainer) await Task.Run(() => LoadTagsForItemsAsync(itemList, cancellationToken));
            if (cancellationToken.IsCancellationRequested) return;

            // ちらつき対策：既存一覧がある場合は差し替えで更新する
            if (replaceInsteadOfAppend)
            {
                var skipReplacement = await dispatcher.InvokeAsync(() =>
                {
                    if (cancellationToken.IsCancellationRequested)
                        return true;

                    // 読み込み開始後に編集が始まった場合も、名前変更欄へ元の名前を書き戻さない。
                    if (forceRefresh && IsItemsViewEditing)
                    {
                        ScheduleRefresh();
                        return true;
                    }

                    // 一覧の切替タイミングで列表示も切り替える（タグ⇔通常）
                    IsTagView = isTagPath;
                    IsRecycleBinView = isRecycleBinPath;
                    IsDownloadsView = isDownloadsPath;
                    return false;
                }, System.Windows.Threading.DispatcherPriority.Background);

                if (skipReplacement)
                {
                    if (!cancellationToken.IsCancellationRequested) { IsLoading = false; _isNavigating = false; navigationFinalized = true; }
                    return;
                }

                try
                {
                    if (Items.Count >= 500 || itemList.Count >= 500) await ReplaceItemsInPlaceAsync(itemList, cancellationToken);
                    else ReplaceItemsInPlace(itemList, cancellationToken);
                }
                catch (OperationCanceledException) { return; }
                if (cancellationToken.IsCancellationRequested) return;
                if (IsPreviewPaneVisible) UpdatePreview(forceReload: true);
                IsLoading = false;

                if (cancellationToken.IsCancellationRequested) return;
                // FileSystemWatcherを更新（UIスレッドで実行、優先度を下げて起動を高速化）
                _ = dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Background, new System.Action(() =>
                {
                    if (!cancellationToken.IsCancellationRequested)
                    {
                        UpdateFileSystemWatcher(path);
                    }
                }));

                _isNavigating = false;
                navigationFinalized = true;
                return;
            }

            // UIスレッドでバッチ更新（ListView表示の超高速化：バッチサイズを最適化）
            // バッチサイズを小さくして、UIの応答性を向上（ユーザー操作を可能にする）
            // 50件ずつ追加して、UIの応答性を最大限に保つ
            int batchSize = 50;
            if (dispatcher == null)
            {
                if (_showProgressRing)
                {
                    IsLoading = false;
                }
                _isNavigating = false;
                return;
            }

            try
            {
                // 大量のアイテムがある場合は、一度に追加してパフォーマンスを向上
                if (itemCount <= batchSize)
                {
                    // 少量の場合は一度に追加
                    // BeginInvokeを使用して、UIスレッドをブロックしない
                    // 優先度をBackgroundに下げて、ユーザー入力の優先度を上げる
                    _isBulkUpdatingItems = true;
                    var operation = dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Background, new System.Action(() =>
                    {
                        if (cancellationToken.IsCancellationRequested) return;
                        if (!cancellationToken.IsCancellationRequested)
                        {
                            // 追加中の ApplyFilter 連打を抑止（最後に1回だけ適用）
                            // コレクションの容量を事前に確保してメモリ再割り当てを削減
                            // ObservableCollectionは内部でListを使用しているため、容量を事前に確保できないが、
                            // 個別のAdd()呼び出しを最適化（ループ展開で小さいリストを高速化）
                            var items = Items;
                            if (itemCount <= 8)
                            {
                                // 小さいリストの場合はループ展開（条件分岐を削減、8件まで拡張）
                                if (itemCount > 0) items.Add(itemList[0]);
                                if (itemCount > 1) items.Add(itemList[1]);
                                if (itemCount > 2) items.Add(itemList[2]);
                                if (itemCount > 3) items.Add(itemList[3]);
                                if (itemCount > 4) items.Add(itemList[4]);
                                if (itemCount > 5) items.Add(itemList[5]);
                                if (itemCount > 6) items.Add(itemList[6]);
                                if (itemCount > 7) items.Add(itemList[7]);
                            }
                            else
                            {
                                // 大きいリストの場合は通常のループ
                                // プロパティアクセスをキャッシュして高速化
                                foreach (var item in itemList)
                                {
                                    items.Add(item);
                                }
                            }
                            
                            // アイテム追加完了時に即座にIsLoading = falseを設定
                            // UIスレッドで直接実行されるため、確実に動作する
                            if (_showProgressRing)
                            {
                                IsLoading = false;
                            }
                        }

                        // 最後に1回だけフィルターを適用
                        _isBulkUpdatingItems = false;
                        ApplyFilter();
                        OnPropertyChanged(nameof(Items));
                        IsLoading = false;
                        _isNavigating = false;
                    }));

                    await operation.Task;
                    navigationFinalized = true;
                }
                else
                {
                    // 大量の場合はバッチ更新（ListView表示の超高速化：バッチサイズを最適化）
                    // 中間リストを作成せず、直接インデックスアクセスでメモリ割り当てを削減
                    // itemList.Countを一度だけ取得してキャッシュ（パフォーマンス向上）
                    _isBulkUpdatingItems = true;
                    var totalCount = itemList.Count;
                    System.Windows.Threading.DispatcherOperation? lastOp = null;
                    for (int i = 0; i < totalCount; i += batchSize)
                    {
                        if (cancellationToken.IsCancellationRequested)
                            break;

                        var endIndex = Math.Min(i + batchSize, totalCount);
                        // バッチの開始インデックスと終了インデックスをキャプチャ
                        var startIdx = i;
                        var endIdx = endIndex;
                        
                        // バッチサイズを事前計算（ループ内での計算を削減）
                        var batchItemCount = endIdx - startIdx;
                        
                        // 最初のバッチかどうかを判定
                        bool isFirstBatch = (i == 0);
                        
                        // BeginInvokeを使用して、UIスレッドをブロックしない
                        // 優先度をBackgroundに下げて、ユーザー入力の優先度を上げる
                        // これにより、ユーザー操作（ファイル選択など）が可能になる
                        var operation = dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Background, new System.Action(() =>
                        {
                            if (!cancellationToken.IsCancellationRequested)
                            {
                                // 直接インデックスアクセスでメモリ割り当てを削減
                                // ループ展開の最適化（小さいバッチの場合は展開）
                                // endIdxは既にMath.Minで計算されているため、endIdx <= itemList.Countが保証されている
                                // そのため、itemList.Countのチェックは不要（条件分岐を削減して高速化）
                                var items = Items;
                                if (batchItemCount <= 8)
                                {
                                    // 小さいバッチの場合は展開（条件分岐を削減、8件まで拡張）
                                    if (startIdx < endIdx) items.Add(itemList[startIdx]);
                                    if (startIdx + 1 < endIdx) items.Add(itemList[startIdx + 1]);
                                    if (startIdx + 2 < endIdx) items.Add(itemList[startIdx + 2]);
                                    if (startIdx + 3 < endIdx) items.Add(itemList[startIdx + 3]);
                                    if (startIdx + 4 < endIdx) items.Add(itemList[startIdx + 4]);
                                    if (startIdx + 5 < endIdx) items.Add(itemList[startIdx + 5]);
                                    if (startIdx + 6 < endIdx) items.Add(itemList[startIdx + 6]);
                                    if (startIdx + 7 < endIdx) items.Add(itemList[startIdx + 7]);
                                }
                                else
                                {
                                    // 大きいバッチの場合は通常のループ
                                    // ループ変数をキャッシュしてプロパティアクセスを削減
                                    for (int j = startIdx; j < endIdx; j++)
                                    {
                                        items.Add(itemList[j]);
                                    }
                                }
                                
                                // 最初のバッチが追加されたら、即座にIsLoading = falseを設定
                                // これにより、ユーザーはすぐにアイテムを見ることができ、プログレスリングも消える
                                // UIスレッドで直接実行されるため、確実に動作する
                                if (isFirstBatch)
                                {
                                    if (_showProgressRing)
                                    {
                                        IsLoading = false;
                                    }
                                }
                            }
                        }));
                        lastOp = operation;
                        
                        // 追加の完了を待ち、UIキューに未処理バッチを積み上げない。
                        // 次もBackground優先度で投入するので、その間に入力を処理できる。
                        await operation.Task;
                    }

                    if (lastOp != null)
                    {
                        await lastOp.Task;
                    }

                    // 最後に1回だけフィルターを適用して完了
                    await dispatcher.InvokeAsync(() =>
                    {
                        if (cancellationToken.IsCancellationRequested) return;
                        _isBulkUpdatingItems = false;
                        ApplyFilter();
                        OnPropertyChanged(nameof(Items));
                        IsLoading = false;
                        _isNavigating = false;
                    }, System.Windows.Threading.DispatcherPriority.Background);
                    navigationFinalized = true;
                }

                // FileSystemWatcherを更新（UIスレッドで実行、優先度を下げて起動を高速化）
                _ = dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Background, new System.Action(() =>
                {
                    if (!cancellationToken.IsCancellationRequested)
                    {
                        UpdateFileSystemWatcher(path);
                    }
                }));
            }
            catch (Exception)
            {
                // エラーハンドリング
            }
            finally
            {
                // 例外/キャンセルで途中終了した場合のみ後始末（正常完了は各パスで行う）
                if (!navigationFinalized && !cancellationToken.IsCancellationRequested)
                {
                    _loadingIndicatorNonce++; // 遅延表示タスクを無効化
                    IsLoading = false;
                    _isNavigating = false;
                    _isBulkUpdatingItems = false;
                }
            }
        }

        private static async Task<IReadOnlyList<FileSystemItem>> GetTaggedItemsAsync(string tagPath, CancellationToken ct)
        {
            // tag:xxx を想定
            var tagKey = tagPath.StartsWith(TagPrefix, StringComparison.OrdinalIgnoreCase)
                ? tagPath.Substring(TagPrefix.Length).Trim()
                : tagPath.Trim();

            if (string.IsNullOrWhiteSpace(tagKey))
                return Array.Empty<FileSystemItem>();

            var dbPath = DbInitializer.GetDbPath();
            if (!File.Exists(dbPath))
                return Array.Empty<FileSystemItem>();

            await using var conn = new SqliteConnection($"Data Source={dbPath}");
            await conn.OpenAsync(ct).ConfigureAwait(false);

            var paths = await TagAssignmentsRepository.GetPathsByTagKeyAsync(conn, tagKey, null, ct).ConfigureAwait(false);
            if (paths.Count == 0)
                return Array.Empty<FileSystemItem>();

            var list = new List<FileSystemItem>(paths.Count);
            foreach (var p in paths)
            {
                if (ct.IsCancellationRequested)
                    break;

                try
                {
                    // DBに保存されたパスは「引用符付き」「不可視文字混入」「末尾セパレータ付き」などがあり得るため、
                    // まずは安全に正規化してから存在判定する（ここが壊れると更新日時が MinValue になり、ダブルクリックで開けない）。
                    var rawPath = (p ?? string.Empty).Trim();
                    rawPath = rawPath.Trim('"');
                    rawPath = SanitizePathForFs(rawPath);
                    rawPath = rawPath.Replace('/', '\\');

                    // 末尾セパレータは Path.TrimEndingDirectorySeparator を使う（ルートは保持される）
                    var normalizedPath = string.IsNullOrEmpty(rawPath) ? rawPath : Path.TrimEndingDirectorySeparator(rawPath);

                    bool exists = false;
                    bool isDir = false;
                    FileAttributes attrs = 0;

                    if (!string.IsNullOrEmpty(normalizedPath))
                    {
                        try
                        {
                            attrs = File.GetAttributes(normalizedPath);
                            exists = true;
                            isDir = (attrs & FileAttributes.Directory) != 0;
                        }
                        catch
                        {
                            exists = false;
                        }
                    }

                    if (!exists)
                    {
                        // 削除・移動中の割当は保持するが、実体の無い項目は表示しない。
                        continue;
                    }

                    // 表示名は末尾セパレータを除いたファイル名/フォルダー名
                    var name = Path.GetFileName(normalizedPath);
                    if (string.IsNullOrEmpty(name))
                        name = normalizedPath;

                    var item = new FileSystemItem
                    {
                        Name = name,
                        FullPath = rawPath,
                        Extension = isDir ? string.Empty : Path.GetExtension(name),
                        Size = 0,
                        LastModified = DateTime.MinValue,
                        IsDirectory = isDir,
                        Attributes = exists ? attrs : 0
                    };

                    // 実体がある場合だけ詳細を埋める
                    if (exists && isDir)
                    {
                        var di = new DirectoryInfo(normalizedPath);
                        item.FullPath = di.FullName;
                        item.LastModified = di.LastWriteTime;
                        item.Attributes = di.Attributes;
                        item.IsDirectory = true;
                        item.Extension = string.Empty;
                    }
                    else if (exists && !isDir)
                    {
                        var fi = new FileInfo(normalizedPath);
                        item.FullPath = fi.FullName;
                        item.LastModified = fi.LastWriteTime;
                        item.Attributes = fi.Attributes;
                        item.IsDirectory = false;
                        item.Extension = fi.Extension;
                        item.Size = fi.Length;
                    }

                    list.Add(item);
                }
                catch
                {
                    // 個別失敗はスキップ
                }
            }

            return list;
        }

        private static string SanitizePathForFs(string path)
        {
            if (string.IsNullOrEmpty(path))
                return string.Empty;

            // よく混入する不可視文字/制御文字を除去する（ファイル存在判定やProcess.Startを壊す）
            bool needsCleanup = false;
            for (int i = 0; i < path.Length; i++)
            {
                var c = path[i];
                if (char.IsControl(c) ||
                    c == '\u200B' || c == '\u200C' || c == '\u200D' || c == '\uFEFF' ||
                    c == '\u200E' || c == '\u200F' ||
                    (c >= '\u202A' && c <= '\u202E') ||
                    (c >= '\u2066' && c <= '\u2069'))
                {
                    needsCleanup = true;
                    break;
                }
            }

            if (!needsCleanup)
                return path;

            var sb = new System.Text.StringBuilder(path.Length);
            for (int i = 0; i < path.Length; i++)
            {
                var c = path[i];
                if (char.IsControl(c) ||
                    c == '\u200B' || c == '\u200C' || c == '\u200D' || c == '\uFEFF' ||
                    c == '\u200E' || c == '\u200F' ||
                    (c >= '\u202A' && c <= '\u202E') ||
                    (c >= '\u2066' && c <= '\u2069'))
                {
                    continue;
                }
                sb.Append(c);
            }
            return sb.ToString();
        }

        /// <summary>
        /// 指定されたディレクトリにナビゲートします（同期版、後方互換性のため）
        /// </summary>
        /// <param name="path">ナビゲートするディレクトリのパス</param>
        /// <param name="addToHistory">履歴に追加するかどうか</param>
        public void NavigateToDirectory(string path, bool addToHistory = true)
        {
            // 非同期版を呼び出すが、結果を待機しない（ファイア・アンド・フォーゲット）
            _ = NavigateToDirectoryAsync(path, addToHistory);
        }

        #endregion

        #region ホームページ

        // ウィンドウ再アクティブ化などでホームを再読込する際の多重実行防止
        private int _homeActivationRefreshInProgress;

        /// <summary>
        /// ホームページを表示します
        /// </summary>
        /// <param name="addToHistory">履歴に追加するかどうか</param>
        public void NavigateToHome(bool addToHistory = true)
        {
            if (_isClosed) return;
            CancelPendingUiWork();
            var homeNavigationRevision = _navigationUiRevision;
            _navigationCancellationTokenSource?.Cancel();
            _loadingIndicatorNonce++;
            _isNavigating = false;
            // ホーム表示前に、クイックアクセス（よく使うフォルダー）を一度だけ復元しておく
            EnsureQuickAccessRestored();
            LoadHomeWidgetSettingsIfNeeded();
            
            if (_isNavigating)
            {
                return;
            }

            _isNavigating = true;
            IsTagView = false;
            IsRecycleBinView = false;
            IsDownloadsView = false;

            // 履歴に追加する場合、現在のパスを戻る履歴に追加し、進む履歴をクリア
            // ホームボタンを押したときもブラウザーバックで戻れるように、現在のパスが空でない場合のみ履歴に追加
            if (addToHistory && !string.IsNullOrEmpty(CurrentPath))
            {
                // 現在のパスを戻る履歴に追加（最適化のため共通メソッドを使用）
                PushCurrentPathToHistory(_backHistory);
                _forwardHistory.Clear();
                
                // CanGoBackとCanGoForwardプロパティを更新（WPFUIのNavigationViewと同様）
                UpdateNavigationButtonsState();
            }

            // プロパティ変更を最適化（値が実際に変更された場合のみ通知）
            if (CurrentPath != string.Empty)
            {
                CurrentPath = string.Empty;
            }
            // IsHomePageを常に設定して、PropertyChangedイベントを確実に発火させる
            // （既にtrueの場合でも、UIの更新を確実にするため）
            IsHomePage = true;
            // PropertyChangedイベントを明示的に発火させて、UIの更新を確実にする
            OnPropertyChanged(nameof(IsHomePage));
            Items.Clear();
            // ホームページではプログレスリングを表示しないため、IsLoadingはfalseのまま
            IsLoading = false;
            
            // FileSystemWatcherを停止（ホームページでは監視しない）
            CleanupFileSystemWatcher();

            if (IsQuickAccessWidgetEnabled)
            {
                // ピン留めフォルダーを読み込み（同期的、軽量）
                RequestHomeWidgetsRefresh();
                // 最近使用したフォルダーを読み込み（同期的、軽量）
            }
            else
            {
                // 非表示時はリストもクリアして、表示が残らないようにする
                PinnedFolders.Clear();
                RecentFoldersList.Clear();
            }

            if (IsRecentFilesWidgetEnabled)
            {
                // 最近使用したファイルを読み込み（同期的、軽量）
                if (!IsQuickAccessWidgetEnabled) RequestHomeWidgetsRefresh();
            }
            else
            {
                RecentFilesList.Clear();
            }

            // ドライブ情報を非同期で読み込み（UIスレッドをブロックしない）
            _ = Task.Run(async () =>
            {
                try
                {
                    await LoadDrivesAsync(homeNavigationRevision);
                }
                catch (Exception)
                {
                    // エラーハンドリング
                }
                finally
                {
                    // Dispatcher を確実に取得（起動直後の null を避ける）
                    var dispatcher = _cachedDispatcher ??= System.Windows.Application.Current?.Dispatcher;
                    if (dispatcher != null)
                    {
                        dispatcher.Invoke(() =>
                        {
                            if (_isClosed || !IsHomePage || homeNavigationRevision != _navigationUiRevision) return;
                            // ホームページではプログレスリングを表示しない
                            IsLoading = false;
                            _isNavigating = false;
                        }, System.Windows.Threading.DispatcherPriority.Send);
                    }
                    else
                    {
                        // Dispatcher が取れない極端なケースでも、ナビゲーション中フラグは解除して復帰できるようにする
                        IsLoading = false;
                        _isNavigating = false;
                    }
                }
            });
        }

        /// <summary>
        /// ウィンドウの再アクティブ化時などに、ホーム画面の動的データを再取得します。
        /// 起動時/再アクティブ化で問題になりやすい「ドライブ一覧」だけを更新し、不要な再構築は避けます。
        /// </summary>
        public void RefreshHomePageDataOnActivated()
        {
            // ホーム表示中のみ
            if (!IsHomePage)
                return;

            // ナビゲーション中は既にリロードが走っている可能性が高いので触らない
            if (_isNavigating)
                return;

            if (System.Threading.Interlocked.Exchange(ref _homeActivationRefreshInProgress, 1) == 1)
                return;

            // ドライブ列挙は時間がかかることがあるため、バックグラウンドで走らせる
            _ = Task.Run(async () =>
            {
                try
                {
                    await LoadDrivesAsync().ConfigureAwait(false);
                }
                catch
                {
                    // 例外は握りつぶす（再アクティブ化でアプリが落ちないように）
                }
                finally
                {
                    System.Threading.Interlocked.Exchange(ref _homeActivationRefreshInProgress, 0);
                }
            });
        }

        /// <summary>
        /// 現在のItemsコレクションのタグ情報を更新します
        /// </summary>
        public async Task RefreshTagsAsync(CancellationToken cancellationToken = default)
        {
            if (_isClosed || cancellationToken.IsCancellationRequested || Items == null || Items.Count == 0)
            {
                return;
            }

            // UIスレッドで実行
            var dispatcher = _cachedDispatcher ?? System.Windows.Application.Current?.Dispatcher;
            if (dispatcher == null)
            {
                return;
            }

            // ワーカーでは表示中の項目を直接変更しない。
            // 中断やパス変更が起きた場合は、取得したタグ情報だけを破棄できるようにする。
            var targets = Items.Select(item => (Original: item, Metadata: new FileSystemItem
            {
                FullPath = item.FullPath, Name = item.Name, Extension = item.Extension,
                IsDirectory = item.IsDirectory, Kind = item.Kind, Attributes = item.Attributes
            })).ToArray();
            var itemList = targets.Select(target => target.Metadata).ToList();
            
            // タグ情報を取得（バックグラウンドスレッドで実行）
            await Task.Run(() => LoadTagsForItemsAsync(itemList, cancellationToken)).ConfigureAwait(false);

            // タグの表示だけを通知し、DataGridの選択とスクロール位置を保持する。
            await dispatcher.InvokeAsync(() =>
            {
                if (_isClosed || cancellationToken.IsCancellationRequested) return;
                var currentItems = Items.ToHashSet();
                foreach (var (item, metadata) in targets)
                {
                    if (!currentItems.Contains(item) || !string.Equals(item.FullPath, metadata.FullPath, StringComparison.OrdinalIgnoreCase)) continue;
                    item.TagsText = metadata.TagsText;
                    item.Tags = metadata.Tags;
                    item.RefreshTagsDisplay();
                }
            }, System.Windows.Threading.DispatcherPriority.Background);
        }

        /// <summary>
        /// アイテムリストのタグ情報を取得して設定します
        /// </summary>
        protected virtual async Task LoadTagsForItemsAsync(List<FileSystemItem> itemList, CancellationToken cancellationToken)
        {
            if (cancellationToken.IsCancellationRequested || itemList == null || itemList.Count == 0)
                return;

            try
            {
                var dbPath = DbInitializer.GetDbPath();
                if (!File.Exists(dbPath))
                    return;

                await using var conn = new SqliteConnection($"Data Source={dbPath}");
                await conn.OpenAsync(cancellationToken).ConfigureAwait(false);

                // パス一覧を取得
                var paths = itemList.Select(item => item.FullPath).ToList();

                // タグ情報を一括取得（順序保証版を使用）
                var tagDict = await TagLookupRepository.GetTagTextByPathsOrderedAsync(
                    conn,
                    paths,
                    null,
                    cancellationToken).ConfigureAwait(false);

                // バッジ用に詳細タグ情報も一括取得（path -> TagDto[]）
                var tagsByPath = await TagLookupRepository.GetTagsByPathsAsync(
                    conn,
                    paths,
                    null,
                    cancellationToken).ConfigureAwait(false);

                // 各アイテムにタグ情報を設定
                cancellationToken.ThrowIfCancellationRequested();
                foreach (var item in itemList)
                {
                    if (tagDict.TryGetValue(item.FullPath, out var tagsText))
                    {
                        item.TagsText = tagsText;
                    }
                    else
                    {
                        item.TagsText = string.Empty;
                    }

                    if (tagsByPath.TryGetValue(item.FullPath, out var tags) && tags is { Count: > 0 })
                    {
                        var badges = new List<TagBadge>(tags.Count);
                        foreach (var t in tags)
                        {
                            badges.Add(new TagBadge
                            {
                                Key = t.key,
                                DisplayName = t.displayName,
                                Brush = GetOrCreateTagBrush(t.color)
                            });
                        }
                        item.Tags = badges;
                    }
                    else
                    {
                        item.Tags = Array.Empty<TagBadge>();
                    }
                }
            }
            catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested)
            {
                // 中断した更新で、現在表示しているタグを消さない。
            }
            catch (Exception)
            {
                // エラーが発生した場合は、すべてのアイテムのTagsTextを空文字列に設定
                foreach (var item in itemList)
                {
                    item.TagsText = string.Empty;
                    item.Tags = Array.Empty<TagBadge>();
                }
            }
        }

        private SolidColorBrush GetOrCreateTagBrush(string? colorHex)
        {
            if (string.IsNullOrWhiteSpace(colorHex))
                return Brushes.DodgerBlue as SolidColorBrush ?? new SolidColorBrush(Colors.DodgerBlue);

            if (_tagBrushCache.TryGetValue(colorHex, out var cached))
                return cached;

            try
            {
                var obj = ColorConverter.ConvertFromString(colorHex);
                if (obj is Color c)
                {
                    var b = new SolidColorBrush(c);
                    b.Freeze();
                    _tagBrushCache[colorHex] = b;
                    return b;
                }
            }
            catch
            {
                // ignore
            }

            var fallback = new SolidColorBrush(Colors.DodgerBlue);
            fallback.Freeze();
            _tagBrushCache[colorHex] = fallback;
            return fallback;
        }

        #endregion

        #region ホームページデータ読み込み

        /// <summary>
        /// ピン留めフォルダーを読み込みます
        /// </summary>
        private void LoadPinnedFolders()
        {
            PinnedFolders.Clear();
            foreach (var item in ReadPinnedFolders(_favoriteService?.GetFavorites().ToArray() ?? [], CancellationToken.None)) PinnedFolders.Add(item);
        }

        private static List<FavoriteItem> ReadPinnedFolders(IReadOnlyList<FavoriteItem> favorites, CancellationToken ct)
        {
            var pinnedFolders = new List<FavoriteItem>();
            if (favorites.Count == 0) return pinnedFolders;
            // 保存された表示名は、言語変更やユーザーの名前変更で変わり得る。
            var standardPaths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var special in new[] { Environment.SpecialFolder.Desktop, Environment.SpecialFolder.MyDocuments,
                Environment.SpecialFolder.MyPictures, Environment.SpecialFolder.MyMusic, Environment.SpecialFolder.MyVideos })
            {
                var path = Environment.GetFolderPath(special);
                if (!string.IsNullOrWhiteSpace(path)) standardPaths.Add(NormalizeQuickAccessPath(path));
            }
            var profile = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
            if (!string.IsNullOrWhiteSpace(profile)) standardPaths.Add(NormalizeQuickAccessPath(Path.Combine(profile, "Downloads")));
            try
            {
                using var downloads = Microsoft.WindowsAPICodePack.Shell.KnownFolders.Downloads;
                if (!string.IsNullOrWhiteSpace(downloads.Path)) standardPaths.Add(NormalizeQuickAccessPath(downloads.Path));
            }
            catch { /* 既知フォルダーの取得に失敗した場合は従来の場所を使用する。 */ }
            standardPaths.Add("shell:RecycleBinFolder");
            
            foreach (var favorite in favorites)
            {
                ct.ThrowIfCancellationRequested();
                if (standardPaths.Contains(NormalizeQuickAccessPath(favorite.Path)))
                {
                    pinnedFolders.Add(favorite);
                }
            }
            return pinnedFolders;
        }

        /// <summary>
        /// 最近使用したフォルダーを読み込みます
        /// </summary>
        private void LoadRecentFolders()
        {
            RecentFoldersList.Clear();
            if (!IsQuickAccessWidgetEnabled) return;
            foreach (var item in ReadRecentFolders(GetQuickAccessRecentFolderPathsSnapshot(), GetQuickAccessRecentFoldersMaxCount(), CancellationToken.None)) RecentFoldersList.Add(item);
        }

        private static List<FavoriteItem> ReadRecentFolders(IReadOnlyList<QuickAccessFolderUsage> usages, int maxCount, CancellationToken ct)
        {
            var recentFoldersList = new List<FavoriteItem>();
            // 頻度（回数）降順、同率は最終アクセス降順
            var ordered = usages
                .OrderByDescending(x => x.AccessCount)
                .ThenByDescending(x => x.LastAccessedUtcTicks)
                .ThenBy(x => x.Path, StringComparer.OrdinalIgnoreCase)
                .Take(maxCount)
                .ToList();

            // 表示用（存在確認はここで行う）
            foreach (var usage in ordered)
            {
                ct.ThrowIfCancellationRequested();
                var path = usage.Path;
                if (string.IsNullOrEmpty(path))
                    continue;

                if (path.StartsWith("shell:", StringComparison.OrdinalIgnoreCase) || Directory.Exists(path))
                {
                    recentFoldersList.Add(new FavoriteItem
                    {
                        Name = BuildFolderDisplayName(path),
                        Path = path
                    });
                }
            }
            return recentFoldersList;
        }

        /// <summary>
        /// フォルダーを最近使用したフォルダーリストに追加します
        /// </summary>
        /// <param name="folderPath">フォルダーパス</param>
        private void AddToRecentFolders(string folderPath)
        {
            try
            {
                // ホームページの場合は追加しない
                if (string.IsNullOrEmpty(folderPath))
                    return;

                RegisterQuickAccessFolderAccess(folderPath);

                // 終了時の保存に加えて、更新時点でも保存しておく（クラッシュ等でも失われにくくする）
                SaveQuickAccessRecentFoldersToSettings();

                // ホームページ表示中の場合は更新
                if (IsHomePage)
                {
                    RequestHomeWidgetsRefresh();
                }
            }
            catch
            {
                // エラーハンドリング
            }
        }

        private int GetQuickAccessRecentFoldersMaxCount()
        {
            try
            {
                var settingsService = _windowSettingsService ?? App.Services.GetService(typeof(WindowSettingsService)) as WindowSettingsService;
                var value = settingsService?.GetSettings().QuickAccessRecentFoldersMaxCount ?? 10;
                if (value < 1) return 1;
                if (value > 10) return 10;
                return value;
            }
            catch
            {
                return 10;
            }
        }

        /// <summary>
        /// 設定からクイックアクセス（最近使用フォルダー）を復元します。
        /// </summary>
        private void RestoreQuickAccessRecentFoldersFromSettings()
        {
            try
            {
                var settingsService = _windowSettingsService ?? App.Services.GetService(typeof(WindowSettingsService)) as WindowSettingsService;
                if (settingsService == null)
                    return;

                var settings = settingsService.GetSettings();
                _quickAccessFolderUsages.Clear();

                var maxCount = GetQuickAccessRecentFoldersMaxCount();

                // 1) 新形式（頻度ベース）
                var usages = settings.QuickAccessFolderUsages;
                if (usages is { Count: > 0 })
                {
                    foreach (var u in usages)
                    {
                        if (u == null || string.IsNullOrWhiteSpace(u.Path))
                            continue;

                        var path = NormalizeQuickAccessPath(u.Path);
                        var count = u.AccessCount;
                        if (count < 1) count = 1;
                        if (_quickAccessFolderUsages.TryGetValue(path, out var existing))
                        {
                            existing.AccessCount = (int)Math.Min(int.MaxValue, (long)existing.AccessCount + count);
                            existing.LastAccessedUtcTicks = Math.Max(existing.LastAccessedUtcTicks, u.LastAccessedUtcTicks);
                        }
                        else
                        {
                            _quickAccessFolderUsages[path] = new QuickAccessFolderUsage
                            {
                                Path = path,
                                AccessCount = count,
                                LastAccessedUtcTicks = u.LastAccessedUtcTicks
                            };
                        }
                    }
                    TrimQuickAccessToMaxCount(maxCount);
                    return;
                }

                // 2) 旧形式（MRUパス一覧）からの移行
                var paths = settings.QuickAccessRecentFolderPaths;
                if (paths == null || paths.Count == 0)
                    return;

                var now = DateTime.UtcNow.Ticks;
                var order = 0;
                foreach (var p in paths)
                {
                    if (string.IsNullOrWhiteSpace(p))
                        continue;
                    var path = NormalizeQuickAccessPath(p);
                    if (_quickAccessFolderUsages.ContainsKey(path))
                        continue;

                    // 旧MRUは「先頭が最新」なので、LastAccessedは先頭ほど新しい値にする
                    _quickAccessFolderUsages[path] = new QuickAccessFolderUsage
                    {
                        Path = path,
                        AccessCount = 1,
                        LastAccessedUtcTicks = now - order
                    };
                    order++;
                    if (_quickAccessFolderUsages.Count >= maxCount)
                        break;
                }

                // 移行後は新形式でも保存しておく
                SaveQuickAccessRecentFoldersToSettings();
            }
            catch
            {
                // 復元に失敗しても起動を妨げない
            }
        }

        /// <summary>
        /// 設定へクイックアクセス（最近使用フォルダー）を保存します（パスのみ、先頭が最新）。
        /// </summary>
        public void SaveQuickAccessRecentFoldersToSettings()
        {
            try
            {
                var settingsService = _windowSettingsService ?? App.Services.GetService(typeof(WindowSettingsService)) as WindowSettingsService;
                if (settingsService == null)
                    return;

                var settings = settingsService.GetSettings();
                var maxCount = GetQuickAccessRecentFoldersMaxCount();

                // 新形式（頻度ベース）を保存
                var ordered = _quickAccessFolderUsages.Values
                    .OrderByDescending(x => x.AccessCount)
                    .ThenByDescending(x => x.LastAccessedUtcTicks)
                    .ThenBy(x => x.Path, StringComparer.OrdinalIgnoreCase)
                    .Take(maxCount)
                    .Select(x => new QuickAccessFolderUsage
                    {
                        Path = x.Path,
                        AccessCount = x.AccessCount,
                        LastAccessedUtcTicks = x.LastAccessedUtcTicks
                    })
                    .ToList();

                settings.QuickAccessFolderUsages = ordered;

                // 旧形式も更新（互換性のため、パスのみ）
                settings.QuickAccessRecentFolderPaths = ordered.Select(x => x.Path).ToList();
                settingsService.SaveSettings(settings);
            }
            catch
            {
                // 保存に失敗しても UI を落とさない
            }
        }

        /// <summary>
        /// 現在のクイックアクセス（よく使うフォルダー）情報をスナップショットとして返します（頻度順）。
        /// </summary>
        public IReadOnlyList<QuickAccessFolderUsage> GetQuickAccessRecentFolderPathsSnapshot()
        {
            try
            {
                RestoreQuickAccessRecentFoldersFromSettings();
                var maxCount = GetQuickAccessRecentFoldersMaxCount();
                return _quickAccessFolderUsages.Values
                    .OrderByDescending(x => x.AccessCount)
                    .ThenByDescending(x => x.LastAccessedUtcTicks)
                    .ThenBy(x => x.Path, StringComparer.OrdinalIgnoreCase)
                    .Take(maxCount)
                    .Select(x => new QuickAccessFolderUsage
                    {
                        Path = x.Path,
                        AccessCount = x.AccessCount,
                        LastAccessedUtcTicks = x.LastAccessedUtcTicks
                    })
                    .ToList();
            }
            catch
            {
                return Array.Empty<QuickAccessFolderUsage>();
            }
        }

        private static string BuildFolderDisplayName(string folderPath)
        {
            try
            {
                var folderName = Path.GetFileName(folderPath);
                if (!string.IsNullOrEmpty(folderName))
                {
                    return folderName;
                }

                // ルートディレクトリの場合は、ドライブ名を使用
                var root = Path.GetPathRoot(folderPath);
                if (!string.IsNullOrEmpty(root))
                {
                    return root.TrimEnd('\\');
                }

                return folderPath;
            }
            catch
            {
                return folderPath;
            }
        }

        private static string NormalizeQuickAccessPath(string path)
        {
            path = path.Trim();
            try
            {
                if (Path.IsPathFullyQualified(path))
                    return Path.TrimEndingDirectorySeparator(Path.GetFullPath(path));
            }
            catch (Exception ex) when (ex is ArgumentException or NotSupportedException) { }
            // shell: and tag: containers are navigation identifiers, not disk paths.
            return path;
        }

        private void RegisterQuickAccessFolderAccess(string folderPath)
        {
            EnsureQuickAccessRestored();
            if (string.IsNullOrWhiteSpace(folderPath))
                return;

            // Each tab has a local snapshot, but all panes save through the same service.
            // Read its latest state before incrementing, so another tab's updates survive.
            RestoreQuickAccessRecentFoldersFromSettings();
            var path = NormalizeQuickAccessPath(folderPath);
            var nowTicks = DateTime.UtcNow.Ticks;

            if (_quickAccessFolderUsages.TryGetValue(path, out var existing))
            {
                existing.AccessCount = existing.AccessCount < int.MaxValue ? existing.AccessCount + 1 : int.MaxValue;
                existing.LastAccessedUtcTicks = nowTicks;
            }
            else
            {
                _quickAccessFolderUsages[path] = new QuickAccessFolderUsage
                {
                    Path = path,
                    AccessCount = 1,
                    LastAccessedUtcTicks = nowTicks
                };
            }

            TrimQuickAccessToMaxCount(GetQuickAccessRecentFoldersMaxCount());
        }

        private void TrimQuickAccessToMaxCount(int maxCount)
        {
            if (maxCount < 1) maxCount = 1;
            if (maxCount > 10) maxCount = 10;

            if (_quickAccessFolderUsages.Count <= maxCount)
                return;

            var keep = _quickAccessFolderUsages.Values
                .OrderByDescending(x => x.AccessCount)
                .ThenByDescending(x => x.LastAccessedUtcTicks)
                .ThenBy(x => x.Path, StringComparer.OrdinalIgnoreCase)
                .Take(maxCount)
                .Select(x => x.Path)
                .ToHashSet(StringComparer.OrdinalIgnoreCase);

            var toRemove = _quickAccessFolderUsages.Keys.Where(k => !keep.Contains(k)).ToList();
            foreach (var k in toRemove)
            {
                _quickAccessFolderUsages.Remove(k);
            }
        }

        private void EnsureQuickAccessRestored()
        {
            if (_isQuickAccessRestored)
                return;
            // 起動直後など DI の初期化タイミングによっては WindowSettingsService が取れない場合がある。
            // ここで復元済みフラグを立ててしまうと、以降二度と復元されずクイックアクセスが空のままになるため、
            // サービスが取得できたタイミングでのみ「復元済み」とする。
            var settingsService = _windowSettingsService ?? App.Services.GetService(typeof(WindowSettingsService)) as WindowSettingsService;
            if (settingsService == null)
                return;

            _isQuickAccessRestored = true;
            RestoreQuickAccessRecentFoldersFromSettings();
        }

        private void LoadHomeWidgetSettingsIfNeeded()
        {
            try
            {
                var settingsService = _windowSettingsService ?? App.Services.GetService(typeof(WindowSettingsService)) as WindowSettingsService;
                if (settingsService == null)
                    return;

                var settings = settingsService.GetSettings();
                IsNetworkPlacesWidgetEnabled = settings.IsNetworkPlacesWidgetEnabled;
                IsQuickAccessWidgetEnabled = settings.IsQuickAccessWidgetEnabled;
                IsRecentFilesWidgetEnabled = settings.IsRecentFilesWidgetEnabled;
            }
            catch
            {
                // ignore
            }
        }

        public void SetNetworkPlacesWidgetEnabled(bool enabled)
        {
            IsNetworkPlacesWidgetEnabled = enabled;
        }

        public void SetQuickAccessWidgetEnabled(bool enabled)
        {
            IsQuickAccessWidgetEnabled = enabled;

            // ホーム表示中なら即反映（表示/非表示に合わせてデータも更新）
            if (IsHomePage)
            {
                RequestHomeWidgetsRefresh();
            }
        }

        public void SetRecentFilesWidgetEnabled(bool enabled)
        {
            IsRecentFilesWidgetEnabled = enabled;

            if (IsHomePage)
            {
                RequestHomeWidgetsRefresh();
            }
        }

        [RelayCommand]
        private void DisableNetworkPlacesWidget()
        {
            try
            {
                var settingsService = _windowSettingsService ?? App.Services.GetService(typeof(WindowSettingsService)) as WindowSettingsService;
                if (settingsService == null)
                    return;

                var settings = settingsService.GetSettings();
                settings.IsNetworkPlacesWidgetEnabled = false;
                settingsService.SaveSettings(settings);

                IsNetworkPlacesWidgetEnabled = false;
            }
            catch
            {
                // ignore
            }
        }

        /// <summary>
        /// ドライブ情報を非同期で読み込みます（UIスレッドをブロックしない）
        /// </summary>
        private async Task LoadDrivesAsync(int? navigationRevision = null)
        {
            var owner = navigationRevision ?? _navigationUiRevision;
            // Dispatcherをキャッシュから使用
            var dispatcher = _cachedDispatcher ?? System.Windows.Application.Current?.Dispatcher;
            if (dispatcher == null)
                return;

            // UIスレッドでクリア
            await dispatcher.InvokeAsync(() => { if (!_isClosed && IsHomePage && owner == _navigationUiRevision) Drives.Clear(); });

            try
            {
                var drives = _fileSystemService.GetDrives();
                // リストの容量を事前に確保（通常のドライブ数は10個以下）
                var driveModels = new List<DriveInfoModel>(drives.Length);

                // バックグラウンドスレッドでドライブ情報を取得
                foreach (var drive in drives)
                {
                    if (_isClosed || owner != System.Threading.Volatile.Read(ref _navigationUiRevision)) return;
                    try
                    {
                        // ドライブ情報を非同期で取得（ネットワークドライブの応答待ちでUIスレッドをブロックしない）
                        var driveModel = await Task.Run(() =>
                        {
                            try
                            {
                                var driveInfo = new DriveInfo(drive);
                                // IsReadyプロパティの取得は同期的だが、ネットワークドライブの場合は時間がかかる可能性がある
                                // そのため、Task.Run内で実行してUIスレッドをブロックしない
                                if (driveInfo.IsReady)
                                {
                                    // プロパティアクセスをキャッシュ（高速化）
                                    var volumeLabel = driveInfo.VolumeLabel;
                                    var rootDirectory = driveInfo.RootDirectory;
                                    var totalSize = driveInfo.TotalSize;
                                    var freeSpace = driveInfo.AvailableFreeSpace;
                                    
                                    // 文字列操作を最適化（ZString.Concatを使用してボクシングを回避）
                                    var driveLetter = drive.TrimEnd('\\');
                                    var driveName = string.IsNullOrEmpty(volumeLabel)
                                        ? LocalizationHelper.GetString("LocalDisk", new object[] { driveLetter })
                                        : ZString.Concat(volumeLabel, " (", driveLetter, ")");
                                    
                                    return new DriveInfoModel
                                    {
                                        Name = driveName,
                                        Path = rootDirectory.FullName,
                                        VolumeLabel = volumeLabel,
                                        TotalSize = totalSize,
                                        FreeSpace = freeSpace
                                    };
                                }
                                return null;
                            }
                            catch
                            {
                                return null;
                            }
                        });

                        if (driveModel != null)
                        {
                            driveModels.Add(driveModel);
                        }
                    }
                    catch
                    {
                        // ドライブにアクセスできない場合はスキップ
                        continue;
                    }
                }

                // UIスレッドで一括追加
                // プロパティアクセスをキャッシュ（高速化）
                await dispatcher.InvokeAsync(() =>
                {
                    var drives = Drives;
                    if (_isClosed || !IsHomePage || owner != _navigationUiRevision) return;
                    foreach (var model in driveModels)
                    {
                        drives.Add(model);
                    }
                });
            }
            catch (Exception)
            {
                // エラーハンドリング
            }
        }

        internal string? RecentItemsDirectoryOverride { get; set; }

        /// <summary>
        /// 最近使用したファイルを読み込みます
        /// </summary>
        private void LoadRecentFiles()
        {
            RecentFilesList.Clear();
            if (!IsRecentFilesWidgetEnabled) return;
            foreach (var item in ReadRecentFiles(_recentFiles.ToArray(), RecentItemsDirectoryOverride ?? Environment.GetFolderPath(Environment.SpecialFolder.Recent), RecentShortcutResolver, CancellationToken.None)) RecentFilesList.Add(item);
        }

        private static List<FileSystemItem> ReadRecentFiles(IReadOnlyList<FileSystemItem> recentHistory, string recentDirectory, Func<string, string?> resolveShortcut, CancellationToken ct)
        {
            var recentFilesList = new List<FileSystemItem>();
            const int maxItems = 10;
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            // 1) アプリ内の最近使用（セッション内）
            var recentFilesCount = recentHistory.Count;
            var validFiles = new List<FileSystemItem>(maxItems);
            for (int i = 0; i < recentFilesCount && validFiles.Count < maxItems; i++)
            {
                ct.ThrowIfCancellationRequested();
                var file = recentHistory[i];
                var fullPath = file.FullPath;
                if (string.IsNullOrWhiteSpace(fullPath))
                    continue;

                // ファイルのみ表示（RecentFiles なのでディレクトリは除外）
                if (file.IsDirectory)
                    continue;

                if (File.Exists(fullPath))
                {
                    if (seen.Add(fullPath))
                        validFiles.Add(file);
                }
            }
            foreach (var file in validFiles)
            {
                recentFilesList.Add(file);
            }

            // 2) Windows の「最近使った項目」（Recent Items フォルダー）から補完
            if (recentFilesList.Count < maxItems)
            {
                try
                {
                    var recentDir = recentDirectory;
                    if (!string.IsNullOrWhiteSpace(recentDir) && Directory.Exists(recentDir))
                    {
                        // .lnk の更新日時が新しい順で拾う（必要件数より多めに見て欠損を吸収）
                        var candidates = new DirectoryInfo(recentDir)
                            .EnumerateFiles("*.lnk", SearchOption.TopDirectoryOnly)
                            .OrderByDescending(f => f.LastWriteTimeUtc)
                            .Take(maxItems * 6);

                        foreach (var lnk in candidates)
                        {
                            ct.ThrowIfCancellationRequested();
                            if (recentFilesList.Count >= maxItems)
                                break;

                            var targetPath = resolveShortcut(lnk.FullName);
                            if (string.IsNullOrWhiteSpace(targetPath))
                                continue;

                            if (!File.Exists(targetPath))
                                continue;

                            if (!seen.Add(targetPath))
                                continue;

                            try
                            {
                                var fi = new FileInfo(targetPath);
                                recentFilesList.Add(new FileSystemItem
                                {
                                    Name = fi.Name,
                                    FullPath = fi.FullName,
                                    Extension = fi.Extension,
                                    Size = fi.Length,
                                    LastModified = fi.LastWriteTime,
                                    IsDirectory = false,
                                    Attributes = fi.Attributes
                                });
                            }
                            catch
                            {
                                // ignore invalid entry
                            }
                        }
                    }
                }
                catch
                {
                    // ignore
                }
            }
            return recentFilesList;
        }

        #endregion

        #region 最近使用したファイル

        /// <summary>
        /// ファイルを最近使用したファイルリストに追加します
        /// </summary>
        /// <param name="filePath">ファイルパス</param>
        public void AddToRecentFiles(string filePath)
        {
            try
            {
                var fileInfo = new FileInfo(filePath);
                var item = new FileSystemItem
                {
                    Name = fileInfo.Name,
                    FullPath = fileInfo.FullName,
                    Extension = fileInfo.Extension,
                    Size = fileInfo.Length,
                    LastModified = fileInfo.LastWriteTime,
                    IsDirectory = false,
                    Attributes = fileInfo.Attributes
                };

                // Compare canonical paths and remove any duplicates from earlier versions.
                var filePathSpan = item.FullPath.AsSpan();
                var filePathLength = filePathSpan.Length;
                var recentFilesCount = _recentFiles.Count;
                for (int i = recentFilesCount - 1; i >= 0; i--)
                {
                    var fullPath = _recentFiles[i].FullPath;
                    var fullPathSpan = fullPath.AsSpan();
                    // 長さチェックを先に行う（高速化）
                    if (fullPathSpan.Length == filePathLength && 
                        fullPathSpan.CompareTo(filePathSpan, StringComparison.OrdinalIgnoreCase) == 0)
                    {
                        _recentFiles.RemoveAt(i);
                    }
                }
                // 先頭に追加
                _recentFiles.Insert(0, item);
                // 最大20件まで保持
                // Countプロパティを一度だけ取得してキャッシュ（パフォーマンス向上）
                // 注意：recentFilesCountは既に上で定義されているため、新しい変数名を使用
                var currentRecentFilesCount = _recentFiles.Count;
                if (currentRecentFilesCount > 20)
                {
                    _recentFiles.RemoveRange(20, currentRecentFilesCount - 20);
                }

                // ホームページ表示中の場合は更新
                if (IsHomePage)
                {
                    RequestHomeWidgetsRefresh();
                }
            }
            catch
            {
                // エラーハンドリング
            }
        }

        #endregion

        #region ドライブ操作

        /// <summary>
        /// ドライブ一覧を表示します（後方互換性のため残す）
        /// </summary>
        /// <param name="addToHistory">履歴に追加するかどうか</param>
        public void NavigateToDrives(bool addToHistory = true)
        {
            NavigateToHome(addToHistory);
        }

        #endregion

        #region ソート

        /// <summary>
        /// 指定された列でソートします
        /// </summary>
        /// <param name="columnName">ソートする列名（"Name", "Size", "Type"/"Extension", "DateModified"/"LastModified", "DateCreated", "Ascending", "Descending"）</param>
        public void SortByColumn(string columnName)
        {
            // ソート方向の変更を処理
            if (columnName == "Ascending")
            {
                _sortAscending = true;
                SortItems();
                return;
            }
            else if (columnName == "Descending")
            {
                _sortAscending = false;
                SortItems();
                return;
            }

            // 列名のマッピング（UIから渡される名前を内部の列名に変換）
            string mappedColumnName = columnName switch
            {
                "Type" => "Extension",
                "DateModified" => "LastModified",
                "DateCreated" => "LastModified", // DateCreatedプロパティがないため、LastModifiedを使用
                "DeletedDate" => "DeletedDate",
                _ => columnName
            };

            // 同じ列をクリックした場合はソート方向を反転
            if (_sortColumn == mappedColumnName)
            {
                _sortAscending = !_sortAscending;
            }
            else
            {
                _sortColumn = mappedColumnName;
                _sortAscending = true;
            }

            // 現在のアイテムをソート
            SortItems();
        }

        /// <summary>
        /// アイテムを現在のソート設定に基づいてソートします
        /// </summary>
        private void SortItems()
        {
            PendingSort = SortItemsAsync();
        }

        /// <summary>
        /// アイテムリストを並列でソートします（超高速化：大量のアイテム用）
        /// </summary>
        /// <param name="itemList">ソートするアイテムリスト</param>
        private void SortItemListParallel(List<FileSystemItem> itemList)
        {
            if (itemList.Count == 0) return;
            var itemsArray = itemList.ToArray();
            Array.Sort(itemsArray, CreateItemComparison());
            itemList.Clear();
            itemList.AddRange(itemsArray);
        }

        /// <summary>
        /// 現在の列・方向で、フォルダー優先の共通比較を使用します。
        /// </summary>
        private void SortItemList(List<FileSystemItem> itemList)
        {
            if (itemList.Count == 0) return;
            itemList.Sort(CreateItemComparison());
        }

        private Comparison<FileSystemItem> CreateItemComparison()
        {
            // 比較の途中にUI側でソート状態が変わっても、一回のソートでは同じ規則を使用する。
            var column = _sortColumn;
            var ascending = _sortAscending;
            return (x, y) =>
            {
                // ビュー・列・昇降順によらず、フォルダー群は常にファイル群より前に置く。
                if (x.IsDirectory != y.IsDirectory) return x.IsDirectory ? -1 : 1;
                int result = column switch
                {
                    "Size" => x.Size.CompareTo(y.Size),
                    "Extension" => string.Compare(x.Extension, y.Extension, StringComparison.OrdinalIgnoreCase),
                    "LastModified" => x.LastModified.CompareTo(y.LastModified),
                    "DeletedDate" => x.DeletedDate.CompareTo(y.DeletedDate),
                    _ => string.Compare(x.Name, y.Name, StringComparison.OrdinalIgnoreCase)
                };
                if (result == 0) result = string.Compare(x.Name, y.Name, StringComparison.OrdinalIgnoreCase);
                if (result == 0) result = string.Compare(x.FullPath, y.FullPath, StringComparison.OrdinalIgnoreCase);
                if (result == 0) result = x.DeletedDate.CompareTo(y.DeletedDate);
                // フォルダー優先の比較はここに含めず、グループ内の順序だけを反転する。
                return ascending ? result : -result;
            };
        }

        /// <summary>
        /// グループ化を設定します
        /// </summary>
        /// <param name="groupBy">グループ化の種類（"None", "Name", "Type", "DateModified"）</param>
        public void SetGroupBy(string groupBy)
        {
            _groupBy = groupBy;
            IsGroupingEnabled = groupBy != "None";
            UpdateGrouping();
        }

        /// <summary>
        /// グループ化を更新します
        /// </summary>
        private void UpdateGrouping()
        {
            if (_itemsViewSource?.View == null)
            {
                return;
            }

            var view = _itemsViewSource.View;

            // 既存のグループ化をクリア
            view.GroupDescriptions.Clear();

            // グループ化が"None"の場合は何もしない
            if (_groupBy == "None")
            {
                view.Refresh();
                IsGroupingEnabled = false; // グループ化が無効になったことを通知
                // FilteredItemsViewの変更通知を発生させてListViewを更新
                OnPropertyChanged(nameof(FilteredItemsView));
                return;
            }

            // グループ化の種類に応じてGroupDescriptionを追加
            PropertyGroupDescription? groupDescription = _groupBy switch
            {
                "Name" => new PropertyGroupDescription("Name", new NameGroupConverter()),
                "Type" => new PropertyGroupDescription("Extension", new TypeGroupConverter()),
                "DateModified" => new PropertyGroupDescription("LastModified", new DateModifiedGroupConverter()),
                _ => null
            };

            if (groupDescription != null)
            {
                view.GroupDescriptions.Add(groupDescription);
                
                // グループ化を適用するためにViewを更新
                view.Refresh();
                
                IsGroupingEnabled = true; // グループ化が有効になったことを通知
                
                // FilteredItemsViewの変更通知を発生させてListViewを更新
                OnPropertyChanged(nameof(FilteredItemsView));
                
                // 更新後のグループ情報を確認
                if (view.Groups != null)
                {
                    foreach (CollectionViewGroup group in view.Groups)
                    {
                    }
                }
            }
            else
            {
                IsGroupingEnabled = false; // グループ化が無効になったことを通知
                // FilteredItemsViewの変更通知を発生させてListViewを更新
                OnPropertyChanged(nameof(FilteredItemsView));
            }
        }

        /// <summary>
        /// 名前によるグループ化用のコンバーター
        /// </summary>
        private class NameGroupConverter : System.Windows.Data.IValueConverter
        {
            public object Convert(object value, Type targetType, object parameter, System.Globalization.CultureInfo culture)
            {
                if (value is string name && !string.IsNullOrEmpty(name))
                {
                    // 最初の文字でグループ化（大文字小文字を区別しない）
                    char firstChar = char.ToUpperInvariant(name[0]);
                    string result = char.IsLetter(firstChar) ? firstChar.ToString() :
                                    char.IsDigit(firstChar) ? "0-9" : "#";
                    return result;
                }
                return "?";
            }

            public object ConvertBack(object value, Type targetType, object parameter, System.Globalization.CultureInfo culture)
            {
                throw new NotImplementedException();
            }
        }

        /// <summary>
        /// 種類によるグループ化用のコンバーター
        /// </summary>
        private class TypeGroupConverter : System.Windows.Data.IValueConverter
        {
            public object Convert(object value, Type targetType, object parameter, System.Globalization.CultureInfo culture)
            {
                if (value is string extension)
                {
                    if (string.IsNullOrEmpty(extension))
                        return LocalizationHelper.GetString("Folder");
                    
                    // 拡張子を大文字にして返す（例: .txt -> .TXT）
                    return extension.ToUpperInvariant();
                }
                return LocalizationHelper.GetString("Folder");
            }

            public object ConvertBack(object value, Type targetType, object parameter, System.Globalization.CultureInfo culture)
            {
                throw new NotImplementedException();
            }
        }

        /// <summary>
        /// 変更日時によるグループ化用のコンバーター
        /// </summary>
        private class DateModifiedGroupConverter : System.Windows.Data.IValueConverter
        {
            public object Convert(object value, Type targetType, object parameter, System.Globalization.CultureInfo culture)
            {
                if (value is DateTime dateModified)
                {
                    var now = DateTime.Now;
                    var today = now.Date;
                    var yesterday = today.AddDays(-1);
                    var thisWeek = today.AddDays(-(int)today.DayOfWeek);
                    var thisMonth = new DateTime(now.Year, now.Month, 1);
                    var thisYear = new DateTime(now.Year, 1, 1);

                    var dateModifiedDate = dateModified.Date;

                    if (dateModifiedDate == today)
                        return LocalizationHelper.GetString("Today");
                    else if (dateModifiedDate == yesterday)
                        return LocalizationHelper.GetString("Yesterday");
                    else if (dateModifiedDate >= thisWeek)
                        return LocalizationHelper.GetString("ThisWeek");
                    else if (dateModifiedDate >= thisMonth)
                        return LocalizationHelper.GetString("ThisMonth");
                    else if (dateModifiedDate >= thisYear)
                        return LocalizationHelper.GetString("ThisYear");
                    else
                        return LocalizationHelper.GetString("Older");
                }
                return "?";
            }

            public object ConvertBack(object value, Type targetType, object parameter, System.Globalization.CultureInfo culture)
            {
                throw new NotImplementedException();
            }
        }

        /// <summary>
        /// Shellフォルダー（shell:で始まるパス）からアイテムを取得します
        /// </summary>
        /// <param name="shellPath">Shellパス（例: shell:RecycleBinFolder）</param>
        /// <returns>アイテムのコレクション</returns>
        private IEnumerable<FileSystemItem> GetShellFolderItems(string shellPath)
        {
            // 容量を事前に確保してメモリ再割り当てを削減（高速化）
            // 初期容量は平均的なShellフォルダーのサイズを想定
            var items = new List<FileSystemItem>(32);
            
            try
            {
                if (string.Equals(shellPath, "shell:RecycleBinFolder", StringComparison.OrdinalIgnoreCase))
                {
                    return GetRecycleBinItems();
                }

                // Shell32 COMを使用してShellフォルダーにアクセス
                Type? shellType = Type.GetTypeFromProgID("Shell.Application");
                if (shellType != null)
                {
                    object? shell = Activator.CreateInstance(shellType);
                    if (shell != null)
                    {
                        // Shellフォルダーを取得
                        object? shellFolder = shellType.InvokeMember(
                            "NameSpace",
                            System.Reflection.BindingFlags.InvokeMethod,
                            null,
                            shell,
                            new object[] { shellPath });

                        if (shellFolder != null)
                        {
                            // フォルダー内のアイテムを取得
                            object? folderItems = shellFolder.GetType().InvokeMember(
                                "Items",
                                System.Reflection.BindingFlags.GetProperty,
                                null,
                                shellFolder,
                                null);

                            if (folderItems != null)
                            {
                                // 型情報をキャッシュしてパフォーマンスを向上
                                var folderItemsType = folderItems.GetType();
                                var countResult = folderItemsType.InvokeMember(
                                    "Count",
                                    System.Reflection.BindingFlags.GetProperty,
                                    null,
                                    folderItems,
                                    null);
                                if (countResult is null)
                                {
                                    return items;
                                }
                                int count = (int)countResult;

                                // 容量を事前に確保（既に初期化されているが、必要に応じて拡張される）
                                if (count > items.Capacity)
                                {
                                    items.Capacity = count;
                                }

                                // BindingFlagsをキャッシュ
                                const System.Reflection.BindingFlags GetPropertyFlags = System.Reflection.BindingFlags.GetProperty;
                                const System.Reflection.BindingFlags InvokeMethodFlags = System.Reflection.BindingFlags.InvokeMethod;

                                // 配列を再利用（値は毎回更新されるが、配列オブジェクト自体は再利用）
                                object[] indexArgs = new object[1];
                                
                                for (int i = 0; i < count; i++)
                                {
                                    try
                                    {
                                        indexArgs[0] = i;
                                        object? item = folderItemsType.InvokeMember(
                                            "Item",
                                            InvokeMethodFlags,
                                            null,
                                            folderItems,
                                            indexArgs);

                                        if (item != null)
                                        {
                                            // 型情報をキャッシュ
                                            var itemType = item.GetType();
                                            
                                            // パスを取得（COMオブジェクトのプロパティは通常nullを返さないため、null許容演算子を使用）
                                            var pathObj = itemType.InvokeMember(
                                                "Path",
                                                GetPropertyFlags,
                                                null,
                                                item,
                                                null);
                                            string path = pathObj as string ?? string.Empty;

                                            // 名前を取得
                                            string name = (string)itemType.InvokeMember(
                                                "Name",
                                                GetPropertyFlags,
                                                null,
                                                item,
                                                null)!;

                                            // サイズを取得（ファイルの場合）
                                            long size = 0;
                                            try
                                            {
                                                object? sizeObj = itemType.InvokeMember(
                                                    "Size",
                                                    GetPropertyFlags,
                                                    null,
                                                    item,
                                                    null);
                                                if (sizeObj != null)
                                                {
                                                    size = Convert.ToInt64(sizeObj);
                                                }
                                            }
                                            catch
                                            {
                                                // サイズが取得できない場合は0のまま
                                            }

                                            // 最終更新日時を取得
                                            DateTime lastModified = DateTime.MinValue;
                                            try
                                            {
                                                object? dateObj = itemType.InvokeMember(
                                                    "ModifyDate",
                                                    GetPropertyFlags,
                                                    null,
                                                    item,
                                                    null);
                                                if (dateObj != null)
                                                {
                                                    lastModified = Convert.ToDateTime(dateObj);
                                                }
                                            }
                                            catch
                                            {
                                                // 日時が取得できない場合はMinValueのまま
                                            }

                                            // ディレクトリかどうかを判定（高速化：Directory.Existsを避けて拡張子から推測）
                                            // COMオブジェクトから取得したパスは通常有効なので、拡張子の有無で判定
                                            string extension = Path.GetExtension(name);
                                            bool isDirectory = string.IsNullOrEmpty(extension);
                                            
                                            // サイズが0で拡張子がない場合はディレクトリとみなす（高速化のためDirectory.Existsは呼ばない）
                                            // パスにドットが含まれていない場合もディレクトリの可能性が高い
                                            if (!isDirectory && size == 0)
                                            {
                                                // パスにドットが含まれていない、または最後のスラッシュより後にドットがない場合はディレクトリ
                                                int lastSlashIndex = path.LastIndexOf('\\');
                                                if (lastSlashIndex < 0)
                                                {
                                                    lastSlashIndex = path.LastIndexOf('/');
                                                }
                                                int lastDotIndex = path.LastIndexOf('.');
                                                if (lastDotIndex < lastSlashIndex || lastDotIndex == -1)
                                                {
                                                    isDirectory = true;
                                                }
                                            }

                                            items.Add(new FileSystemItem
                                            {
                                                Name = name,
                                                FullPath = path,
                                                Extension = isDirectory ? string.Empty : extension,
                                                Size = size,
                                                LastModified = lastModified,
                                                IsDirectory = isDirectory,
                                                Attributes = FileAttributes.Normal
                                            });
                                        }
                                    }
                                    catch
                                    {
                                        // 個別のアイテムの取得に失敗した場合はスキップ
                                        continue;
                                    }
                                }
                            }
                        }
                    }
                }
            }
            catch
            {
                // エラーハンドリング：空のリストを返す
            }

            return items
                .OrderByDescending(x => x.DeletedDate)
                .ToList();
        }

        /// <summary>
        /// ごみ箱のアイテムを取得します（元の場所・削除日時を含む）
        /// </summary>
        private IEnumerable<FileSystemItem> GetRecycleBinItems()
        {
            var items = new List<FileSystemItem>(64);
            object? shell = null;
            object? recycleBin = null;
            object? recycleItems = null;

            try
            {
                Type? shellType = Type.GetTypeFromProgID("Shell.Application");
                if (shellType == null)
                    return items;

                shell = Activator.CreateInstance(shellType);
                if (shell == null)
                    return items;

                dynamic dynamicShell = shell;
                recycleBin = dynamicShell.NameSpace(10); // 10 = Recycle Bin
                if (recycleBin == null)
                    return items;

                dynamic dynamicRecycleBin = recycleBin;
                recycleItems = dynamicRecycleBin.Items();
                if (recycleItems == null)
                    return items;

                dynamic dynamicItems = recycleItems;
                int count;
                try
                {
                    count = dynamicItems.Count;
                }
                catch
                {
                    return items;
                }

                for (int i = 0; i < count; i++)
                {
                    object? itemObj;
                    try
                    {
                        itemObj = dynamicItems.Item(i);
                    }
                    catch
                    {
                        continue;
                    }

                    if (itemObj == null)
                        continue;

                    dynamic item = itemObj;

                    string name = SafeToString(item.Name) ?? string.Empty;
                    string originalPath = SafeToString(TryGetExtendedProperty(item, "System.Recycle.OriginalLocation"))
                        ?? SafeToString(dynamicRecycleBin.GetDetailsOf(item, 1))
                        ?? string.Empty;
                    string deletedDateText = SafeToString(dynamicRecycleBin.GetDetailsOf(item, 2)) ?? string.Empty;
                    DateTime deletedDate = TryToDateTimeFromObject(TryGetExtendedProperty(item, "System.Recycle.DateDeleted"))
                        ?? TryToDateTime(deletedDateText)
                        ?? DateTime.MinValue;

                    long size = TryToLong(item.Size);
                    bool isDirectory = false;
                    try
                    {
                        isDirectory = item.IsFolder;
                    }
                    catch
                    {
                        isDirectory = string.IsNullOrEmpty(Path.GetExtension(name));
                    }

                    string extension = isDirectory ? string.Empty : Path.GetExtension(name);
                    string fullPath = string.IsNullOrEmpty(originalPath)
                        ? (SafeToString(item.Path) ?? string.Empty)
                        : originalPath;

                    if (!string.IsNullOrEmpty(originalPath))
                    {
                        var originalFileName = Path.GetFileName(originalPath);
                        if (!string.Equals(originalFileName, name, StringComparison.OrdinalIgnoreCase))
                        {
                            fullPath = Path.Combine(originalPath, name);
                        }
                    }

                    items.Add(new FileSystemItem
                    {
                        Name = name,
                        FullPath = fullPath,
                        Extension = extension,
                        Size = size,
                        LastModified = deletedDate,
                        IsDirectory = isDirectory,
                        Attributes = FileAttributes.Normal,
                        OriginalPath = originalPath,
                        DeletedDate = deletedDate,
                        DeletedDateText = deletedDateText
                    });
                }
            }
            catch
            {
                // ごみ箱の取得に失敗した場合は空のリストを返す
            }

            return items;
        }

        private static string? SafeToString(object? value)
        {
            try { return value?.ToString(); } catch { return null; }
        }

        private static object? TryGetExtendedProperty(dynamic dynamicItem, string propertyName)
        {
            try { return dynamicItem.ExtendedProperty(propertyName); } catch { return null; }
        }

        private static DateTime? TryToDateTime(string? value)
        {
            if (string.IsNullOrWhiteSpace(value))
                return null;

            if (DateTime.TryParse(value, CultureInfo.CurrentCulture, DateTimeStyles.AllowWhiteSpaces, out var dt))
            {
                return dt;
            }

            if (DateTime.TryParse(value, CultureInfo.InvariantCulture, DateTimeStyles.AllowWhiteSpaces, out dt))
            {
                return dt;
            }

            return null;
        }

        private static DateTime? TryToDateTimeFromObject(object? value)
        {
            if (value == null)
                return null;

            if (value is DateTime dt)
                return dt;

            if (value is string s)
                return TryToDateTime(s);

            try
            {
                return Convert.ToDateTime(value, CultureInfo.CurrentCulture);
            }
            catch
            {
                return null;
            }
        }

        private static long TryToLong(object? value)
        {
            try
            {
                if (value == null) return 0;
                if (value is long l) return l;
                if (value is int i) return i;
                if (value is double d) return Convert.ToInt64(d);

                var s = value.ToString();
                if (string.IsNullOrWhiteSpace(s)) return 0;
                if (long.TryParse(s, NumberStyles.AllowThousands, CultureInfo.CurrentCulture, out var parsed))
                    return parsed;
            }
            catch
            {
                // ignore
            }
            return 0;
        }

        /// <summary>
        /// Shellフォルダーの取得をSTAスレッドで実行します
        /// </summary>
        private Task<IEnumerable<FileSystemItem>> GetShellFolderItemsAsync(string shellPath, CancellationToken cancellationToken)
        {
            var tcs = new TaskCompletionSource<IEnumerable<FileSystemItem>>(TaskCreationOptions.RunContinuationsAsynchronously);
            var thread = new Thread(() =>
            {
                try
                {
                    if (cancellationToken.IsCancellationRequested)
                    {
                        tcs.TrySetResult(Array.Empty<FileSystemItem>());
                        return;
                    }
                    var items = GetShellFolderItems(shellPath);
                    tcs.TrySetResult(items);
                }
                catch
                {
                    tcs.TrySetResult(Array.Empty<FileSystemItem>());
                }
            })
            {
                IsBackground = true
            };
            thread.SetApartmentState(ApartmentState.STA);
            thread.Start();

            if (cancellationToken.CanBeCanceled)
            {
                cancellationToken.Register(() => tcs.TrySetResult(Array.Empty<FileSystemItem>()));
            }

            return tcs.Task;
        }

        #endregion

        #region FileSystemWatcher

        internal void InvokeForPathChange(Action action)
        {
            var dispatcher = _cachedDispatcher ?? System.Windows.Application.Current?.Dispatcher;
            if (dispatcher != null && !dispatcher.CheckAccess()) dispatcher.Invoke(action);
            else action();
        }

        private bool _watcherSuspendedForPathChange;

        internal bool SuspendForPathChange()
        {
            var watched = _fileSystemWatcher != null;
            _watcherSuspendedForPathChange = true;
            _navigationCancellationTokenSource?.Cancel();
            CleanupFileSystemWatcher();
            return watched;
        }

        internal void ResumeAfterPathChange(bool watched, bool refresh = false)
        {
            _watcherSuspendedForPathChange = false;
            if (watched) UpdateFileSystemWatcher(CurrentPath);
            if (watched && refresh) ScheduleRefresh();
        }

        /// <summary>
        /// FileSystemWatcherを更新します
        /// </summary>
        /// <param name="path">監視するパス</param>
        private void UpdateFileSystemWatcher(string? path)
        {
            if (_isClosed || _watcherSuspendedForPathChange) return;
            // 既存のFileSystemWatcherを停止して破棄
            if (_fileSystemWatcher != null)
            {
                _fileSystemWatcher.EnableRaisingEvents = false;
                _fileSystemWatcher.Dispose();
                _fileSystemWatcher = null;
            }

            // パスが空の場合は監視しない
            if (string.IsNullOrEmpty(path))
                return;
            if (NetworkBrowserService.IsNetworkContainer(path) || NetworkBrowserService.IsUnc(path)) return;
            
            // パスが空でない場合は、IsHomePageの状態に関係なく監視する
            // これは、NavigateToHome()が呼ばれた直後にCurrentPathが変更された場合のタイミング問題を回避するため
            // ホームページの場合は、NavigateToHome()内でCleanupFileSystemWatcher()が呼ばれるため、ここでは監視を開始する

            // パスが存在しない場合は監視しない
            if (!Directory.Exists(path))
                return;

            try
            {
                // 新しいFileSystemWatcherを作成
                _fileSystemWatcher = new FileSystemWatcher(path)
                {
                    // 内容・属性の変更も一覧のサイズ、更新日時、プレビューに反映する。
                    NotifyFilter = NotifyFilters.FileName | NotifyFilters.DirectoryName |
                                   NotifyFilters.Size | NotifyFilters.LastWrite | NotifyFilters.Attributes,
                    IncludeSubdirectories = false,
                    EnableRaisingEvents = true,
                    // バッファサイズを増やしてイベントの損失を防ぐ（デフォルトは8KB、最大64KB）
                    InternalBufferSize = 32768 // 32KB
                };

                // イベントハンドラーを登録
                _fileSystemWatcher.Created += OnFileSystemChanged;
                _fileSystemWatcher.Deleted += OnFileSystemChanged;
                _fileSystemWatcher.Renamed += OnFileSystemRenamed;
                _fileSystemWatcher.Changed += OnFileSystemChanged;
                
                // エラーイベントも処理（ネットワークドライブなどで発生する可能性がある）
                _fileSystemWatcher.Error += OnFileSystemWatcherError;
            }
            catch
            {
                // エラーが発生した場合は監視を無効化
                _fileSystemWatcher?.Dispose();
                _fileSystemWatcher = null;
            }
        }

        /// <summary>
        /// ファイルシステムの変更イベントハンドラー
        /// </summary>
        private void OnFileSystemChanged(object sender, FileSystemEventArgs e)
        {
            // FileSystemWatcherは既にCurrentPathを監視しているので、
            // イベントが発生したということは、そのディレクトリ内で何かが変更されたということ
            // パスの比較は不要（FileSystemWatcherが監視しているディレクトリ内の変更のみが通知される）
            if (!string.IsNullOrEmpty(CurrentPath))
            {
                // Deleted は別フォルダーへの移動でも発生する。タグは移動処理で更新し、
                // 存在しないパスはタグ一覧の読み込み時に除外する。
                // スロットリング：一定時間内の複数のイベントを1つにまとめる
                ScheduleRefresh();
            }
        }

        /// <summary>
        /// ファイルシステムのリネームイベントハンドラー
        /// </summary>
        private void OnFileSystemRenamed(object sender, RenamedEventArgs e)
        {
            // リネーム編集中もDB更新は必要。一覧の更新だけを末尾で抑制する。
            // FileSystemWatcherは既にCurrentPathを監視しているので、
            // イベントが発生したということは、そのディレクトリ内で何かが変更されたということ
            // パスの比較は不要（FileSystemWatcherが監視しているディレクトリ内の変更のみが通知される）
            if (!string.IsNullOrEmpty(CurrentPath))
            {
                // パス変更（リネーム/移動）をDBに反映（タグ割当が切れないようにする）
                _ = Task.Run(async () =>
                {
                    try
                    {
                        await UpdateTagsAfterRenameAsync(e.OldFullPath, e.FullPath).ConfigureAwait(false);
                    }
                    catch
                    {
                        // ignore
                    }
                });

                // 編集中も通知は保持し、一覧更新はタイマー側で編集終了まで待つ。
                ScheduleRefresh();
            }
        }

        protected virtual async Task UpdateTagsAfterRenameAsync(string oldPath, string newPath)
        {
            var dbPath = DbInitializer.GetDbPath();
            if (!File.Exists(dbPath))
                return;

            await using var conn = new SqliteConnection($"Data Source={dbPath}");
            await conn.OpenAsync().ConfigureAwait(false);
            await TagAssignmentsRepository.UpdatePathAsync(conn, oldPath, newPath).ConfigureAwait(false);
        }

        /// <summary>
        /// FileSystemWatcherのエラーイベントハンドラー
        /// </summary>
        private void OnFileSystemWatcherError(object sender, System.IO.ErrorEventArgs e)
        {
            if (_isClosed || !ReferenceEquals(sender, _fileSystemWatcher)) return;
            // エラーが発生した場合、FileSystemWatcherを再初期化する
            // ネットワークドライブなどで接続が切れた場合などに発生する可能性がある
            var currentPath = CurrentPath;
            if (!string.IsNullOrEmpty(currentPath))
            {
                // 少し待ってから再初期化（エラーが一時的な場合がある）
                var dispatcher = _cachedDispatcher ?? System.Windows.Application.Current?.Dispatcher;
                if (dispatcher != null)
                {
                    dispatcher.BeginInvoke(new System.Action(() =>
                    {
                        // キュー待ちの間にタブ終了・移動・監視の交換があった場合は旧通知を無視する。
                        if (_isClosed || !ReferenceEquals(sender, _fileSystemWatcher) ||
                            !string.Equals(CurrentPath, currentPath, StringComparison.OrdinalIgnoreCase)) return;
                        // FileSystemWatcherを再初期化
                        UpdateFileSystemWatcher(currentPath);
                        // バッファ超過などで取りこぼした変更も、一覧の再読み込みで回収する。
                        ScheduleRefresh();
                    }), System.Windows.Threading.DispatcherPriority.Background);
                }
            }
        }

        private bool IsItemsViewEditing => _isRenaming ||
            (FilteredItemsView is IEditableCollectionView editable &&
             (editable.IsEditingItem || editable.IsAddingNew));

        /// <summary>
        /// リフレッシュをスケジュールします（スロットリング付き）
        /// </summary>
        private void ScheduleRefresh()
        {
            if (_isClosed) return;
            // 既にリフレッシュが保留中の場合は何もしない
            if (_refreshPending)
                return;

            _refreshPending = true;

            // UIスレッドでタイマーを作成・操作する必要がある
            var dispatcher = _cachedDispatcher ?? System.Windows.Application.Current?.Dispatcher;
            if (dispatcher == null)
            {
                _refreshPending = false;
                return;
            }

            // UIスレッドで実行
            dispatcher.BeginInvoke(new System.Action(() =>
            {
                if (_isClosed) return;
                // タイマーが存在しない場合は作成
                if (_refreshTimer == null)
                {
                    _refreshTimer = new System.Windows.Threading.DispatcherTimer
                    {
                        Interval = TimeSpan.FromMilliseconds(500) // 500ms間隔で更新
                    };
                    _refreshTimer.Tick += async (s, e) =>
                    {
                        if (_isClosed)
                        {
                            _refreshTimer?.Stop();
                            return;
                        }
                        // 編集中はタイマーと保留状態を維持し、終了後にまとめて反映する。
                        if (IsItemsViewEditing) return;
                        _refreshTimer.Stop();
                        _refreshPending = false;
                        
                        // 現在のパスが空でない場合、リフレッシュを実行
                        // 現在のディレクトリが削除された場合でも、Refresh()内で適切に処理される
                        // FileSystemWatcherからの自動更新なので、プログレスリングは表示しない
                        if (!string.IsNullOrEmpty(CurrentPath))
                        {
                            try
                            {
                                // Refresh()は非同期メソッドなので、awaitを使用
                                // FileSystemWatcherからの自動更新なので、プログレスリングは表示しない
                                await Refresh(showProgressRing: false);
                            }
                            catch
                            {
                                // リフレッシュに失敗した場合（ディレクトリが削除されたなど）、
                                // ホームページに戻る
                                if (!IsHomePage)
                                {
                                    NavigateToHome();
                                }
                            }
                        }
                    };
                }

                // タイマーをリセットして再開始
                _refreshTimer.Stop();
                _refreshTimer.Start();
            }), System.Windows.Threading.DispatcherPriority.Background);
        }

        /// <summary>
        /// 閉じたタブの読み込み・プレビュー・監視を終了します。
        /// </summary>
        internal void CleanupTabResources()
        {
            CancelPendingUiWork();
            CleanupStatusBar();
            _isClosed = true;
            _navigationCancellationTokenSource?.Cancel();
            _navigationCancellationTokenSource?.Dispose();
            _navigationCancellationTokenSource = null;
            _loadingIndicatorNonce++;
            IsLoading = false;
            _isNavigating = false;
            ClearPreview();
            CleanupFileSystemWatcher();
        }

        /// <summary>
        /// FileSystemWatcherをクリーンアップします。
        /// </summary>
        internal void CleanupFileSystemWatcher()
        {
            if (_fileSystemWatcher != null)
            {
                // イベントハンドラーを解除
                _fileSystemWatcher.Created -= OnFileSystemChanged;
                _fileSystemWatcher.Deleted -= OnFileSystemChanged;
                _fileSystemWatcher.Renamed -= OnFileSystemRenamed;
                _fileSystemWatcher.Changed -= OnFileSystemChanged;
                _fileSystemWatcher.Error -= OnFileSystemWatcherError;
                
                _fileSystemWatcher.EnableRaisingEvents = false;
                _fileSystemWatcher.Dispose();
                _fileSystemWatcher = null;
            }

            if (_refreshTimer != null)
            {
                _refreshTimer.Stop();
                _refreshTimer = null;
            }

            _refreshPending = false;
        }

        #endregion

        #region コピー/ペースト操作

        /// <summary>
        /// 選択されたアイテムをコピーします
        /// </summary>
        [RelayCommand]
        private void CopyItems()
        {
            if (IsNetworkContainer) return;
            // 複数選択を優先、なければ単一選択を使用
            var itemsToCopy = SelectedItems.Count > 0 ? SelectedItems : 
                             (SelectedItem != null ? new ObservableCollection<FileSystemItem> { SelectedItem } : new ObservableCollection<FileSystemItem>());
            
            if (itemsToCopy.Count == 0)
            {
                return;
            }

            try
            {
                // StringCollectionを作成
                var fileList = new System.Collections.Specialized.StringCollection();
                foreach (var item in itemsToCopy)
                {
                    if (item != null && !string.IsNullOrEmpty(item.FullPath))
                    {
                        fileList.Add(item.FullPath);
                    }
                }
                
                if (fileList.Count == 0)
                {
                    return;
                }
                
                // クリップボードをクリアしてから設定（既存のデータを削除）
                System.Windows.Clipboard.Clear();
                
                // Windows標準のFileDrop形式を直接設定（シェルコンテキストメニューで認識される）
                // SetFileDropListを使用（内部的にCF_HDROP形式を設定）
                // 注意: SetFileDropListを呼び出すと、クリップボードの内容が上書きされるため、
                // FastExplorer独自の形式は保持できないが、Windows標準のシェルコンテキストメニューで
                // 正しく認識される
                System.Windows.Clipboard.SetFileDropList(fileList);
                
                // 容量を事前に確保してメモリ再割り当てを削減（高速化）
                var fileListCount = fileList.Count;
                var fileArray = new string[fileListCount];
                for (int i = 0; i < fileListCount; i++)
                {
                    fileArray[i] = fileList[i] ?? string.Empty;
                }
                
                // クリップボードの内容を確認
                var clipboardData = System.Windows.Clipboard.GetDataObject();
                var hasFileDrop = clipboardData?.GetDataPresent(System.Windows.DataFormats.FileDrop);
                _ = hasFileDrop;
                
                // FastExplorer独自の形式も設定（Ctrl+Vでの貼り付け時に使用）
                // ただし、SetFileDropListの後に設定すると、Windows標準のシェルコンテキストメニューで
                // 認識されなくなる可能性があるため、コメントアウト
                // var dataObject = new System.Windows.DataObject();
                // dataObject.SetData(FastExplorerClipboardFormat, true);
                // System.Windows.Clipboard.SetDataObject(dataObject, copy: true);
                
            }
            catch (Exception)
            {
                // エラーハンドリング
            }
        }

        /// <summary>
        /// 選択されたアイテムを切り取ります
        /// </summary>
        [RelayCommand]
        private void CutItems()
        {
            if (IsNetworkContainer) return;
            // 複数選択を優先、なければ単一選択を使用
            var itemsToCut = SelectedItems.Count > 0 ? SelectedItems : 
                            (SelectedItem != null ? new ObservableCollection<FileSystemItem> { SelectedItem } : new ObservableCollection<FileSystemItem>());
            
            if (itemsToCut.Count == 0)
            {
                return;
            }

            try
            {
                // StringCollectionを作成
                var fileList = new System.Collections.Specialized.StringCollection();
                foreach (var item in itemsToCut)
                {
                    if (item != null && !string.IsNullOrEmpty(item.FullPath))
                    {
                        fileList.Add(item.FullPath);
                    }
                }
                
                if (fileList.Count == 0)
                {
                    return;
                }
                
                // クリップボードをクリアしてから設定（既存のデータを削除）
                System.Windows.Clipboard.Clear();
                
                // DataObjectを作成して、FileDropとFastExplorerCutFormatの両方を設定
                var dataObject = new System.Windows.DataObject();
                
                // Windows標準のFileDrop形式を設定（シェルコンテキストメニューで認識される）
                dataObject.SetFileDropList(fileList);
                
                // FastExplorer独自の形式も設定（Ctrl+Vでの貼り付け時に使用）
                dataObject.SetData(FastExplorerCutFormat, true);
                
                // クリップボードに設定
                System.Windows.Clipboard.SetDataObject(dataObject, copy: true);
                
                // 容量を事前に確保してメモリ再割り当てを削減（高速化）
                var fileListCount = fileList.Count;
                var fileArray = new string[fileListCount];
                for (int i = 0; i < fileListCount; i++)
                {
                    fileArray[i] = fileList[i] ?? string.Empty;
                }
                
                // クリップボードの内容を確認
                var clipboardData = System.Windows.Clipboard.GetDataObject();
                var hasFileDrop = clipboardData?.GetDataPresent(System.Windows.DataFormats.FileDrop);
                var hasCutFormat = clipboardData?.GetDataPresent(FastExplorerCutFormat);
                _ = hasFileDrop;
                _ = hasCutFormat;
                
            }
            catch (Exception)
            {
                // エラーハンドリング
            }
        }

        /// <summary>
        /// クリップボードからアイテムを貼り付けます
        /// </summary>
        [RelayCommand]
        private async Task PasteItems()
        {
            if (IsNetworkContainer) return;
            if (string.IsNullOrEmpty(CurrentPath) || IsHomePage) return;
            var dataObject = System.Windows.Clipboard.GetDataObject();
            if (dataObject != null) await PasteItemsAsync(dataObject);
        }

        internal async Task PasteItemsAsync(System.Windows.IDataObject dataObject)
        {
            if (IsNetworkContainer) return;
            // 操作開始時の貼り付け先を保持し、途中のタブ移動に影響されないようにする。
            var pasteTargetPath = CurrentPath;
            UndoRedoService? undoRedoService = null;
            var undoOperations = new List<IUndoableOperation>();
            try
            {
                // 現在のパスが空の場合はホームページなので、貼り付けできない
                if (string.IsNullOrEmpty(pasteTargetPath) || IsHomePage)
                {
                    return;
                }

                // ファイルドロップリストを取得
                System.Collections.Specialized.StringCollection? fileList = null;
                
                // DataObjectの場合はGetFileDropListを使用
                if (dataObject is System.Windows.DataObject dataObj)
                {
                    try
                    {
                        fileList = dataObj.GetFileDropList();
                    }
                    catch
                    {
                        // GetFileDropListが失敗した場合は、GetDataを使用
                    }
                }
                
                // GetFileDropListが使用できない場合、または失敗した場合はGetDataを使用
                if (fileList == null || fileList.Count == 0)
                {
                    if (dataObject.GetDataPresent(System.Windows.DataFormats.FileDrop))
                    {
                        try
                        {
                            var data = dataObject.GetData(System.Windows.DataFormats.FileDrop);
                            if (data != null)
                            {
                                // string[]として取得を試みる（WPFの標準形式）
                                if (data is string[] stringArray)
                                {
                                    fileList = new System.Collections.Specialized.StringCollection();
                                    fileList.AddRange(stringArray);
                                }
                                // StringCollectionとして取得を試みる
                                else if (data is System.Collections.Specialized.StringCollection stringCollection)
                                {
                                    fileList = stringCollection;
                                }
                            }
                        }
                        catch
                        {
                            // エラーが発生した場合はスキップ
                        }
                    }
                }
                
                // ファイルリストが取得できない場合は終了
                if (fileList == null || fileList.Count == 0)
                {
                    return;
                }
                
                // カット操作かどうかを判定
                // 仕様: Ctrl+X/Vで切り取り貼り付けする場合、ドライブが異なる場合はコピー、同じ場合は移動
                bool hasCutFormat = dataObject.GetDataPresent(FastExplorerCutFormat);
                

                // 各ファイル/フォルダを処理
                var dispatcher = _cachedDispatcher ??= System.Windows.Application.Current?.Dispatcher;
                if (dispatcher == null)
                    return;

                undoRedoService = App.Services.GetService(typeof(UndoRedoService)) as UndoRedoService;
                bool applyToAll = false; // 「すべて『はい』」フラグ
                var pasteSources = TransferSource.Capture(fileList.Cast<string>());
                foreach (var source in pasteSources)
                {
                    if (!source.IsOriginal) continue;
                    var sourcePath = source.FullPath;
                    if (string.IsNullOrEmpty(Path.GetFileName(sourcePath)))
                        continue;

                    // ソースパスが存在するか確認
                    if (!File.Exists(sourcePath) && !Directory.Exists(sourcePath))
                    {
                        continue;
                    }

                    // 同じパスの場合はスキップ
                    if (string.Equals(sourcePath, pasteTargetPath, StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }

                    // 親ディレクトリが同じ場合の処理
                    var sourceParent = Path.GetDirectoryName(sourcePath);
                    // 項目ごとに判定し、実際のコピー・移動と履歴の種類を一致させる。
                    bool isCutOperation = hasCutFormat && !ExplorerPageViewModel.IsDifferentDrive(sourcePath, pasteTargetPath);
                    
                    // カット操作の場合、同じフォルダ内への移動はスキップ（移動先が同じなので意味がない）
                    if (isCutOperation && string.Equals(sourceParent, pasteTargetPath, StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }
                    
                    // コピー操作の場合、同じフォルダ内へのコピーは許可する（重複ファイル名の場合は上書きまたは名前変更される）
                    // このチェックは削除して、コピー操作を許可する

                    if (isCutOperation)
                    {
                        // 無限ループ防止: 移動先が移動元のサブディレクトリの場合はエラーダイアログを表示
                        if (Directory.Exists(sourcePath))
                        {
                            var sourcePathFull = Path.GetFullPath(sourcePath).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
                            var destinationPathFull = Path.GetFullPath(Path.Combine(pasteTargetPath, Path.GetFileName(sourcePath))).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
                            
                            // 移動先が移動元のサブディレクトリの場合はエラーダイアログを表示（無限ループ防止）
                            if (destinationPathFull.StartsWith(sourcePathFull + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase) || 
                                destinationPathFull.StartsWith(sourcePathFull + Path.AltDirectorySeparatorChar, StringComparison.OrdinalIgnoreCase))
                            {
                                // エラーダイアログを表示
                                var uiDispatcher = _cachedDispatcher ?? Application.Current?.Dispatcher;
                                if (uiDispatcher == null)
                                    return;

                                await uiDispatcher.InvokeAsync(async () =>
                                {
                                    var mainWindow = System.Windows.Application.Current?.MainWindow;
                                    if (mainWindow == null)
                                        return;

                                    var messageBox = new MessageBox
                                    {
                                        Title = LocalizationHelper.GetString("MoveErrorTitle", "移動エラー"),
                                        Content = string.Format(
                                            LocalizationHelper.GetString("SubfolderMoveError", "受け側のフォルダーは、送り側フォルダーのサブフォルダーです。\n\n送り側: {0}\n受け側: {1}"),
                                            sourcePath, destinationPathFull),
                                        PrimaryButtonText = LocalizationHelper.GetString("OK", "OK"),
                                        Owner = mainWindow
                                    };
                                    await messageBox.ShowDialogAsync();
                                });
                                
                                continue;
                            }
                        }
                        
                        // カット操作：移動
                        var targetPath = Path.Combine(pasteTargetPath, Path.GetFileName(sourcePath));
                        bool destinationExisted = File.Exists(targetPath) || Directory.Exists(targetPath);
                        bool isDirectory = Directory.Exists(sourcePath);
                        var moveHistory = undoRedoService != null && !destinationExisted
                            ? MoveOperation.FromPending(sourcePath, targetPath, isDirectory, _fileSystemService) : null;
                        var success = await Task.Run(() => _fileSystemService.MoveItemAsync(sourcePath, pasteTargetPath));
                        if (!success)
                        {
                            // エラーメッセージを表示（必要に応じて）
                            continue;
                        }
                        if (undoRedoService != null && moveHistory != null)
                            undoOperations.Add(moveHistory);
                        
                        // FileSystemWatcherが自動的に更新するため、ItemsMovedイベントの発行は不要
                    }
                    else
                    {
                        // コピー操作：コピー
                        // ログ出力は不要
                        
                        var fileName = Path.GetFileName(sourcePath);
                        var destinationPath = Path.Combine(pasteTargetPath, fileName);
                        var finalDestinationPath = destinationPath;
                        
                        // コピー元とコピー先が同じフォルダかどうか
                        bool isSameFolder = string.Equals(sourceParent, pasteTargetPath, StringComparison.OrdinalIgnoreCase);
                        
                        // コピー先に同名ファイルが存在するかどうか（フォルダーは除く）
                        bool destinationFileExists = File.Exists(destinationPath);
                        bool destinationDirExists = Directory.Exists(destinationPath);
                        bool allowFileOverwrite = !isSameFolder && destinationFileExists && applyToAll;
                        FilePublication? copyPublication = allowFileOverwrite
                            ? await Task.Run(() => new FilePublication(destinationPath, overwrite: true)) : null;
                        
                        // 仕様: 同じフォルダ内へのコピー（Ctrl+C/V）は「 - コピー」を付ける
                        // 異なるフォルダへのコピーで同名ファイルが存在する場合は上書き確認ダイアログを表示
                        // Windows標準の動作: フォルダーが存在する場合は確認ダイアログを表示せずに自動的にマージ
                        if (isSameFolder)
                        {
                            // 同じフォルダ内へのコピー: 常に「 - コピー」を付ける（Windows 11の動作）
                            // ログ出力は不要
                            
                            var directory = Path.GetDirectoryName(destinationPath);
                            string copySuffix = LocalizationHelper.GetString("CopySuffix");
                            
                            // ファイルとフォルダーで処理を分ける
                            if (File.Exists(sourcePath))
                            {
                                // ファイルの場合
                                var nameWithoutExtension = Path.GetFileNameWithoutExtension(fileName);
                                var extension = Path.GetExtension(fileName);
                                
                                // 元のファイル名から「 - コピー」や「 - コピー (n)」を除去してベース名を取得
                                string baseName = nameWithoutExtension;
                                
                                // 「 - コピー (n)」の形式をチェック（多言語対応）
                                var matchWithNumber = System.Text.RegularExpressions.Regex.Match(
                                    nameWithoutExtension,
                                    @"^(.+?)\s*-\s*(コピー|Copy| - Copy)\s*\((\d+)\)$",
                                    System.Text.RegularExpressions.RegexOptions.IgnoreCase);
                                if (matchWithNumber.Success)
                                {
                                    baseName = matchWithNumber.Groups[1].Value;
                                }
                                else if (nameWithoutExtension.EndsWith(copySuffix, StringComparison.OrdinalIgnoreCase))
                                {
                                    baseName = nameWithoutExtension.Substring(0, nameWithoutExtension.Length - copySuffix.Length);
                                }
                                
                                // ベース名に「 - コピー」を付けたファイルが既に存在するかチェック
                                string firstCopyName = $"{baseName}{copySuffix}{extension}";
                                string firstCopyPath = Path.Combine(directory ?? pasteTargetPath, firstCopyName);
                                bool firstCopyExists = File.Exists(firstCopyPath) || Directory.Exists(firstCopyPath);
                                
                                // 「 - コピー」が既に存在する場合は番号を付ける（(2)から始める）
                                string newName;
                                if (firstCopyExists)
                                {
                                    int counter = 2;
                                    do
                                    {
                                        newName = $"{baseName}{copySuffix} ({counter}){extension}";
                                        finalDestinationPath = Path.Combine(directory ?? pasteTargetPath, newName);
                                        counter++;
                                    } while (File.Exists(finalDestinationPath) || Directory.Exists(finalDestinationPath));
                                }
                                else
                                {
                                    newName = $"{baseName}{copySuffix}{extension}";
                                    finalDestinationPath = Path.Combine(directory ?? pasteTargetPath, newName);
                                    
                                    int counter = 2;
                                    while (File.Exists(finalDestinationPath) || Directory.Exists(finalDestinationPath))
                                    {
                                        newName = $"{baseName}{copySuffix} ({counter}){extension}";
                                        finalDestinationPath = Path.Combine(directory ?? pasteTargetPath, newName);
                                        counter++;
                                    }
                                }
                            }
                            else if (Directory.Exists(sourcePath))
                            {
                                // フォルダーの場合
                                // フォルダー名から「 - コピー」や「 - コピー (n)」を除去してベース名を取得
                                string baseName = fileName;
                                
                                // 「 - コピー (n)」の形式をチェック（多言語対応）
                                var matchWithNumber = System.Text.RegularExpressions.Regex.Match(
                                    fileName,
                                    @"^(.+?)\s*-\s*(コピー|Copy| - Copy)\s*\((\d+)\)$",
                                    System.Text.RegularExpressions.RegexOptions.IgnoreCase);
                                if (matchWithNumber.Success)
                                {
                                    baseName = matchWithNumber.Groups[1].Value;
                                }
                                else if (fileName.EndsWith(copySuffix, StringComparison.OrdinalIgnoreCase))
                                {
                                    baseName = fileName.Substring(0, fileName.Length - copySuffix.Length);
                                }
                                
                                // ベース名に「 - コピー」を付けたフォルダーが既に存在するかチェック
                                string firstCopyName = $"{baseName}{copySuffix}";
                                string firstCopyPath = Path.Combine(directory ?? pasteTargetPath, firstCopyName);
                                bool firstCopyExists = Directory.Exists(firstCopyPath) || File.Exists(firstCopyPath);
                                
                                // 「 - コピー」が既に存在する場合は番号を付ける（(2)から始める）
                                string newName;
                                if (firstCopyExists)
                                {
                                    int counter = 2;
                                    do
                                    {
                                        newName = $"{baseName}{copySuffix} ({counter})";
                                        finalDestinationPath = Path.Combine(directory ?? pasteTargetPath, newName);
                                        counter++;
                                    } while (Directory.Exists(finalDestinationPath) || File.Exists(finalDestinationPath));
                                }
                                else
                                {
                                    newName = $"{baseName}{copySuffix}";
                                    finalDestinationPath = Path.Combine(directory ?? pasteTargetPath, newName);
                                    
                                    int counter = 2;
                                    while (Directory.Exists(finalDestinationPath) || File.Exists(finalDestinationPath))
                                    {
                                        newName = $"{baseName}{copySuffix} ({counter})";
                                        finalDestinationPath = Path.Combine(directory ?? pasteTargetPath, newName);
                                        counter++;
                                    }
                                }
                            }
                            
                            // ログ出力は不要
                        }
                        else if (destinationFileExists && !applyToAll)
                        {
                            var (confirmedSource, confirmedDestination) = await Task.Run(() =>
                                (FileVersion.Capture(sourcePath), FileVersion.Capture(destinationPath)));
                            copyPublication = FilePublication.FromConfirmedVersion(destinationPath, confirmedDestination);
                            // 異なるフォルダへのコピーで同名ファイルが存在する場合: 上書き確認ダイアログを表示
                            // フォルダーが存在する場合は確認ダイアログを表示しない（Windows標準の動作）
                            // ログ出力は不要
                            
                            var uiDispatcher = _cachedDispatcher ?? System.Windows.Application.Current?.Dispatcher;
                            if (uiDispatcher == null)
                            {
                                continue;
                            }

                            var resultTask = uiDispatcher.InvokeAsync(async () =>
                            {
                                var mainWindow = System.Windows.Application.Current?.MainWindow;
                                if (mainWindow == null)
                                    return "No";

                                var contentDialogHost = mainWindow.FindName("RootContentDialog") as Wpf.Ui.Controls.ContentDialogHost;
                                
                                if (contentDialogHost != null)
                                {
                                    try
                                    {
                                        if (!uiDispatcher.CheckAccess() || contentDialogHost.Parent == null)
                                            throw new InvalidOperationException();

                                        var dialogService = new Wpf.Ui.ContentDialogService();
                                        dialogService.SetDialogHost(contentDialogHost);

                                        var dialog = new Wpf.Ui.Controls.ContentDialog
                                        {
                                            Title = LocalizationHelper.GetString("FileOverwriteConfirmTitle", "ファイルの上書き確認"),
                                            Content = new System.Windows.Controls.TextBlock
                                            {
                                                Text = string.Format(
                                                    LocalizationHelper.GetString("FileOverwriteConfirmMessage", "同じ名前のファイルが既に存在します。\n\nコピー元:\n{0}\n\nコピー先:\n{1}\n\n上書きしますか？"),
                                                    sourcePath, destinationPath),
                                                TextWrapping = System.Windows.TextWrapping.Wrap,
                                                Margin = new System.Windows.Thickness(10)
                                            }
                                        };

                                        OverwriteConfirmation.Configure(dialog);
                                        var dialogResult = await dialogService.ShowAsync(dialog, System.Threading.CancellationToken.None);

                                        return OverwriteConfirmation.GetDecision(dialogResult);
                                    }
                                    catch
                                    {
                                        // フォールバック
                                    }
                                }

                                // フォールバック: WPF-UIのMessageBoxを使用
                                var messageBox = new MessageBox
                                {
                                    Title = LocalizationHelper.GetString("FileOverwriteConfirmTitle", "ファイルの上書き確認"),
                                    Content = string.Format(
                                        LocalizationHelper.GetString("FileOverwriteConfirmMessageFallback", 
                                            "同じ名前のファイルが既に存在します。\n\nコピー元:\n{0}\n\nコピー先:\n{1}\n\n上書きしますか？\n\n（すべて上書きする場合は「はい」を選択してください）"),
                                        sourcePath, destinationPath),
                                    PrimaryButtonText = LocalizationHelper.GetString("Yes", "はい"),
                                    CloseButtonText = LocalizationHelper.GetString("No", "いいえ"),
                                    Owner = mainWindow
                                };
                                var msgResult = await messageBox.ShowDialogAsync();

                                return msgResult == MessageBoxResult.Primary ? "Yes" : "No";
                            }, System.Windows.Threading.DispatcherPriority.Normal);

                            var result = await await resultTask;

                            // ユーザーが「いいえ」を選択した場合はスキップ
                            if ((result != "Yes" && result != "YesToAll") ||
                                !await Task.Run(() => confirmedSource.Matches(sourcePath) && confirmedDestination.Matches(destinationPath)))
                            {
                                // ログ出力は不要
                                continue;
                            }

                            // 「すべて『はい』」が選択された場合は、以降の上書きを許可
                            if (result == "YesToAll")
                            {
                                // ログ出力は不要
                                applyToAll = true;
                            }
                            
                            // 「はい」または「すべて『はい』」が選択された場合は上書き
                            finalDestinationPath = destinationPath;
                            allowFileOverwrite = true;
                        }
                        // 異なるフォルダへのコピーで同名ファイルが存在しない場合は、そのままの名称を使用（finalDestinationPath = destinationPath）
                        
                        // 無限ループ防止: コピー先がコピー元のサブディレクトリの場合はエラーダイアログを表示
                        if (Directory.Exists(sourcePath))
                        {
                            var sourcePathFull = Path.GetFullPath(sourcePath).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
                            var destinationPathFull = Path.GetFullPath(finalDestinationPath).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
                            
                            // コピー先がコピー元のサブディレクトリの場合はエラーダイアログを表示（無限ループ防止）
                            if (destinationPathFull.StartsWith(sourcePathFull + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase) || 
                                destinationPathFull.StartsWith(sourcePathFull + Path.AltDirectorySeparatorChar, StringComparison.OrdinalIgnoreCase))
                            {
                                // エラーダイアログを表示
                                var uiDispatcher = _cachedDispatcher ?? Application.Current?.Dispatcher;
                                if (uiDispatcher == null)
                                    return;

                                await uiDispatcher.InvokeAsync(async () =>
                                {
                                    var mainWindow = System.Windows.Application.Current?.MainWindow;
                                    if (mainWindow == null)
                                        return;

                                    var messageBox = new MessageBox
                                    {
                                        Title = LocalizationHelper.GetString("CopyErrorTitle", "コピーエラー"),
                                        Content = string.Format(
                                            LocalizationHelper.GetString("SubfolderCopyError", "受け側のフォルダーは、送り側フォルダーのサブフォルダーです。\n\n送り側: {0}\n受け側: {1}"),
                                            sourcePath, finalDestinationPath),
                                        PrimaryButtonText = LocalizationHelper.GetString("OK", "OK"),
                                        Owner = mainWindow
                                    };
                                    await messageBox.ShowDialogAsync();
                                });
                                
                                continue;
                            }
                        }
                        
                        // FileSystemServiceを使用してコピー（ファイルレベルの確認ダイアログを表示するため）
                        bool destinationExisted = File.Exists(finalDestinationPath) || Directory.Exists(finalDestinationPath);
                        bool isDirectory = Directory.Exists(sourcePath);
                        bool success;
                        CopyOperation? copyHistory = null;
                        if (File.Exists(sourcePath))
                        {
                            // ファイルの場合は直接コピー
                            success = await Task.Run(() =>
                            {
                                try
                                {
                                    if (copyPublication != null) copyHistory = FileTransfer.CopyFileChecked(sourcePath, finalDestinationPath, copyPublication, recordHistory: undoRedoService != null);
                                    else if (undoRedoService == null) FileTransfer.CopyFile(sourcePath, finalDestinationPath, overwrite: allowFileOverwrite);
                                    else copyHistory = FileTransfer.CopyFileWithHistory(sourcePath, finalDestinationPath, overwrite: allowFileOverwrite);
                                    return true;
                                }
                                catch (Exception)
                                {
                                    // ログ出力は不要
                                    return false;
                                }
                            });
                        }
                        else if (Directory.Exists(sourcePath))
                        {
                            if (!destinationExisted)
                            {
                                // 同一フォルダーの複製も、別フォルダーへの新規コピーも完成後に公開する。
                                success = await Task.Run(() =>
                                {
                                    try
                                    {
                                        if (undoRedoService == null) FileTransfer.CopyNewDirectory(sourcePath, finalDestinationPath);
                                        else copyHistory = FileTransfer.CopyNewDirectoryWithHistory(sourcePath, finalDestinationPath);
                                        return true;
                                    }
                                    catch { return false; }
                                });
                            }
                            else
                            {
                                // 既存フォルダーには、従来どおり確認付きで統合する。
                                success = await _fileSystemService.CopyItemAsync(sourcePath, Path.GetDirectoryName(finalDestinationPath) ?? pasteTargetPath, overwrite: applyToAll);
                            }
                        }
                        else
                        {
                            success = false;
                        }
                        
                        if (!success)
                        {
                            // ログ出力は不要
                            // エラーメッセージを表示（必要に応じて）
                            continue;
                        }
                        // ログ出力は不要
                        if (undoRedoService != null && !destinationExisted && copyHistory != null)
                            undoOperations.Add(copyHistory);
                    }
                }

                // 貼り付け後のリフレッシュ処理
                // 仕様: FileSystemWatcherでタブ内のファイルやフォルダーの増減を監視し、変化があった場合、タブを更新する
                // プログレスリングは表示しない
                // FileSystemWatcherが自動的にリフレッシュするため、ここでは明示的なリフレッシュは行わない
            }
            finally
            {
                // 後続項目が失敗しても、完了した新規コピー・移動はまとめて取り消せる。
                if (undoRedoService != null && undoOperations.Count > 0)
                {
                    undoRedoService.AddOperation(undoOperations.Count == 1
                        ? undoOperations[0]
                        : new BatchOperation(undoOperations, "貼り付け"));
                }
            }
        }

        /// <summary>
        /// ペースト可能かどうかを判定します
        /// </summary>
        public bool CanPaste()
        {
            try
            {
                // 現在のパスが空の場合はホームページなので、貼り付けできない
                if (string.IsNullOrEmpty(CurrentPath) || IsHomePage)
                    return false;

                // クリップボードからデータを取得
                var dataObject = System.Windows.Clipboard.GetDataObject();
                if (dataObject == null)
                    return false;

                // ファイルドロップリストまたはFastExplorer独自の形式が存在するかチェック
                return dataObject.GetDataPresent(System.Windows.DataFormats.FileDrop) ||
                       dataObject.GetDataPresent(FastExplorerClipboardFormat) ||
                       dataObject.GetDataPresent(FastExplorerCutFormat);
            }
            catch
            {
                return false;
            }
        }

        #endregion

        #region 新規作成操作

        /// <summary>
        /// 現在のディレクトリに新しいフォルダーを作成します
        /// </summary>
        [RelayCommand]
        private async Task CreateNewFolder()
        {
            if (IsNetworkContainer) return;
            // ホームページの場合は作成できない
            if (IsHomePage || string.IsNullOrEmpty(CurrentPath))
                return;

            var parent = CurrentPath;
            var revision = _navigationUiRevision;

            try
            {
                // 新しいフォルダーを作成
                var folderPath = await RunNewItemWorkAsync(() => _fileSystemService.CreateFolder(parent));
                if (folderPath == null || !CanPublishNewItem(parent, revision))
                    return;

                // リフレッシュして新しいフォルダーを表示
                var refresh = Refresh();
                revision = _navigationUiRevision;
                await refresh;

                if (!CanPublishNewItem(parent, revision)) return;

                // 作成されたフォルダーを選択してリネームモードを開始するためのイベントを発火
                // 実際のリネーム開始はExplorerPage.xaml.csで処理される
                OnNewItemCreated(folderPath);
            }
            catch (Exception)
            {
                // エラーハンドリング
            }
        }

        /// <summary>
        /// 現在のディレクトリに新しいファイルを作成します
        /// </summary>
        [RelayCommand]
        private async Task CreateNewFile()
        {
            if (IsNetworkContainer) return;
            // ホームページの場合は作成できない
            if (IsHomePage || string.IsNullOrEmpty(CurrentPath))
                return;

            var parent = CurrentPath;
            var revision = _navigationUiRevision;

            try
            {
                // 新しいファイルを作成
                var filePath = await RunNewItemWorkAsync(() => _fileSystemService.CreateFile(parent));
                if (filePath == null || !CanPublishNewItem(parent, revision))
                    return;

                // リフレッシュして新しいファイルを表示
                var refresh = Refresh();
                revision = _navigationUiRevision;
                await refresh;

                if (!CanPublishNewItem(parent, revision)) return;

                // 作成されたファイルを選択してリネームモードを開始するためのイベントを発火
                // 実際のリネーム開始はExplorerPage.xaml.csで処理される
                OnNewItemCreated(filePath);
            }
            catch (Exception)
            {
                // エラーハンドリング
            }
        }

        /// <summary>
        /// 新規アイテムが作成されたときに発生するイベント
        /// </summary>
        public event EventHandler<string>? NewItemCreated;

        /// <summary>
        /// 新規アイテム作成イベントを発火します
        /// </summary>
        /// <param name="itemPath">作成されたアイテムのパス</param>
        private void OnNewItemCreated(string itemPath)
        {
            NewItemCreated?.Invoke(this, itemPath);
        }

        private bool CanPublishNewItem(string parent, int revision)
            => !_isClosed && revision == _navigationUiRevision && !IsHomePage &&
                string.Equals(CurrentPath, parent, StringComparison.OrdinalIgnoreCase);

        #endregion

        #region 削除操作

        /// <summary>
        /// 選択されたアイテムを削除します
        /// </summary>
        /// <param name="parameter">削除するアイテムのリスト（nullの場合はSelectedItemsを使用）</param>
        [RelayCommand]
        private async Task DeleteItems(object? parameter)
        {
            if (IsNetworkContainer) return;
            // ホームページの場合は削除しない
            if (IsHomePage || string.IsNullOrEmpty(CurrentPath))
                return;

            // パラメータからアイテムリストを取得、またはSelectedItemsを使用
            List<FileSystemItem> itemsToDelete;
            var fixedTargets = parameter as DeleteTarget[];
            if (fixedTargets != null)
            {
                itemsToDelete = new List<FileSystemItem>();
            }
            else if (parameter is List<FileSystemItem> items)
            {
                itemsToDelete = items;
            }
            else if (parameter is ObservableCollection<FileSystemItem> observableItems)
            {
                // 容量を事前に確保してメモリ再割り当てを削減（高速化）
                var count = observableItems.Count;
                itemsToDelete = new List<FileSystemItem>(count);
                foreach (var item in observableItems)
                {
                    itemsToDelete.Add(item);
                }
            }
            else
            {
                // 複数選択を優先、なければ単一選択を使用
                if (SelectedItems.Count > 0)
                {
                    // 容量を事前に確保してメモリ再割り当てを削減（高速化）
                    var selectedCount = SelectedItems.Count;
                    itemsToDelete = new List<FileSystemItem>(selectedCount);
                    foreach (var item in SelectedItems)
                    {
                        itemsToDelete.Add(item);
                    }
                }
                else if (SelectedItem != null)
                {
                    itemsToDelete = new List<FileSystemItem>(1) { SelectedItem };
                }
                else
                {
                    itemsToDelete = new List<FileSystemItem>();
                }
            }

            // 確認中に選択やWatcherの項目パスが変わっても、確認した対象だけを削除する。
            var deleteTargets = fixedTargets ?? DeleteTarget.Capture(itemsToDelete);
            if (deleteTargets.Length == 0)
                return;

            // 削除確認ダイアログを表示
            string message;
            if (deleteTargets.Length == 1)
            {
                var itemName = deleteTargets[0].Name;
                message = LocalizationHelper.GetString("DeleteConfirmMessage", new object[] { itemName });
            }
            else
            {
                message = LocalizationHelper.GetString("DeleteConfirmMessageMultiple", new object[] { deleteTargets.Length });
            }

            // メッセージボックスを表示（UIスレッドで実行）
            var dispatcher = _cachedDispatcher ??= System.Windows.Application.Current?.Dispatcher;
            if (dispatcher == null)
                return;

            var resultTask = dispatcher.InvokeAsync(async () =>
            {
                var ownerWindow = System.Windows.Application.Current?.MainWindow;
                if (ownerWindow != null)
                {
                    ownerWindow.Activate();
                }

                var messageBox = new Wpf.Ui.Controls.MessageBox
                {
                    Title = LocalizationHelper.GetString("DeleteConfirmTitle"),
                    Content = message,
                    PrimaryButtonText = LocalizationHelper.GetString("Yes"),
                    CloseButtonText = LocalizationHelper.GetString("No"),
                    Owner = ownerWindow
                };

                return await messageBox.ShowDialogAsync();
            }, System.Windows.Threading.DispatcherPriority.Normal);

            var result = await await resultTask;

            if (result == Wpf.Ui.Controls.MessageBoxResult.Primary)
            {
                // ゴミ箱に移動
                var recycleBinService = App.Services.GetService(typeof(RecycleBinService)) as RecycleBinService;
                var undoRedoService = App.Services.GetService(typeof(UndoRedoService)) as UndoRedoService;
                var failedItems = new List<DeleteTarget>();

                foreach (var item in deleteTargets)
                {
                    var success = _fileSystemService.DeleteToRecycleBin(item);
                    if (success)
                    {
                        // Undo/Redo操作を記録
                        if (undoRedoService != null && recycleBinService != null)
                        {
                            var deleteOperation = new DeleteOperation(item.FullPath, item.IsDirectory, recycleBinService);
                            undoRedoService.AddOperation(deleteOperation);
                        }
                    }
                    else
                    {
                        failedItems.Add(item);
                    }
                }

                if (failedItems.Count == 0)
                {
                    // FileSystemWatcherが自動的に更新するため、明示的なリフレッシュやイベント発行は不要
                }
                else
                {
                    // 一部の削除に失敗した場合、エラーメッセージを表示
                    await dispatcher.InvokeAsync(async () =>
                    {
                        var errorOwnerWindow = System.Windows.Application.Current?.MainWindow;
                        if (errorOwnerWindow != null)
                        {
                            errorOwnerWindow.Activate();
                        }

                        string errorMessage = failedItems.Count == 1
                            ? LocalizationHelper.GetString("DeleteFailed", new object[] { failedItems[0].Name })
                            : LocalizationHelper.GetString("DeleteFailedMultiple", new object[] { failedItems.Count });

                        var errorMessageBox = new Wpf.Ui.Controls.MessageBox
                        {
                            Title = LocalizationHelper.GetString("Error"),
                            Content = errorMessage,
                            CloseButtonText = "OK",
                            Owner = errorOwnerWindow
                        };

                        await errorMessageBox.ShowDialogAsync();
                    });

                    // FileSystemWatcherが自動的に更新するため、明示的なリフレッシュやイベント発行は不要
                }
            }
            // 削除がキャンセルされた場合も、FileSystemWatcherが自動的に更新するため、何もしない
        }

        #endregion

        #region 名前変更操作

        /// <summary>
        /// リネーム処理の開始を通知します（FileSystemWatcherの更新を一時的に無効化するため）
        /// </summary>
        public void BeginRename()
        {
            _isRenaming = true;
        }

        /// <summary>
        /// リネーム処理の終了を通知します
        /// </summary>
        public void EndRename()
        {
            _isRenaming = false;
        }

        /// <summary>
        /// アイテムの名前を変更します
        /// </summary>
        /// <param name="parameter">(oldPath, newName)のタプル</param>
        [RelayCommand]
        private async Task RenameItem(object? parameter)
        {
            if (IsNetworkContainer) return;
            if (parameter is not (string oldPath, string newName))
                return;

            // ホームページの場合は名前変更しない
            if (IsHomePage || string.IsNullOrEmpty(CurrentPath))
                return;

            // 名前が空の場合はエラー
            if (string.IsNullOrWhiteSpace(newName))
                return;

            // 無効な文字が含まれていないかチェック
            var invalidChars = Path.GetInvalidFileNameChars();
            if (newName.IndexOfAny(invalidChars) >= 0)
            {
                await ShowErrorMessageAsync(LocalizationHelper.GetString("InvalidFileNameCharacters"));
                return;
            }

            // リネーム処理中フラグは既にCommitRename()で設定されている
            // EndRename()はCommitRename()側で管理されるため、ここでは呼ばない

            try
            {
                var directory = Path.GetDirectoryName(oldPath);
                if (directory == null)
                    return;

                var newPath = Path.Combine(directory, newName);

                // 同じ名前のファイル/フォルダーが存在するかチェック
                if ((File.Exists(newPath) || Directory.Exists(newPath)) && 
                    !string.Equals(oldPath, newPath, StringComparison.OrdinalIgnoreCase))
                {
                    await ShowErrorMessageAsync(LocalizationHelper.GetString("ItemAlreadyExists"));
                    return; // エラーを表示して終了（例外はスローしない）
                }

                // リネーム実行
                var renameOperation = RenameOperation.FromPending(oldPath, newPath, Directory.Exists(oldPath), _fileSystemService);
                var success = _fileSystemService.RenameItem(oldPath, newName);
                
                if (!success)
                {
                    await ShowErrorMessageAsync(LocalizationHelper.GetString("RenameFailed"));
                    return; // エラーを表示して終了（例外はスローしない）
                }

                // Undo/Redo操作を記録
                var undoRedoService = App.Services.GetService(typeof(UndoRedoService)) as UndoRedoService;
                if (undoRedoService != null)
                {
                    undoRedoService.AddOperation(renameOperation);
                }

                // リネーム処理が完了
                // アイテムの更新はCommitRename()側で行う（_originalFullPathを使用するため）
            }
            catch (Exception ex)
            {
                await ShowErrorMessageAsync(LocalizationHelper.GetString("RenameFailedWithError", new object[] { ex.Message }));
            }
        }

        /// <summary>
        /// リネームされたアイテムだけを更新します（全体のリフレッシュを避けてチラつきを防ぐ）
        /// </summary>
        /// <param name="oldPath">リネーム前のパス</param>
        /// <param name="newPath">リネーム後のパス</param>
        /// <returns>更新されたアイテム、見つからない場合はnull</returns>
        public FileSystemItem? UpdateRenamedItem(string oldPath, string newPath)
        {
            // UIスレッドで実行する必要がある
            var dispatcher = _cachedDispatcher ?? System.Windows.Application.Current?.Dispatcher;
            if (dispatcher == null)
                return null;

            FileSystemItem? updatedItem = null;
            dispatcher.Invoke(() =>
            {
                // Itemsコレクションからリネームされたアイテムを探す（oldPathで検索）
                // DataGridの編集モードではNameが更新されている可能性があるが、FullPathはまだoldPathの可能性がある
                var item = Items.FirstOrDefault(i => string.Equals(i.FullPath, oldPath, StringComparison.OrdinalIgnoreCase));
                
                // oldPathで見つからない場合は、名前で検索を試みる（フォールバック）
                if (item == null)
                {
                    var oldName = Path.GetFileName(oldPath);
                    item = Items.FirstOrDefault(i => string.Equals(i.Name, oldName, StringComparison.OrdinalIgnoreCase) && 
                                                     string.Equals(Path.GetDirectoryName(i.FullPath), Path.GetDirectoryName(oldPath), StringComparison.OrdinalIgnoreCase));
                }
                
                if (item != null)
                {
                    // アイテムのプロパティを更新
                    var newName = Path.GetFileName(newPath);
                    item.Name = newName;
                    item.FullPath = newPath;
                    
                    // 拡張子を更新
                    if (!item.IsDirectory)
                    {
                        item.Extension = Path.GetExtension(newPath);
                    }
                    
                    // CollectionViewSourceのViewをリフレッシュして、ソート順序を更新
                    // ※ DataGrid の EditItem トランザクション中は Refresh が例外になるため、必要なら遅延させる
                    TryRefreshItemsView();
                    
                    updatedItem = item;
                }
            });
            
            return updatedItem;
        }

        /// <summary>
        /// CollectionViewSourceのViewをリフレッシュします
        /// </summary>
        public void RefreshItemView()
        {
            var dispatcher = _cachedDispatcher ?? System.Windows.Application.Current?.Dispatcher;
            if (dispatcher == null)
                return;

            dispatcher.Invoke(() =>
            {
                TryRefreshItemsView();
            });
        }

        /// <summary>
        /// Items の CollectionView を安全に Refresh します。
        /// DataGrid の編集中（AddNew/EditItem）だと Refresh が例外になるため、必要なら遅延します。
        /// </summary>
        private void TryRefreshItemsView()
        {
            var view = _itemsViewSource?.View;
            if (view == null)
                return;

            // EditItem/AddNew 中は Refresh が InvalidOperationException になる
            if (view is IEditableCollectionView editable &&
                (editable.IsAddingNew || editable.IsEditingItem))
            {
                var dispatcher = _cachedDispatcher ?? System.Windows.Application.Current?.Dispatcher;
                if (dispatcher == null)
                    return;

                // 一旦 UI キューの後ろに回して、編集トランザクションが閉じてから Refresh
                dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Background, new Action(() =>
                {
                    try
                    {
                        var v2 = _itemsViewSource?.View;
                        if (v2 is IEditableCollectionView editable2 &&
                            (editable2.IsAddingNew || editable2.IsEditingItem))
                        {
                            return;
                        }
                        v2?.Refresh();
                    }
                    catch
                    {
                        // ignore
                    }
                }));

                return;
            }

            try
            {
                view.Refresh();
            }
            catch
            {
                // ignore
            }
        }

        /// <summary>
        /// エラーメッセージを表示します
        /// </summary>
        private async Task ShowErrorMessageAsync(string message)
        {
            var dispatcher = _cachedDispatcher ??= System.Windows.Application.Current?.Dispatcher;
            if (dispatcher == null)
                return;

            await dispatcher.InvokeAsync(async () =>
            {
                var ownerWindow = System.Windows.Application.Current?.MainWindow;
                if (ownerWindow != null)
                {
                    ownerWindow.Activate();
                }

                var messageBox = new Wpf.Ui.Controls.MessageBox
                {
                    Title = LocalizationHelper.GetString("Error"),
                    Content = message,
                    CloseButtonText = "OK",
                    Owner = ownerWindow
                };

                await messageBox.ShowDialogAsync();
            });
        }

        #endregion

        #region 検索・フィルター

        /// <summary>
        /// アイテムをフィルターします
        /// </summary>
        /// <param name="item">フィルターするアイテム</param>
        /// <returns>表示する場合はtrue、非表示の場合はfalse</returns>
        private bool FilterItem(object item)
        {
            if (item is not FileSystemItem fileItem)
                return false;

            if (!ShowHiddenFiles && fileItem.IsHidden) return false;

            // ファイル/フォルダーフィルター
            if (ShowFilesOnly && fileItem.IsDirectory)
                return false;
            
            if (ShowFoldersOnly && !fileItem.IsDirectory)
                return false;

            // 検索テキストフィルター
            if (string.IsNullOrWhiteSpace(SearchText))
                return true;

            var searchText = SearchText.Trim();

            if (searchText.IndexOf('*') >= 0 || searchText.IndexOf('?') >= 0)
                return System.IO.Enumeration.FileSystemName.MatchesSimpleExpression(searchText, fileItem.Name, ignoreCase: true);
            
            // 名前で検索（大文字小文字を区別しない）
            if (fileItem.Name.Contains(searchText, StringComparison.OrdinalIgnoreCase))
                return true;

            // 拡張子で検索（ドットなしで検索可能）
            if (!string.IsNullOrEmpty(fileItem.Extension))
            {
                var extension = fileItem.Extension.TrimStart('.');
                if (extension.Contains(searchText, StringComparison.OrdinalIgnoreCase))
                    return true;
            }

            return false;
        }

        /// <summary>
        /// フィルターを適用します
        /// </summary>
        private void ApplyFilter()
        {
            FilteredItemsView?.Refresh();
        }

        /// <summary>
        /// DataGrid/ListView の「一瞬空になる」ちらつきを避けるため、Items をクリアせずに差し替えます。
        /// </summary>
        private void ReplaceItemsInPlace(IReadOnlyList<FileSystemItem> newItems, CancellationToken ct)
        {
            if (ct.IsCancellationRequested)
                return;

            _isBulkUpdatingItems = true;
            try
            {
                var items = Items;
                var existing = items.GroupBy(item => item.FullPath, StringComparer.OrdinalIgnoreCase)
                    .Where(group => group.Count() == 1)
                    .ToDictionary(group => group.Key, group => group.First(), StringComparer.OrdinalIgnoreCase);
                foreach (var duplicates in newItems.GroupBy(item => item.FullPath, StringComparer.OrdinalIgnoreCase).Where(group => group.Count() > 1))
                    existing.Remove(duplicates.Key);
                for (int i = 0; i < newItems.Count; i++)
                {
                    var next = newItems[i];
                    if (existing.TryGetValue(next.FullPath, out var retained) && retained.IsDirectory == next.IsDirectory)
                    {
                        if (!ReferenceEquals(retained, next)) retained.RefreshFrom(next);
                        next = retained;
                    }
                    if (i < items.Count && ReferenceEquals(items[i], next)) continue;
                    var oldIndex = items.IndexOf(next);
                    if (oldIndex >= 0) items.Move(oldIndex, i);
                    else items.Insert(i, next);
                }
                while (items.Count > newItems.Count) items.RemoveAt(items.Count - 1);
            }
            finally
            {
                _isBulkUpdatingItems = false;
                ApplyFilter(); // 最後に1回だけ
                // ExplorerPageViewModel は Items の PropertyChanged でステータスバーを更新しているため、
                // コレクション内容変更後に明示的に通知する（Items.Count が 0 のままに見えるのを防ぐ）
                OnPropertyChanged(nameof(Items));
            }
        }

        /// <summary>
        /// 短時間で終わる処理ではProgressRingを表示しないように、一定時間遅延してからIsLoading=trueにします。
        /// </summary>
        private void StartLoadingIndicatorDelay(CancellationToken ct, int delayMs = 150)
        {
            var dispatcher = _cachedDispatcher ??= System.Windows.Application.Current?.Dispatcher;
            if (dispatcher == null)
                return;

            var nonce = ++_loadingIndicatorNonce;

            _ = Task.Run(async () =>
            {
                try
                {
                    await Task.Delay(delayMs, ct).ConfigureAwait(false);
                }
                catch
                {
                    return;
                }

                if (ct.IsCancellationRequested)
                    return;

                if (nonce != _loadingIndicatorNonce)
                    return;

                await dispatcher.InvokeAsync(() =>
                {
                    // ナビゲーションが完了/中断している場合は、遅延表示を出さない
                    if (!_isNavigating)
                        return;

                    if (!ct.IsCancellationRequested && nonce == _loadingIndicatorNonce)
                    {
                        IsLoading = true;
                    }
                }, System.Windows.Threading.DispatcherPriority.Background);
            });
        }

        /// <summary>
        /// 検索をクリアします
        /// </summary>
        [RelayCommand]
        private void ClearSearch()
        {
            SearchText = string.Empty;
            ShowFilesOnly = false;
            ShowFoldersOnly = false;
        }

        #endregion

        #region プレビュー機能

        /// <summary>
        /// プレビューを更新します
        /// </summary>
        private void UpdatePreview(bool forceReload = false)
        {
            if (_isClosed) return;
            // プレビューペインが非表示の場合は何もしない
            if (!IsPreviewPaneVisible)
            {
                ClearPreview();
                return;
            }

            // 選択されたアイテムを取得（複数選択の場合は最初のアイテム）
            var item = SelectedItems.Count > 0 ? SelectedItems[0] : SelectedItem;

            // アイテムが選択されていない、またはフォルダーの場合はプレビューをクリア
            if (item == null || item.IsDirectory || string.IsNullOrEmpty(item.FullPath))
            {
                ClearPreview();
                return;
            }

            // 同じファイルが選択されている場合は再読み込みしない
            if (!forceReload && string.Equals(_lastPreviewedFilePath, item.FullPath, StringComparison.OrdinalIgnoreCase))
            {
                return;
            }

            // 前回の読み込みをキャンセル
            _previewCancellationTokenSource?.Cancel();
            _previewCancellationTokenSource?.Dispose();
            _previewCancellationTokenSource = new CancellationTokenSource();

            PreviewItem = item;
            _lastPreviewedFilePath = item.FullPath;

            // ファイル拡張子を取得
            var extension = Path.GetExtension(item.FullPath);

            // 画像ファイルの場合
            if (ImageExtensions.Contains(extension))
            {
                _ = LoadImagePreviewAsync(item.FullPath, _previewCancellationTokenSource.Token);
            }
            // テキストファイルの場合
            else if (TextExtensions.Contains(extension))
            {
                _ = LoadTextPreviewAsync(item.FullPath, _previewCancellationTokenSource.Token);
            }
            // その他のファイルの場合
            else
            {
                PreviewType = PreviewType.None;
                PreviewImage = null;
                PreviewText = string.Empty;
            }
        }

        /// <summary>
        /// プレビューをクリアします
        /// </summary>
        private void ClearPreview()
        {
            PreviewItem = null;
            PreviewType = PreviewType.None;
            PreviewImage?.Freeze();
            PreviewImage = null;
            PreviewText = string.Empty;
            _lastPreviewedFilePath = null;
            _previewCancellationTokenSource?.Cancel();
            _previewCancellationTokenSource?.Dispose();
            _previewCancellationTokenSource = null;
        }

        /// <summary>
        /// 画像プレビューを非同期で読み込みます
        /// </summary>
        private async Task LoadImagePreviewAsync(string filePath, CancellationToken cancellationToken)
        {
            try
            {
                // キャンセルチェック
                cancellationToken.ThrowIfCancellationRequested();

                PreviewType = PreviewType.Image;
                PreviewText = string.Empty;

                // 既存の画像を解放
                var oldImage = PreviewImage;
                PreviewImage = null;
                oldImage?.Freeze();

                // バックグラウンドスレッドで画像を読み込み
                var bitmap = await Task.Run(() =>
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    var bmp = new BitmapImage();
                    bmp.BeginInit();
                    bmp.CacheOption = BitmapCacheOption.OnLoad;
                    bmp.CreateOptions = BitmapCreateOptions.IgnoreImageCache;
                    bmp.UriSource = new Uri(filePath);
                    bmp.DecodePixelWidth = 800; // プレビューサイズを制限してメモリ使用量を削減
                    bmp.EndInit();
                    bmp.Freeze();
                    return bmp;
                }, cancellationToken);

                // UIスレッドで更新
                if (!cancellationToken.IsCancellationRequested)
                {
                    PreviewImage = bitmap;
                }
                else
                {
                    bitmap?.Freeze();
                }
            }
            catch (OperationCanceledException)
            {
                // キャンセルされた場合は何もしない
            }
            catch
            {
                // 画像の読み込みに失敗した場合はプレビューをクリア
                if (!cancellationToken.IsCancellationRequested)
                {
                    PreviewType = PreviewType.None;
                    PreviewImage = null;
                    PreviewText = string.Empty;
                }
            }
        }

        /// <summary>
        /// テキストプレビューを非同期で読み込みます
        /// </summary>
        private async Task LoadTextPreviewAsync(string filePath, CancellationToken cancellationToken)
        {
            try
            {
                // キャンセルチェック
                cancellationToken.ThrowIfCancellationRequested();

                PreviewType = PreviewType.Text;
                PreviewImage = null;
                PreviewText = string.Empty;

                // バックグラウンドスレッドでファイル情報を取得
                var fileSize = await Task.Run(() => new FileInfo(filePath).Length, cancellationToken);
                const long maxFileSize = 10 * 1024 * 1024; // 10MB

                if (fileSize > maxFileSize)
                {
                    if (!cancellationToken.IsCancellationRequested)
                    {
                        PreviewText = LocalizationHelper.GetString("FileTooLargeForPreview", new object[] { fileSize / 1024 / 1024 });
                    }
                    return;
                }

                cancellationToken.ThrowIfCancellationRequested();

                // バックグラウンドスレッドでテキストファイルを読み込み（最初の1000行まで）
                var (text, truncated) = await Task.Run(() =>
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    // 容量を事前に確保してメモリ再割り当てを削減（高速化）
                    const int maxLines = 1000;
                    var lines = new List<string>(maxLines);
                    bool truncated = false;
                    foreach (var line in File.ReadLines(filePath))
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        if (lines.Count >= maxLines)
                        {
                            truncated = true;
                            break;
                        }
                        lines.Add(line);
                    }
                    // ZStringを使用してメモリ割り当てを削減（高速化）
                    using var sb = ZString.CreateStringBuilder();
                    var lineCount = lines.Count;
                    for (int i = 0; i < lineCount; i++)
                    {
                        if (i > 0)
                            sb.Append(Environment.NewLine);
                        sb.Append(lines[i]);
                    }
                    var txt = sb.ToString();
                    return (txt, truncated);
                }, cancellationToken);

                // UIスレッドで更新
                if (!cancellationToken.IsCancellationRequested)
                {
                    if (truncated)
                    {
                        PreviewText = text + Environment.NewLine + LocalizationHelper.GetString("PreviewLinesTruncated");
                    }
                    else
                    {
                        PreviewText = text;
                    }
                }
            }
            catch (OperationCanceledException)
            {
                // キャンセルされた場合は何もしない
            }
            catch
            {
                // テキストの読み込みに失敗した場合はプレビューをクリア
                if (!cancellationToken.IsCancellationRequested)
                {
                    PreviewType = PreviewType.None;
                    PreviewText = string.Empty;
                }
            }
        }

        /// <summary>
        /// プレビューペインの表示/非表示を切り替えます
        /// </summary>
        [RelayCommand]
        private void TogglePreviewPane()
        {
            IsPreviewPaneVisible = !IsPreviewPaneVisible;
            
            if (IsPreviewPaneVisible)
            {
                UpdatePreview();
            }
            else
            {
                ClearPreview();
            }
        }

        #endregion

        #region 表示モード切り替え

        /// <summary>
        /// 表示モードを切り替えます
        /// </summary>
        /// <param name="viewMode">切り替える表示モード</param>
        [RelayCommand]
        private void ChangeViewMode(object? viewMode)
        {
            if (viewMode is ViewMode mode)
            {
                ViewMode = mode;
            }
            else if (viewMode is string modeString && Enum.TryParse<ViewMode>(modeString, out var parsedMode))
            {
                ViewMode = parsedMode;
            }
        }

        #endregion

        #region プロパティダイアログ

        /// <summary>
        /// 選択されたアイテムのプロパティダイアログを開きます
        /// </summary>
        [RelayCommand]
        private async Task ShowProperties()
        {
            if (IsNetworkContainer) return;
            // 複数選択を優先、なければ単一選択を使用
            var item = SelectedItems.Count > 0 ? SelectedItems[0] : SelectedItem;
            
            if (item == null || string.IsNullOrEmpty(item.FullPath))
                return;

            try
            {
                var dialog = await Views.Windows.PropertiesDialog.CreateAsync(item.FullPath);
                if (_isClosed) return;
                dialog.Owner = System.Windows.Application.Current?.MainWindow;
                dialog.ShowDialog();
            }
            catch (Exception)
            {
                // ログ出力は不要
                throw;
            }
        }

        #endregion

        #region ファイル・フォルダー作成

        /// <summary>
        /// 新しいフォルダーを作成します
        /// </summary>
        /// <returns>作成されたフォルダーのパス。失敗した場合はnull</returns>
        public async Task<string?> CreateNewFolderAsync()
        {
            if (IsNetworkContainer) return null;
            if (string.IsNullOrEmpty(CurrentPath))
            {
                return null;
            }

            var parent = CurrentPath;
            var revision = _navigationUiRevision;
            try
            {
                var newFolderPath = await RunNewItemWorkAsync(() =>
                {
                    if (!Directory.Exists(parent)) return null;
                    // 新しいフォルダー名を生成（既存のフォルダー名と重複しないようにする）
                    string newFolderName = LocalizationHelper.GetString("NewFolder", "新しいフォルダー");
                    string newFolderPath = Path.Combine(parent, newFolderName);
                    int counter = 1;

                    while (Directory.Exists(newFolderPath) || File.Exists(newFolderPath))
                    {
                        var format = LocalizationHelper.GetString("NewFolderWithNumber", "新しいフォルダー ({0})");
                        newFolderName = string.Format(format, counter);
                        newFolderPath = Path.Combine(parent, newFolderName);
                        counter++;
                    }

                    // フォルダーを作成
                    Directory.CreateDirectory(newFolderPath);
                    return newFolderPath;
                });
                if (newFolderPath == null || !CanPublishNewItem(parent, revision)) return null;

                // FileSystemWatcher が自動更新するため、ここで強制 Refresh しない（チラつき防止）
                // 作成完了を通知して、UI側で選択/リネームを開始できるようにする
                OnNewItemCreated(newFolderPath);

                return newFolderPath;
            }
            catch (Exception ex)
            {
                // ログ出力は不要
                await ShowErrorDialogAsync(
                    LocalizationHelper.GetString("Error", "エラー"),
                    $"{LocalizationHelper.GetString("FailedToCreateFolder", "フォルダーの作成に失敗しました。")}\n{ex.Message}");
                return null;
            }
        }

        /// <summary>
        /// 新しいテキストファイルを作成します
        /// </summary>
        /// <returns>作成されたファイルのパス。失敗した場合はnull</returns>
        public async Task<string?> CreateNewTextFileAsync()
        {
            if (IsNetworkContainer) return null;
            if (string.IsNullOrEmpty(CurrentPath))
            {
                return null;
            }

            var parent = CurrentPath;
            var revision = _navigationUiRevision;
            try
            {
                var newFilePath = await RunNewItemWorkAsync(() =>
                {
                    if (!Directory.Exists(parent)) return null;
                    // 新しいテキストファイル名を生成（既存のファイル名と重複しないようにする）
                    string newFileName = LocalizationHelper.GetString("NewTextDocument", "新しいテキスト ドキュメント.txt");

                    // .txt拡張子が含まれていない場合は追加
                    if (!newFileName.EndsWith(".txt", StringComparison.OrdinalIgnoreCase))
                    {
                        newFileName += ".txt";
                    }

                    string newFilePath = Path.Combine(parent, newFileName);
                    int counter = 1;

                    while (File.Exists(newFilePath) || Directory.Exists(newFilePath))
                    {
                        var format = LocalizationHelper.GetString("NewTextDocumentWithNumber", "新しいテキスト ドキュメント ({0}).txt");
                        newFileName = string.Format(format, counter);

                        // .txt拡張子が含まれていない場合は追加
                        if (!newFileName.EndsWith(".txt", StringComparison.OrdinalIgnoreCase))
                        {
                            newFileName += ".txt";
                        }

                        newFilePath = Path.Combine(parent, newFileName);
                        counter++;
                    }

                    // テキストファイルを作成（空のファイル）
                    using (new FileStream(newFilePath, FileMode.CreateNew, FileAccess.Write)) { }
                    return newFilePath;
                });
                if (newFilePath == null || !CanPublishNewItem(parent, revision)) return null;

                // FileSystemWatcher が自動更新するため、ここで強制 Refresh しない（チラつき防止）
                // 作成完了を通知して、UI側で選択/リネームを開始できるようにする
                OnNewItemCreated(newFilePath);

                return newFilePath;
            }
            catch (Exception ex)
            {
                // ログ出力は不要
                await ShowErrorDialogAsync(
                    LocalizationHelper.GetString("Error", "エラー"),
                    $"{LocalizationHelper.GetString("FailedToCreateTextFile", "テキストファイルの作成に失敗しました。")}\n{ex.Message}");
                return null;
            }
        }

        /// <summary>
        /// 新しいショートカットを作成します
        /// </summary>
        /// <returns>作成されたショートカットのパス。失敗した場合はnull</returns>
        public async Task<string?> CreateNewShortcutAsync()
        {
            if (IsNetworkContainer) return null;
            if (string.IsNullOrEmpty(CurrentPath) || !Directory.Exists(CurrentPath))
            {
                return null;
            }

            try
            {
                // ショートカットの作成先を選択するダイアログを表示
                var allFilesFilter = LocalizationHelper.GetString("AllFiles", "All files (*.*)|*.*");
                if (!allFilesFilter.Contains("|"))
                {
                    allFilesFilter = "All files (*.*)|*.*";
                }

                var dialog = new Microsoft.Win32.OpenFileDialog
                {
                    Title = LocalizationHelper.GetString("SelectShortcutTarget", "ショートカットの作成先を選択"),
                    Filter = allFilesFilter,
                    CheckFileExists = true
                };

                if (dialog.ShowDialog() == true)
                {
                    string targetPath = dialog.FileName;
                    string shortcutName = Path.GetFileNameWithoutExtension(targetPath) + ".lnk";
                    string shortcutPath = Path.Combine(CurrentPath, shortcutName);
                    int counter = 1;

                    // 既存のショートカット名と重複しないようにする
                    while (File.Exists(shortcutPath))
                    {
                        shortcutName = $"{Path.GetFileNameWithoutExtension(targetPath)} ({counter}).lnk";
                        shortcutPath = Path.Combine(CurrentPath, shortcutName);
                        counter++;
                    }

                    // ショートカットを作成
                    CreateShortcut(shortcutPath, targetPath);

                    // リストを更新
                    await Refresh();

                    return shortcutPath;
                }

                return null;
            }
            catch (Exception ex)
            {
                // ログ出力は不要
                await ShowErrorDialogAsync(
                    LocalizationHelper.GetString("Error", "エラー"),
                    $"{LocalizationHelper.GetString("FailedToCreateShortcut", "ショートカットの作成に失敗しました。")}\n{ex.Message}");
                return null;
            }
        }

        /// <summary>
        /// ショートカット（.lnkファイル）を作成します
        /// </summary>
        /// <param name="shortcutPath">ショートカットファイルのパス</param>
        /// <param name="targetPath">ショートカットのターゲットパス</param>
        public void CreateShortcut(string shortcutPath, string targetPath)
        {
            // WScript.Shell COMオブジェクトを使用してショートカットを作成
            var shellLinkType = Type.GetTypeFromProgID("WScript.Shell");
            if (shellLinkType == null)
            {
                throw new InvalidOperationException(LocalizationHelper.GetString("WScriptShellCreationError", "WScript.Shell COMオブジェクトを作成できませんでした。"));
            }

            dynamic? shell = Activator.CreateInstance(shellLinkType);
            dynamic? shortcut = shell?.CreateShortcut(shortcutPath);
            shortcut?.TargetPath = targetPath;
            shortcut?.Description = LocalizationHelper.GetString("ShortcutDescription", new object[] { targetPath });
            shortcut?.WorkingDirectory = Path.GetDirectoryName(targetPath) ?? "";
            shortcut?.Save();
        }

        /// <summary>
        /// クリップボードからショートカットを貼り付けます
        /// </summary>
        public async Task<bool> PasteShortcutAsync()
        {
            if (string.IsNullOrEmpty(CurrentPath) || !Directory.Exists(CurrentPath))
            {
                return false;
            }

            try
            {
                // クリップボードからデータを取得
                var dataObject = System.Windows.Clipboard.GetDataObject();
                if (dataObject == null)
                {
                    return false;
                }

                // ファイルドロップリストを取得
                System.Collections.Specialized.StringCollection? fileList = null;
                if (dataObject is System.Windows.DataObject dataObj)
                {
                    try
                    {
                        fileList = dataObj.GetFileDropList();
                    }
                    catch
                    {
                        // GetFileDropListが失敗した場合は、GetDataを使用
                    }
                }

                if (fileList == null || fileList.Count == 0)
                {
                    if (dataObject.GetDataPresent(System.Windows.DataFormats.FileDrop))
                    {
                        try
                        {
                            var data = dataObject.GetData(System.Windows.DataFormats.FileDrop);
                            if (data is string[] files)
                            {
                                fileList = new System.Collections.Specialized.StringCollection();
                                fileList.AddRange(files);
                            }
                        }
                        catch
                        {
                            // データ取得に失敗
                        }
                    }
                }

                // ファイルドロップリストからショートカットを作成
                bool hasShortcut = false;
                if (fileList != null && fileList.Count > 0)
                {
                    foreach (var sourcePathObj in fileList)
                    {
                        if (sourcePathObj is not string sourcePath)
                            continue;

                        if (string.IsNullOrEmpty(sourcePath))
                            continue;

                        // ファイルまたはフォルダーが存在することを確認
                        bool isFile = File.Exists(sourcePath);
                        bool isDirectory = Directory.Exists(sourcePath);
                        
                        if (!isFile && !isDirectory)
                            continue;

                        // .lnkファイルの場合は、そのままコピー
                        if (isFile && sourcePath.EndsWith(".lnk", StringComparison.OrdinalIgnoreCase))
                        {
                            hasShortcut = true;
                            string fileName = Path.GetFileName(sourcePath);
                            string destinationPath = Path.Combine(CurrentPath, fileName);
                            int counter = 1;

                            // 既存のファイル名と重複しないようにする
                            while (File.Exists(destinationPath))
                            {
                                string nameWithoutExt = Path.GetFileNameWithoutExtension(fileName);
                                string extension = Path.GetExtension(fileName);
                                fileName = $"{nameWithoutExt} ({counter}){extension}";
                                destinationPath = Path.Combine(CurrentPath, fileName);
                                counter++;
                            }

                            // ファイルをコピー
                            File.Copy(sourcePath, destinationPath, false);
                        }
                        else
                        {
                            // 通常のファイルまたはフォルダーの場合は、ショートカットを作成
                            hasShortcut = true;
                            
                            // ショートカット名を決定
                            string shortcutName = Path.GetFileName(sourcePath);
                            if (string.IsNullOrEmpty(shortcutName))
                            {
                                // ドライブのルートの場合
                                var root = Path.GetPathRoot(sourcePath);
                                if (!string.IsNullOrEmpty(root))
                                {
                                    shortcutName = root.TrimEnd('\\', '/');
                                }
                                else
                                {
                                    shortcutName = isDirectory ? "フォルダー" : "ファイル";
                                }
                            }
                            shortcutName += ".lnk";
                            
                            string shortcutPath = Path.Combine(CurrentPath, shortcutName);
                            int counter = 1;

                            // 既存のファイル名と重複しないようにする
                            while (File.Exists(shortcutPath))
                            {
                                string nameWithoutExt = Path.GetFileNameWithoutExtension(shortcutName);
                                shortcutName = $"{nameWithoutExt} ({counter}).lnk";
                                shortcutPath = Path.Combine(CurrentPath, shortcutName);
                                counter++;
                            }

                            // ショートカットを作成
                            CreateShortcut(shortcutPath, sourcePath);
                        }
                    }
                }

                // ショートカットファイルが見つからない場合、クリップボードからテキスト（パス）を取得してショートカットを作成
                if (!hasShortcut)
                {
                    // クリップボードからテキストを取得
                    string? clipboardText = null;
                    if (dataObject.GetDataPresent(System.Windows.DataFormats.Text))
                    {
                        try
                        {
                            clipboardText = dataObject.GetData(System.Windows.DataFormats.Text) as string;
                        }
                        catch
                        {
                            // テキスト取得に失敗
                        }
                    }

                    // UnicodeText形式も試す
                    if (string.IsNullOrEmpty(clipboardText) && dataObject.GetDataPresent(System.Windows.DataFormats.UnicodeText))
                    {
                        try
                        {
                            clipboardText = dataObject.GetData(System.Windows.DataFormats.UnicodeText) as string;
                        }
                        catch
                        {
                            // テキスト取得に失敗
                        }
                    }

                    if (!string.IsNullOrEmpty(clipboardText))
                    {
                        // 改行や空白を削除
                        clipboardText = clipboardText.Trim().Replace("\r\n", "\n").Replace("\n", " ").Trim();
                        
                        // 複数のパスが含まれている場合、最初のパスのみを使用
                        var paths = clipboardText.Split(new[] { ' ', '\t' }, StringSplitOptions.RemoveEmptyEntries);
                        string? targetPath = null;
                        
                        foreach (var path in paths)
                        {
                            var trimmedPath = path.Trim('"', '\''); // 引用符を削除
                            if (File.Exists(trimmedPath) || Directory.Exists(trimmedPath))
                            {
                                targetPath = trimmedPath;
                                break;
                            }
                        }

                        if (!string.IsNullOrEmpty(targetPath))
                        {
                            // ショートカット名を決定
                            string shortcutName = Path.GetFileName(targetPath);
                            if (string.IsNullOrEmpty(shortcutName))
                            {
                                // ドライブのルートの場合
                                var root = Path.GetPathRoot(targetPath);
                                if (!string.IsNullOrEmpty(root))
                                {
                                    shortcutName = root.TrimEnd('\\', '/');
                                }
                                else
                                {
                                    shortcutName = "ショートカット";
                                }
                            }
                            shortcutName += ".lnk";
                            
                            string shortcutPath = Path.Combine(CurrentPath, shortcutName);
                            int counter = 1;

                            // 既存のファイル名と重複しないようにする
                            while (File.Exists(shortcutPath))
                            {
                                string nameWithoutExt = Path.GetFileNameWithoutExtension(shortcutName);
                                shortcutName = $"{nameWithoutExt} ({counter}).lnk";
                                shortcutPath = Path.Combine(CurrentPath, shortcutName);
                                counter++;
                            }

                            // ショートカットを作成
                            CreateShortcut(shortcutPath, targetPath);
                            hasShortcut = true;
                        }
                    }
                }

                if (!hasShortcut)
                {
                    await ShowErrorDialogAsync(
                        LocalizationHelper.GetString("Error", "エラー"),
                        LocalizationHelper.GetString("NoShortcutInClipboard", "クリップボードにショートカットファイルまたは有効なパスがありません。"));
                    return false;
                }

                // リストを更新
                await Refresh();
                return true;
            }
            catch (Exception ex)
            {
                // ログ出力は不要
                await ShowErrorDialogAsync(
                    LocalizationHelper.GetString("Error", "エラー"),
                    $"{LocalizationHelper.GetString("FailedToPasteShortcut", "ショートカットの貼り付けに失敗しました。")}\n{ex.Message}");
                return false;
            }
        }

        /// <summary>
        /// スタートメニューにショートカットを作成します
        /// </summary>
        /// <param name="path">ショートカットを作成するパス</param>
        public async Task<bool> PinToStartMenuAsync(string path)
        {
            if (string.IsNullOrEmpty(path))
            {
                return false;
            }

            try
            {
                // スタートメニューのショートカットフォルダーのパスを取得
                // Environment.SpecialFolder.StartMenu はユーザー用のスタートメニューを指します
                // パス: %AppData%\Roaming\Microsoft\Windows\Start Menu\Programs\
                string startMenuPath = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.StartMenu),
                    "Programs");

                // フォルダーの場合は、そのフォルダーへのショートカットを作成
                if (Directory.Exists(path))
                {
                    string shortcutName = Path.GetFileName(path);
                    if (string.IsNullOrEmpty(shortcutName))
                    {
                        shortcutName = "Folder";
                    }
                    string shortcutPath = Path.Combine(startMenuPath, $"{shortcutName}.lnk");
                    int counter = 1;

                    // 既存のショートカット名と重複しないようにする
                    while (File.Exists(shortcutPath))
                    {
                        shortcutPath = Path.Combine(startMenuPath, $"{shortcutName} ({counter}).lnk");
                        counter++;
                    }

                    // ショートカットを作成
                    CreateShortcut(shortcutPath, path);
                }
                // ファイルの場合は、そのファイルへのショートカットを作成
                else if (File.Exists(path))
                {
                    string shortcutName = Path.GetFileNameWithoutExtension(path);
                    if (string.IsNullOrEmpty(shortcutName))
                    {
                        shortcutName = "File";
                    }
                    string shortcutPath = Path.Combine(startMenuPath, $"{shortcutName}.lnk");
                    int counter = 1;

                    // 既存のショートカット名と重複しないようにする
                    while (File.Exists(shortcutPath))
                    {
                        shortcutPath = Path.Combine(startMenuPath, $"{shortcutName} ({counter}).lnk");
                        counter++;
                    }

                    // ショートカットを作成
                    CreateShortcut(shortcutPath, path);
                }
                else
                {
                    await ShowErrorDialogAsync(
                        LocalizationHelper.GetString("Error", "エラー"),
                        LocalizationHelper.GetString("PathNotFound", "指定されたパスが見つかりません。"));
                    return false;
                }

                return true;
            }
            catch (Exception ex)
            {
                // ログ出力は不要
                await ShowErrorDialogAsync(
                    LocalizationHelper.GetString("Error", "エラー"),
                    $"{LocalizationHelper.GetString("FailedToPinToStart", "スタートメニューにショートカットの作成に失敗しました。")}\n{ex.Message}");
                return false;
            }
        }

        /// <summary>
        /// ターミナルで開きます
        /// </summary>
        public async Task<bool> OpenTerminalAsync()
        {
            if (string.IsNullOrEmpty(CurrentPath) || !Directory.Exists(CurrentPath))
            {
                return false;
            }

            try
            {
                // PowerShellを優先的に使用
                var powershellPath = FastExplorer.Helpers.PowerShellPathHelper.GetPowerShellPath();
                if (!string.IsNullOrEmpty(powershellPath))
                {
                    var processStartInfo = new System.Diagnostics.ProcessStartInfo
                    {
                        FileName = powershellPath,
                        WorkingDirectory = CurrentPath,
                        UseShellExecute = true
                    };
                    System.Diagnostics.Process.Start(processStartInfo);
                }
                else
                {
                    // PowerShellが見つからない場合はコマンドプロンプトを使用
                    var cmdPath = Environment.GetEnvironmentVariable("COMSPEC") ?? "cmd.exe";
                    var processStartInfo = new System.Diagnostics.ProcessStartInfo
                    {
                        FileName = cmdPath,
                        Arguments = $"/K cd /d \"{CurrentPath}\"",
                        WorkingDirectory = CurrentPath,
                        UseShellExecute = true
                    };
                    System.Diagnostics.Process.Start(processStartInfo);
                }

                return true;
            }
            catch (Exception ex)
            {
                // ログ出力は不要
                await ShowErrorDialogAsync(
                    LocalizationHelper.GetString("Error", "エラー"),
                    $"{LocalizationHelper.GetString("OpenTerminalError", "ターミナルを開く際にエラーが発生しました。")}\n{ex.Message}");
                return false;
            }
        }

        /// <summary>
        /// エラーダイアログを表示します
        /// </summary>
        private async Task ShowErrorDialogAsync(string title, string message)
        {
            try
            {
                // MainWindowからRootContentDialogを取得
                var mainWindow = System.Windows.Application.Current?.MainWindow;
                if (mainWindow != null)
                {
                    var contentDialogHost = mainWindow.FindName("RootContentDialog") as Wpf.Ui.Controls.ContentDialogHost;
                    if (contentDialogHost != null)
                    {
                        var contentDialog = new Wpf.Ui.Controls.ContentDialog(contentDialogHost)
                        {
                            Title = title,
                            Content = message,
                            CloseButtonText = LocalizationHelper.GetString("Close", "閉じる")
                        };

                        await contentDialog.ShowAsync();
                        return;
                    }
                }
            }
            catch (Exception)
            {
                // ログ出力は不要
                var messageBox = new Wpf.Ui.Controls.MessageBox
                {
                    Title = title,
                    Content = message,
                    CloseButtonText = LocalizationHelper.GetString("Close")
                };
                await messageBox.ShowDialogAsync();
            }
        }

        #endregion

        #region ドラッグ&ドロップ

        /// <summary>
        /// DataGridのドラッグ＆ドロップ用のペイロードを作成する関数を取得します
        /// </summary>
        public Func<System.Collections.IList, System.Windows.IDataObject?> BuildDragPayload
        {
            get => BuildDragPayloadImpl;
        }

        /// <summary>
        /// DataGridのドラッグ＆ドロップ用のペイロードを作成します
        /// </summary>
        /// <param name="items">ドラッグするアイテムのリスト</param>
        /// <returns>ドラッグデータオブジェクト</returns>
        private System.Windows.IDataObject? BuildDragPayloadImpl(System.Collections.IList items)
        {
            if (items == null || items.Count == 0)
            {
                return null;
            }

            var dataObject = new System.Windows.DataObject();
            var fileSystemItems = new List<FileSystemItem>();

            // IListからFileSystemItemを抽出
            foreach (var item in items)
            {
                if (item is FileSystemItem fsi)
                {
                    fileSystemItems.Add(fsi);
                }
            }

            if (fileSystemItems.Count == 0)
            {
                return null;
            }

            // 内部のドラッグ＆ドロップ用（カスタム形式）
            // 最初のアイテムを設定（後方互換性のため）
            dataObject.SetData("FileSystemItem", fileSystemItems[0]);

            // 選択されたアイテムのリストを設定（1つでも複数でも設定）
            dataObject.SetData("FileSystemItems", fileSystemItems);

            if (IsRecycleBinView)
            {
                var recycleBinService = App.Services.GetService(typeof(RecycleBinService)) as RecycleBinService;
                var shellDataObject = recycleBinService?.CreateShellDataObjectForRecycleBinItems(fileSystemItems);
                if (shellDataObject != null)
                {
                    return shellDataObject;
                }
            }

            // 外部アプリケーション（デスクトップなど）へのドラッグ＆ドロップ用（標準形式）
            var filePaths = new List<string>();
            foreach (var draggedItem in fileSystemItems)
            {
                if (draggedItem != null && !string.IsNullOrEmpty(draggedItem.FullPath))
                {
                    filePaths.Add(draggedItem.FullPath);
                }
            }

            if (filePaths.Count > 0)
            {
                dataObject.SetData(System.Windows.DataFormats.FileDrop, filePaths.ToArray());
            }

            return dataObject;
        }

        /// <summary>
        /// DataGridのドロップ処理を行うアクションを取得します
        /// </summary>
        public Action<System.Windows.IDataObject, object?> OnDrop
        {
            get => OnDropImpl;
        }

        /// <summary>
        /// DataGridのドロップ処理を行います
        /// </summary>
        /// <param name="dataObject">ドロップされたデータオブジェクト</param>
        /// <param name="targetItem">ドロップ先のアイテム（nullの場合は現在のディレクトリ）</param>
        private async void OnDropImpl(System.Windows.IDataObject dataObject, object? targetItem)
        {
            if (dataObject == null)
            {
                return;
            }

            // 外部からのドラッグ＆ドロップ（DataFormats.FileDrop）または内部のドラッグ＆ドロップ（FileSystemItem）をチェック
            bool hasFileDrop = dataObject.GetDataPresent(System.Windows.DataFormats.FileDrop);
            bool hasFileSystemItem = dataObject.GetDataPresent("FileSystemItem");

            if (!hasFileDrop && !hasFileSystemItem)
            {
                return;
            }

            string? destinationPath = null;

            // ドロップ先のパスを取得
            if (targetItem is FileSystemItem fileItem && fileItem.IsDirectory)
            {
                destinationPath = fileItem.FullPath;
            }
            else
            {
                // 空の領域（現在のディレクトリ）にドロップする場合
                destinationPath = CurrentPath;
            }

            if (string.IsNullOrEmpty(destinationPath))
                return;


            // ドラッグ元のパスを取得
            string? sourcePath = null;
            List<string>? sourcePaths = null;

            if (hasFileSystemItem)
            {
                // 複数選択の場合（FileSystemItemsが優先）
                if (dataObject.GetDataPresent("FileSystemItems"))
                {
                    var draggedItemsData = dataObject.GetData("FileSystemItems");
                    
                    List<FileSystemItem>? draggedItems = null;
                    
                    // 型変換を試行
                    if (draggedItemsData is List<FileSystemItem> list)
                    {
                        draggedItems = list;
                    }
                    else if (draggedItemsData is System.Collections.IList iList)
                    {
                        draggedItems = new List<FileSystemItem>();
                        foreach (var item in iList)
                        {
                            if (item is FileSystemItem fsi)
                            {
                                draggedItems.Add(fsi);
                            }
                        }
                    }
                    
                    if (draggedItems != null && draggedItems.Count > 0)
                    {
                        sourcePaths = new List<string>();
                        foreach (var item in draggedItems)
                        {
                            if (item != null && !string.IsNullOrEmpty(item.FullPath))
                            {
                                sourcePaths.Add(item.FullPath);
                            }
                        }
                        if (sourcePaths.Count > 0)
                        {
                            sourcePath = sourcePaths[0];
                        }
                    }
                }
                
                // FileSystemItemsが存在しない場合、単一アイテムとして処理
                if (sourcePaths == null || sourcePaths.Count == 0)
                {
                    var draggedItem = dataObject.GetData("FileSystemItem") as FileSystemItem;
                    if (draggedItem != null)
                    {
                        sourcePath = draggedItem.FullPath;
                        sourcePaths = new List<string> { sourcePath };
                    }
                }
            }
            else if (hasFileDrop)
            {
                var files = dataObject.GetData(System.Windows.DataFormats.FileDrop) as string[];
                if (files != null && files.Length > 0)
                {
                    sourcePath = files[0];
                    sourcePaths = new List<string>(files);
                }
            }

            if (string.IsNullOrEmpty(sourcePath) || sourcePaths == null || sourcePaths.Count == 0)
            {
                return;
            }

            // 同じパスへのドロップは無視
            if (sourcePaths.Any(p => string.Equals(p, destinationPath, StringComparison.OrdinalIgnoreCase)))
            {
                return;
            }

            try
            {
                var fileSystemService = App.Services.GetService(typeof(FileSystemService)) as FileSystemService;
                if (fileSystemService == null)
                {
                    await ShowErrorDialogAsync(
                        LocalizationHelper.GetString("Error", "エラー"),
                        LocalizationHelper.GetString("FailedToDrop", "ドロップ処理に失敗しました。"));
                    return;
                }

                var undoRedoService = App.Services.GetService(typeof(UndoRedoService)) as UndoRedoService;
                await ExplorerPageViewModel.DropItemsCoreAsync(sourcePaths, destinationPath,
                    forceCopy: false, fileSystemService, undoRedoService);

                // リスト更新は FileSystemWatcher 側のスロットリング更新に任せる。
                // ここで明示的に Refresh() すると Watcher 更新と二重になり、ペインがちらつく原因になる。
            }
            catch (Exception ex)
            {
                await ShowErrorDialogAsync(
                    LocalizationHelper.GetString("Error", "エラー"),
                    $"{LocalizationHelper.GetString("FailedToDrop", "ドロップ処理に失敗しました。")}\n{ex.Message}");
            }
        }

        #endregion

    }
}



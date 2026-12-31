using Cysharp.Text;
using FastExplorer.Data;
using FastExplorer.Helpers;
using FastExplorer.Helpers.Converter;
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
        private volatile FileSystemWatcher? _fileSystemWatcher;
        private System.Windows.Threading.DispatcherTimer? _refreshTimer;
        // _refreshPending とタイマーは UI スレッド専用。監視スレッドは世代ごとに一件だけ投稿する。
        private bool _refreshPending;
        private long _postedRefreshRevision = -1;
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
        private ObservableCollection<FileSystemItem> _items = new FileSystemItemCollection();

        [ObservableProperty]
        private bool _showHiddenFiles = true;

        partial void OnShowHiddenFilesChanged(bool value) => InvalidateItemsFilter();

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
        /// ダウンロードフォルダー表示中かどうか
        /// </summary>
        [ObservableProperty]
        private bool _isDownloadsView;

        partial void OnIsDownloadsViewChanged(bool value) => UpdateGrouping();

        private static bool IsDownloadsPath(string path)
        {
            var downloads = KnownFolderDisplayNames.GetPath("Downloads");
            if (string.IsNullOrEmpty(downloads))
                downloads = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), "Downloads");
            return NavigationPathIdentity.Equals(path, downloads);
        }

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
            ++FolderPathRevision;
            _operationChangesTimer?.Stop();
            _pasteRowsRequest = null;
            _operationChanges.Clear();
            _operationRetries.Clear();
            CloudPathChanged();
            _deferredFolderRefresh = false;
            _deferredTagRefresh = false;
            _deferredHomeRefresh = false;
            // FileSystemWatcherを更新
            if (!_restoringInitialPath) UpdateFileSystemWatcher(value);
            OnPropertyChanged(nameof(IsNetworkRoot));
            OnPropertyChanged(nameof(IsNetworkContainer));
            if (IsNetworkRoot || _itemsViewSource?.View?.GroupDescriptions.OfType<PropertyGroupDescription>()
                .Any(group => group.PropertyName == nameof(FileSystemItem.NetworkCategoryLabel)) == true)
                UpdateGrouping();
        }

        internal int FolderPathRevision { get; private set; }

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
            {
                var path = ReplacePath(item.FullPath);
                if (path != item.FullPath) item.ApplyRename(path, null, updateName: false);
            }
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
            CanGoBack = _backHistory.Count > 0 || IsNetworkSearchPending;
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

        // Expose the actual comparison settings; headers must not keep a separate sort state.
        public string SortColumn => _sortColumn;
        public bool SortAscending => _sortAscending;

        private void NotifySortStateChanged()
        {
            OnPropertyChanged(nameof(SortColumn));
            OnPropertyChanged(nameof(SortAscending));
        }

        /// <summary>
        /// グループ化の種類（"None", "Name", "Type", "DateModified"）
        /// </summary>
        private string _groupBy = "None";
        private string _downloadsGroupBy = "DateModified";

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
        private string _searchPattern = string.Empty;
        private bool _hasSearchWildcard;
        private int _suffixDigits;
        private int _suffixOffset;

        /// <summary>
        /// SearchTextが変更されたときに呼び出されます
        /// </summary>
        partial void OnSearchTextChanged(string value)
        {
            _searchPattern = value?.Trim() ?? string.Empty;
            _hasSearchWildcard = _searchPattern.AsSpan().IndexOfAny('*', '?') >= 0;
            _suffixDigits = 0;
            // 最後の * より後は ? も UTF-16 の1文字。エスケープを含む場合は標準実装に任せる。
            if (_hasSearchWildcard && !_searchPattern.Contains('\\'))
            {
                int start = _searchPattern.LastIndexOf('*') + 1;
                for (int i = start; i < _searchPattern.Length; i++)
                {
                    if (!char.IsAsciiDigit(_searchPattern[i])) continue;
                    _suffixOffset = _searchPattern.Length - i;
                    while (i < _searchPattern.Length && char.IsAsciiDigit(_searchPattern[i++])) _suffixDigits++;
                    break;
                }
            }
            InvalidateItemsFilter();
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
            InvalidateItemsFilter();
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
            InvalidateItemsFilter();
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
            InitializeGridLines(windowSettingsService);
            DirectoryPathChange.Register(this);
            FileOperationChanges.Register(this);
            _selectedItems.CollectionChanged += OnSelectedItemsCollectionChanged;
            Items.CollectionChanged += OnStatusItemsChanged;
            LocalizationHelper.LanguageChanged += OnStatusLanguageChanged;
            RefreshStatusBar();
            _fileSystemService = fileSystemService;
            _favoriteService = favoriteService;
            _windowSettingsService = windowSettingsService;
            if (windowSettingsService != null) windowSettingsService.FolderSortModeChanged += OnFolderSortModeChanged;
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
            trimmedPath = NavigationPathIdentity.ExpandNavigationVariables(trimmedPath);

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
            NavigationErrorReported = false;
            var redirected = NavigationRedirect?.Invoke(NavigationPathIdentity.Normalize(path), false);
            if (redirected != null)
            {
                int revision = ++_redirectRevision;
                var destination = await redirected;
                if (revision != _redirectRevision) return false;
                LastNavigationDestination = destination;
                return NavigationPathIdentity.Equals(destination.CurrentPath, path);
            }
            LastNavigationDestination = this;
            if (string.IsNullOrWhiteSpace(path))
            {
                NavigateToHome();
                return true;
            }

            var trimmedPath = path.Trim();
            trimmedPath = NavigationPathIdentity.ExpandNavigationVariables(trimmedPath);

            // Claim the navigation version before asynchronous path validation.
            var navigation = NavigateToDirectoryAsync(trimmedPath, addToHistory: true);
            int version = NavigationRequestVersion;
            await navigation;
            return version == NavigationRequestVersion && !NavigationErrorReported &&
                (navigation is not Task<bool> outcome || outcome.Result) &&
                NavigationPathIdentity.Equals((LastNavigationDestination ?? this).CurrentPath, trimmedPath);
        }

        #endregion

        #region 履歴ナビゲーション

        /// <summary>
        /// 親ディレクトリにナビゲートします
        /// </summary>
        [RelayCommand(AllowConcurrentExecutions = true)]
        private async Task NavigateToParent()
        {
            // Cancel a pending search without changing the committed folder or its history.
            if (CancelPendingNetworkSearch()) return;
            var target = _backHistory.Count > 0 ? _backHistory.Peek() : GetParentNavigationPath(CurrentPath);
            if (TryRedirectNavigation(target, preserveHistory: true)) return;
            if (_backHistory.Count == 0 && string.IsNullOrEmpty(CurrentPath)) return;
            await NavigateHistoryAsync(target, _backHistory, _forwardHistory);
        }

        private async Task NavigateHistoryAsync(string target, Stack<string> source, Stack<string> destination)
        {
            var origin = CurrentPath;
            bool recordOrigin = !string.IsNullOrEmpty(origin) || IsHomePage;
            var sourceSnapshot = source.ToArray();
            var destinationSnapshot = destination.ToArray();
            Task navigation;
            if (string.IsNullOrEmpty(target))
            {
                NavigateToHome(addToHistory: false);
                navigation = Task.CompletedTask;
            }
            else navigation = NavigateToDirectoryAsync(target, addToHistory: false);
            int version = NavigationRequestVersion;
            await navigation;
            if (navigation is Task<bool> outcome && !outcome.Result) return;
            // A later navigation owns the stacks; do not overwrite it when this wait ends.
            if (_isClosed || version != NavigationRequestVersion || !NavigationPathIdentity.Equals(CurrentPath, target) ||
                !source.SequenceEqual(sourceSnapshot) || !destination.SequenceEqual(destinationSnapshot)) return;
            if (source.Count > 0) source.Pop();
            if (recordOrigin) destination.Push(origin);
            UpdateNavigationButtonsState();
        }

        /// <summary>
        /// 親ディレクトリに直接移動します（履歴を使わない）
        /// </summary>
        [RelayCommand(AllowConcurrentExecutions = true)]
        private async Task NavigateToParentDirectory()
        {
            if (string.IsNullOrEmpty(CurrentPath))
            {
                NavigateToHome();
                return;
            }

            var parentPath = GetParentNavigationPath(CurrentPath);
            if (!string.IsNullOrEmpty(parentPath))
            {
                await NavigateToDirectoryAsync(parentPath, addToHistory: true);
            }
            else
            {
                NavigateToDrives(addToHistory: true);
            }
        }

        internal string GetParentNavigationPath(string path) =>
            NetworkBrowserService.GetParent(path) ?? _fileSystemService.GetParentPath(path) ?? string.Empty;

        /// <summary>
        /// 進む履歴の次のパスにナビゲートします
        /// </summary>
        [RelayCommand(AllowConcurrentExecutions = true)]
        private async Task NavigateForward()
        {
            if (_forwardHistory.Count == 0) return;
            var target = _forwardHistory.Peek();
            if (TryRedirectNavigation(target, preserveHistory: true)) return;
            await NavigateHistoryAsync(target, _forwardHistory, _backHistory);
        }

        #endregion

        #region アイテムナビゲーション

        /// <summary>
        /// 指定されたアイテムにナビゲートします（ディレクトリの場合は開く、ファイルの場合は実行）
        /// </summary>
        /// <param name="item">ナビゲートするアイテム</param>
        [RelayCommand]
        private async Task NavigateToItem(FileSystemItem? item)
        {
            if (item == null) return;
            var path = item.FullPath;
            if (item.Kind == FileSystemItemKind.NetworkDevice)
            {
                try
                {
                    if (NetworkDeviceInvokerOverride != null) await NetworkDeviceInvokerOverride(item);
                    else await FileOpenWorker.RunAsync(() =>
                    {
                        using var shellItem = new Vanara.Windows.Shell.ShellItem(item.ShellParsingName ?? path);
                        var execute = new Vanara.PInvoke.Shell32.SHELLEXECUTEINFO
                        {
                            cbSize = System.Runtime.InteropServices.Marshal.SizeOf<Vanara.PInvoke.Shell32.SHELLEXECUTEINFO>(),
                            fMask = Vanara.PInvoke.Shell32.ShellExecuteMaskFlags.SEE_MASK_IDLIST,
                            lpIDList = (IntPtr)shellItem.PIDL,
                            nShellExecuteShow = Vanara.PInvoke.ShowWindowCommand.SW_SHOWNORMAL
                        };
                        if (!Vanara.PInvoke.Shell32.ShellExecuteEx(ref execute))
                            throw new System.ComponentModel.Win32Exception(System.Runtime.InteropServices.Marshal.GetLastWin32Error());
                        return true;
                    });
                }
                catch (Exception ex) { await NetworkErrorNotifier(ex.Message); }
                return;
            }
            if (item.IsDirectory) { await NavigateToDirectoryAsync(path); return; }
            string? error;
            try
            {
                error = await FileOpenWorker.RunAsync<string?>(() =>
                {
                    var execute = new Vanara.PInvoke.Shell32.SHELLEXECUTEINFO
                    {
                        cbSize = System.Runtime.InteropServices.Marshal.SizeOf<Vanara.PInvoke.Shell32.SHELLEXECUTEINFO>(),
                        fMask = Vanara.PInvoke.Shell32.ShellExecuteMaskFlags.SEE_MASK_NOASYNC |
                                Vanara.PInvoke.Shell32.ShellExecuteMaskFlags.SEE_MASK_FLAG_NO_UI,
                        lpFile = path,
                        nShellExecuteShow = Vanara.PInvoke.ShowWindowCommand.SW_SHOWNORMAL
                    };
                    return Vanara.PInvoke.Shell32.ShellExecuteEx(ref execute) ? null :
                        new System.ComponentModel.Win32Exception(System.Runtime.InteropServices.Marshal.GetLastWin32Error()).Message;
                });
            }
            catch (Exception ex) { error = ex.Message; }

            if (error == null)
                await AddToRecentFilesAsync(path);
            else if (!_isClosed)
                await ShowErrorDialogAsync(LocalizationHelper.GetString("Error", "エラー"),
                    LocalizationHelper.GetString("OpenFileError", "ファイルを開く際にエラーが発生しました。\n{0}", error));
        }

        #endregion

        #region ディレクトリ操作

        /// <summary>
        /// 現在のディレクトリを更新します
        /// </summary>
        /// <param name="showProgressRing">プログレスリングを表示するかどうか</param>
        private Task? _pendingExplicitRefresh;
        private string? _pendingExplicitRefreshPath;
        private bool _pendingRefreshShowsProgress;

        public Task Refresh(bool showProgressRing = true)
        {
            if (_pendingExplicitRefresh is { IsCompleted: false } &&
                NavigationPathIdentity.Equals(_pendingExplicitRefreshPath, CurrentPath) &&
                (!showProgressRing || _pendingRefreshShowsProgress)) return _pendingExplicitRefresh;
            _pendingExplicitRefreshPath = CurrentPath;
            _pendingRefreshShowsProgress = showProgressRing;
            return _pendingExplicitRefresh = RefreshCoreAsync(showProgressRing);
        }

        private async Task RefreshCoreAsync(bool showProgressRing)
        {
            // Rebind currently displayed composites as well as invalidating path-specific Shell state.
            // The ordinary extension icon cache remains shared across tabs and refreshes.
            if (!string.IsNullOrEmpty(CurrentPath))
                ShellOverlayCache.Shared.InvalidateFolder(CurrentPath);
            _cloudStatus?.Refresh(force: showProgressRing);
            // 明示的な更新も保留済みの変更を取り込むため、再表示時に重ねて取得しない。
            _deferredFolderRefresh = false;
            _deferredTagRefresh = false;
            if (string.IsNullOrEmpty(CurrentPath))
            {
                NavigateToHome();
            }
            else
            {
                // 強制的にリフレッシュするため、forceRefreshパラメータを使用
                var currentPath = CurrentPath;
                await NavigateToDirectoryAsync(currentPath, addToHistory: false, forceRefresh: true, showProgressRing: showProgressRing);
                if (NavigationPathIdentity.Equals(CurrentPath, currentPath) && !_isClosed)
                    foreach (var item in Items) item.RefreshDateDisplay();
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
            path = NavigationPathIdentity.Normalize(path);
            if (!forceRefresh && NetworkBrowserService.IsNetworkContainer(path) &&
                NavigationPathIdentity.Equals(_pendingNetworkPath, path) && _activeNavigationTask is { IsCompleted: false } &&
                _navigationCancellationTokenSource?.IsCancellationRequested != true)
                return _activeNavigationTask;
            _pendingNetworkPath = NetworkBrowserService.IsNetworkContainer(path) ? path : null;
            ++NavigationRequestVersion;
            IsNetworkSearchPending = false;
            if (NavigationPathIdentity.Equals(CurrentPath, path)) path = CurrentPath;
            var redirected = NavigationRedirect?.Invoke(path, false);
            if (redirected != null) return _activeNavigationTask = CompleteRedirectAsync(redirected);
            LastNavigationDestination = this;
            IsNetworkSearchPending = NetworkBrowserService.IsNetworkContainer(path) && !_isClosed;
            var task = NavigateToDirectoryCoreAsync(path, addToHistory, forceRefresh, showProgressRing);
            var request = CompleteNavigationRequestAsync(task, NavigationRequestVersion);
            _activeNavigationTask = request;
            return request;
        }

        private async Task<bool> NavigateToDirectoryCoreAsync(string path, bool addToHistory, bool forceRefresh, bool showProgressRing)
        {
            var operationBatchRevision = FileOperationChanges.BatchRevision;
            int renameRevision = _itemsRenameRevision;
            NavigationErrorReported = false;
            if (_isClosed) return false;
            bool navigationFinalized = false;
            // 既に同じパスにいる場合は、何もしない（ListViewを再構築しない）
            // ただし、forceRefreshがtrueの場合は強制的にリフレッシュ
            if (!forceRefresh && CurrentPath == path && Items.Count > 0)
            {
                return true;
            }


            // Establish ownership before any slow validation, so a later navigation wins.
            CancelPendingUiWork();
            ++_tagRefreshGeneration;
            _navigationCancellationTokenSource?.Cancel();
            _navigationCancellationTokenSource?.Dispose();
            _navigationCancellationTokenSource = new CancellationTokenSource();
            var cancellationToken = _navigationCancellationTokenSource.Token;
            _loadingIndicatorNonce++;
            IsLoading = false;
            _isNavigating = false;
            _isBulkUpdatingItems = false;
            bool isNetworkContainer = NetworkBrowserService.IsNetworkContainer(path);
            // ホームの表示状態が後から更新されても、移動元の履歴を失わない。
            var networkOriginPath = CurrentPath;
            // shell:で始まる特殊なパス（ごみ箱、ネットワークなど）の場合は、パス検証をスキップ
            bool isShellPath = path.StartsWith(ShellPrefix, StringComparison.OrdinalIgnoreCase);
            bool isTagPath = path.StartsWith(TagPrefix, StringComparison.OrdinalIgnoreCase);
            bool isRemoteDirectory = !isNetworkContainer && !isShellPath && !isTagPath &&
                NetworkBrowserService.IsRemoteFileSystemPath(path);
            bool isRecycleBinPath = string.Equals(path, "shell:RecycleBinFolder", StringComparison.OrdinalIgnoreCase);
            bool isDownloadsPath = IsDownloadsPath(path);
            // 復元済みのダウンロードタブはパスだけ設定済みなので、初回も日付グループをまとめて公開する。
            bool publishNavigationSnapshot = !isNetworkContainer && Items is FileSystemItemCollection &&
                (!NavigationPathIdentity.Equals(CurrentPath, path) || (isDownloadsPath && Items.Count == 0));
            bool refreshingDownloadsView = forceRefresh && IsDownloadsView &&
                NavigationPathIdentity.Equals(networkOriginPath, path);
            
            // パス検証を非同期で実行（ネットワークドライブなどの場合にUIをブロックしないようにする）
            // 高速化：IsValidPath内で既にDirectory.Existsを呼び出しているため、重複チェックを削除
            if (!isShellPath && !isTagPath && !isNetworkContainer && !isRemoteDirectory)
            {
                bool isValid;
                try
                {
                    var validation = Task.Run(() => _fileSystemService.IsValidPath(path));
                    isValid = await validation.WaitAsync(cancellationToken);
                }
                catch (OperationCanceledException) { return false; }
                if (!isValid) return false;
            }

            if (_isClosed || cancellationToken.IsCancellationRequested) return false;

            // The user may have locked this tab during asynchronous validation.
            var redirectAfterValidation = NavigationRedirect?.Invoke(path, false);
            if (redirectAfterValidation != null)
            {
                await CompleteRedirectAsync(redirectAfterValidation);
                return NavigationPathIdentity.Equals(LastNavigationDestination?.CurrentPath, path);
            }

            _isNavigating = true;

            // リフレッシュ（同一パスへの forceRefresh）は「取得完了まで既存一覧を保持」して
            // 最後に差し替えることで、DataGrid が一瞬 0 件になってちらつくのを防ぐ。
            // - FileSystemWatcher: showProgressRing=false
            // - 手動リフレッシュ: showProgressRing=true
            // 既存一覧がある場合は「空にせず」ロード完了後に差し替える（ナビゲーション時のちらつき防止）
            // ※forceRefresh（リフレッシュ）だけでなく、通常のパス移動でも適用する
            bool replaceInsteadOfAppend = Items.Count > 0;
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
            if (!replaceInsteadOfAppend && !publishNavigationSnapshot)
            {
                Items.Clear();
                OnPropertyChanged(nameof(Items));
            }

            // ProgressRing は短時間だと「点滅してチラつく」ので遅延表示にする
            if (showProgressRing)
            {
                if (isNetworkContainer) IsLoading = true;
                else StartLoadingIndicatorDelay(cancellationToken);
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
                return false;
            }

            // 非同期でファイル一覧を読み込み（UIスレッドをブロックしない）
            IEnumerable<FileSystemItem> fileItems;
            bool nameOrdered = false;
            using var pendingWatch = !isRemoteDirectory && !isNetworkContainer && !isShellPath && !isTagPath &&
                !isRecycleBinPath && CurrentPath != path && !_watcherSuspendedForPathChange
                ? new PendingDirectoryWatch(this) : null;
            try
            {
                if (isNetworkContainer)
                {
                    fileItems = UsesDefaultNetworkLoader
                        ? await NetworkBrowserService.Shared.GetItemsAsync(path, cancellationToken, forceRefresh)
                        : await NetworkItemsLoader(path, cancellationToken);
                }
                else if (isTagPath)
                {
                    // SQLiteのAsync APIも同期処理するため、DB照会と実体の確認をUIから離す。
                    fileItems = await GetTaggedItemsAsync(path, cancellationToken);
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
                        bool orderByName = isRemoteDirectory || (_sortColumn == nameof(FileSystemItem.Name) &&
                            _sortAscending && (!isDownloadsPath || refreshingDownloadsView));
                        var load = LoadDirectoryItemsAsync(path, cancellationToken, forceRefresh, orderByName, pendingWatch);
                        (fileItems, nameOrdered) = isRemoteDirectory
                            ? await load.WaitAsync(NetworkBrowserService.EnumerationTimeout, cancellationToken)
                            : await load;
                    }
                }
            }
            catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested)
            {
                return false;
            }
            catch (NetworkEnumerationTimeoutException ex) when (ex.PartialItems.Count > 0 && !cancellationToken.IsCancellationRequested)
            {
                fileItems = NavigationPathIdentity.Equals(CurrentPath, path)
                    ? Items.Concat(ex.PartialItems).GroupBy(item => item.FullPath, StringComparer.OrdinalIgnoreCase).Select(group => group.Last()).ToArray()
                    : ex.PartialItems;
                NavigationErrorReported = true;
                await NetworkErrorNotifier(ex.Message);
            }
            catch (Exception ex) when (isNetworkContainer || isRemoteDirectory || ex is IOException or UnauthorizedAccessException)
            {
                if (cancellationToken.IsCancellationRequested) return false;
                _loadingIndicatorNonce++;
                IsLoading = false;
                _isNavigating = false;
                if ((isNetworkContainer || isRemoteDirectory) && (showProgressRing || !forceRefresh))
                {
                    NavigationErrorReported = true;
                    await NetworkErrorNotifier(ex is TimeoutException
                        ? "ネットワークへの接続がタイムアウトしました。"
                        : ex.Message);
                }
                return false;
            }

            // キャンセルされた場合は処理を中断
            if (cancellationToken.IsCancellationRequested) return false;

            // ローカル列挙と取得済みの先読み結果はこの移動専用。他のローダーの共有結果はコピーする。
            List<FileSystemItem> itemList;
            if (!isNetworkContainer && !isShellPath && !isTagPath && !isRemoteDirectory &&
                fileItems is List<FileSystemItem> owned)
            {
                itemList = owned;
            }
            else if (fileItems is ICollection<FileSystemItem> collection)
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
                    if (cancellationToken.IsCancellationRequested) return false;
                    itemList.Add(item);
                }
            }
            var itemCount = itemList.Count;
            
            // キャンセルされた場合は処理を中断
            if (cancellationToken.IsCancellationRequested) return false;

            // Publish path/history only after the destination has been read successfully.
            var redirectAfterLoad = NavigationRedirect?.Invoke(path, false);
            if (redirectAfterLoad != null)
            {
                await CompleteRedirectAsync(redirectAfterLoad);
                return NavigationPathIdentity.Equals(LastNavigationDestination?.CurrentPath, path);
            }
            // 履歴に追加する場合、現在のパスを戻る履歴に追加し、進む履歴をクリア
            // WPFUIのナビゲーション履歴管理と同様に、ホームページの状態も履歴に追加する
            if (addToHistory && (isNetworkContainer ? networkOriginPath != path : CurrentPath != path))
            {
                // 現在のパスを戻る履歴に追加（最適化のため共通メソッドを使用）
                if (isNetworkContainer) _backHistory.Push(networkOriginPath);
                else PushCurrentPathToHistory(_backHistory);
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
            // 表示形式が変わる前に旧一覧を取り除く。仮想機器が通常の詳細一覧へ
            // 一時的に表示されることや、その行のファイルメタデータ取得を防ぐ。
            if (IsNetworkRoot != NetworkBrowserService.IsRoot(path))
            {
                SelectedItems.Clear();
                SelectedItem = null;
                Items.Clear();
                replaceInsteadOfAppend = false;
            }
            if (CurrentPath != path)
            {
                if (cancellationToken.IsCancellationRequested || _isClosed) return false;
                bool reconcile = pendingWatch?.Adopt(path) == true;
                CurrentPath = path;
                if (reconcile) ScheduleRefresh();
            }
            if (IsHomePage)
            {
                IsHomePage = false;
            }

            // tag: ビューに切り替えたときは、検索/フィルターで空表示になりやすいので一旦クリアする
            if (isTagPath && !forceRefresh)
            {
                ClearSearch();
            }

            if (isNetworkContainer)
            {
                CleanupFileSystemWatcher();
                Items.Clear();
                SelectedItems.Clear();
                SelectedItem = null;
                replaceInsteadOfAppend = false;
                IsTagView = false;
                IsRecycleBinView = false;
                IsDownloadsView = false;
            }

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
            else if (isDownloadsPath)
            {
                // ダウンロードを開くときだけ初期ソートを適用し、表示中の一覧更新では選択した順序を使う。
                if (!refreshingDownloadsView)
                {
                    _sortColumn = "LastModified";
                    _sortAscending = false;
                }
                IsRecycleBinView = false;
                IsDownloadsView = true;
            }
            else
            {
                IsRecycleBinView = false;
                IsDownloadsView = false;
            }

            NotifySortStateChanged();

            // タグ列でソートする場合は、表示順を決める前にタグを揃える。
            bool tagsRequiredForSort = !isNetworkContainer && _sortColumn == nameof(FileSystemItem.TagsText);
            if (tagsRequiredForSort && itemList.Count > 0)
            {
                await Task.Run(() => LoadTagsForItemsAsync(itemList, cancellationToken));
                if (cancellationToken.IsCancellationRequested) return false;
            }

            // 列挙中に列・方向が変更されても、実際の取得順と表示条件の両方が一致した場合だけ省略する。
            bool alreadySorted = nameOrdered && !isRemoteDirectory &&
                _sortColumn == nameof(FileSystemItem.Name) && _sortAscending;
            if (!alreadySorted && itemList.Count > 1000)
            {
                await Task.Run(() => SortItemListParallel(itemList));
            }
            else if (!alreadySorted && itemList.Count > 1)
            {
                await Task.Run(() => SortItemList(itemList));
            }

            // キャンセルされた場合は処理を中断
            if (cancellationToken.IsCancellationRequested) return false;

            // 初回表示と別のローカルフォルダーへの移動は、タグ照会を待たずに一覧を公開する。
            // 同じフォルダーの再読込ではタグが一時的に消えないよう、取得結果をまとめて反映する。
            bool deferInitialTags = !isNetworkContainer && !isShellPath && !isTagPath && !tagsRequiredForSort &&
                (!replaceInsteadOfAppend || (publishNavigationSnapshot && !isRemoteDirectory));
            if (!isNetworkContainer && !tagsRequiredForSort && !deferInitialTags)
                await Task.Run(() => LoadTagsForItemsAsync(itemList, cancellationToken));
            if (cancellationToken.IsCancellationRequested) return false;

            // ちらつき対策：既存一覧がある場合は差し替えで更新する
            if (replaceInsteadOfAppend || publishNavigationSnapshot)
            {
                var skipReplacement = await dispatcher.InvokeAsync(() =>
                {
                    if (cancellationToken.IsCancellationRequested)
                        return true;

                    // 編集中や一括操作をまたいだ自動更新では、途中のスナップショットを公開しない。
                    if (forceRefresh && (IsItemsViewEditing || FileOperationChanges.IsBatchActive || _atomicOperationChanges ||
                        operationBatchRevision != FileOperationChanges.BatchRevision || renameRevision != _itemsRenameRevision))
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
                    return navigationFinalized;
                }

                try
                {
                    if (publishNavigationSnapshot) await PublishNavigationItemsAsync(itemList, cancellationToken);
                    else if ((forceRefresh && !showProgressRing) || Items.Count >= 500 || itemList.Count >= 500)
                    {
                        bool applied = forceRefresh
                            ? await ApplyItemsSnapshotAsync(itemList, cancellationToken, preserveView: !showProgressRing, renameRevision)
                            : await ReplaceItemsInPlaceAsync(itemList, cancellationToken);
                        if (!applied) return false;
                    }
                    else if (forceRefresh && renameRevision != _itemsRenameRevision) ScheduleRefresh();
                    else ReplaceItemsInPlace(itemList, cancellationToken);
                }
                catch (OperationCanceledException) { return false; }
                if (cancellationToken.IsCancellationRequested) return false;
                if (IsPreviewPaneVisible) UpdatePreview(forceReload: true);
                IsLoading = false;

                if (cancellationToken.IsCancellationRequested) return false;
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
                if (deferInitialTags)
                    PendingInitialTags = dispatcher.InvokeAsync(() => RefreshInitialTagsAsync(cancellationToken), System.Windows.Threading.DispatcherPriority.Background).Task.Unwrap();
                return true;
            }

            try
            {
                await AppendInitialItemsAsync(itemList, cancellationToken);
                if (cancellationToken.IsCancellationRequested) return false;
                IsLoading = false;
                _isNavigating = false;
                navigationFinalized = true;

                // FileSystemWatcherを更新（UIスレッドで実行、優先度を下げて起動を高速化）
                _ = dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Background, new System.Action(() =>
                {
                    if (!cancellationToken.IsCancellationRequested)
                    {
                        UpdateFileSystemWatcher(path);
                    }
                }));
                if (deferInitialTags)
                    PendingInitialTags = dispatcher.InvokeAsync(() => RefreshInitialTagsAsync(cancellationToken), System.Windows.Threading.DispatcherPriority.Background).Task.Unwrap();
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
            return navigationFinalized && !cancellationToken.IsCancellationRequested;
        }

        internal TagDatabaseService TagDatabase { get; set; } = new();

        private async Task<IReadOnlyList<FileSystemItem>> GetTaggedItemsAsync(string tagPath, CancellationToken ct)
        {
            // tag:xxx を想定
            var tagKey = tagPath.StartsWith(TagPrefix, StringComparison.OrdinalIgnoreCase)
                ? tagPath.Substring(TagPrefix.Length).Trim()
                : tagPath.Trim();

            if (string.IsNullOrWhiteSpace(tagKey))
                return Array.Empty<FileSystemItem>();

            return await TagDatabase.ReadAsync<IReadOnlyList<FileSystemItem>>(async (conn, token) =>
            {
                var paths = await TagAssignmentsRepository.GetPathsByTagKeyAsync(conn, tagKey, null, token).ConfigureAwait(false);
                if (paths.Count == 0)
                    return Array.Empty<FileSystemItem>();

                var list = new List<FileSystemItem>(paths.Count);
                foreach (var p in paths)
                {
                    if (token.IsCancellationRequested)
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
                            item.DateCreated = di.CreationTime;
                            item.Attributes = di.Attributes;
                            item.IsDirectory = true;
                            item.Extension = string.Empty;
                        }
                        else if (exists && !isDir)
                        {
                            var fi = new FileInfo(normalizedPath);
                            item.FullPath = fi.FullName;
                            item.LastModified = fi.LastWriteTime;
                            item.DateCreated = fi.CreationTime;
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
            }, Array.Empty<FileSystemItem>(), ct).ConfigureAwait(false);
        }

        private static string SanitizePathForFs(string path)
        {
            // Format characters (including emoji joiners) are valid filename characters.
            // Only remove C0 control characters, which Win32 file names cannot contain.
            if (!path.Any(c => c < ' ')) return path;
            return new string(path.Where(c => c >= ' ').ToArray());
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
            ++NavigationRequestVersion;
            IsNetworkSearchPending = false;
            if (TryRedirectNavigation(string.Empty)) return;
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
            if (!IsAutomaticRefreshEnabled || _isClosed) return;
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
        private int _tagRefreshGeneration;
        public async Task RefreshTagsAsync(CancellationToken cancellationToken = default)
        {
            if (!_isClosed && !cancellationToken.IsCancellationRequested && !IsAutomaticRefreshEnabled)
            {
                _deferredTagRefresh = true;
                return;
            }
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
            int generation = ++_tagRefreshGeneration;
            string path = CurrentPath;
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
                if (_isClosed || cancellationToken.IsCancellationRequested || generation != _tagRefreshGeneration || CurrentPath != path) return;
                if (!IsAutomaticRefreshEnabled) { _deferredTagRefresh = true; return; }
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
                // パス一覧を取得
                var paths = itemList.Select(item => item.FullPath).ToList();
                // バッジ用に詳細タグ情報も一括取得（path -> TagDto[]）
                var tagsByPath = await TagDatabase.ReadAsync(
                    (conn, ct) => TagLookupRepository.GetTagsByPathsAsync(conn, paths, null, ct),
                    new Dictionary<string, List<TagDto>>(), cancellationToken).ConfigureAwait(false);

                // 各アイテムにタグ情報を設定
                cancellationToken.ThrowIfCancellationRequested();
                foreach (var item in itemList)
                {
                    item.TagsText = tagsByPath.TryGetValue(item.FullPath, out var names)
                        ? string.Join(", ", names.Select(tag => tag.displayName)) : string.Empty;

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
            var standardPaths = new HashSet<string>(KnownFolderDisplayNames.Paths.Values
                .Where(path => !string.IsNullOrWhiteSpace(path)).Select(NormalizeQuickAccessPath), StringComparer.OrdinalIgnoreCase);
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

                // 移動先の列挙成功後、ホームを離れる直前に呼ばれる。履歴だけ保存し、
                // ピン留めや最近使ったファイルは次にホームを表示するときに取得する。
                SaveQuickAccessRecentFoldersToSettings();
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

        private static List<FileSystemItem> ReadRecentFiles(
            IReadOnlyList<FileSystemItem> recentHistory,
            Func<CancellationToken, IEnumerable<string>> enumerateWindowsRecentFiles,
            CancellationToken ct)
        {
            const int maxItems = 10;
            var recentFiles = new List<FileSystemItem>(maxItems);
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            foreach (var item in recentHistory)
            {
                ct.ThrowIfCancellationRequested();
                if (!item.IsDirectory && File.Exists(item.FullPath) && seen.Add(item.FullPath))
                    recentFiles.Add(item);
                if (recentFiles.Count == maxItems) return recentFiles;
            }

            try
            {
                foreach (var path in enumerateWindowsRecentFiles(ct))
                {
                    ct.ThrowIfCancellationRequested();
                    if (!Path.IsPathFullyQualified(path) || !File.Exists(path)) continue;

                    try
                    {
                        var item = ReadRecentFileMetadata(path);
                        if (seen.Add(item.FullPath)) recentFiles.Add(item);
                    }
                    catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
                    {
                        // 履歴を取得している間にファイルが削除・移動されることがある。
                    }

                    if (recentFiles.Count == maxItems) break;
                }
            }
            catch (Exception ex) when (ex is not OperationCanceledException)
            {
                System.Diagnostics.Trace.TraceWarning($"Windows の最近使用したファイルの取得に失敗: {ex}");
            }

            return recentFiles;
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
                RecordRecentFile(ReadRecentFileMetadata(filePath), ++_recentFileSerial);
                TrimRecentFileVersions();
            }
            catch { }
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
            NotifySortStateChanged();
            PendingSort = SortItemsAsync();
        }

        /// <summary>
        /// 大量の項目を配列に移してからソートします。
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
            var folderMode = _windowSettingsService?.GetSettings().FolderSortMode ?? FolderSortMode.AlwaysFoldersFirst;
            return (x, y) =>
            {
                int grouping = DisplayItemGrouping.Compare(x.IsDirectory, y.IsDirectory, ascending, folderMode);
                if (grouping != 0) return grouping;
                int result = column switch
                {
                    "Size" => x.Size.CompareTo(y.Size),
                    "Extension" => string.Compare(x.Extension, y.Extension, StringComparison.OrdinalIgnoreCase),
                    "LastModified" => x.LastModified.CompareTo(y.LastModified),
                    "DateCreated" => x.DateCreated.CompareTo(y.DateCreated),
                    "DeletedDate" => x.DeletedDate.CompareTo(y.DeletedDate),
                    "FullPath" => string.Compare(x.FullPath, y.FullPath, StringComparison.OrdinalIgnoreCase),
                    "OriginalPath" => string.Compare(x.OriginalPath, y.OriginalPath, StringComparison.OrdinalIgnoreCase),
                    "TagsText" => string.Compare(x.TagsText, y.TagsText, StringComparison.OrdinalIgnoreCase),
                    _ => DisplayFileNameComparer.Compare(x.Name, y.Name)
                };
                if (result == 0) result = DisplayFileNameComparer.Compare(x.Name, y.Name);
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
            if (IsDownloadsView)
                _downloadsGroupBy = groupBy;
            else
                _groupBy = groupBy;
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

            var groupBy = IsDownloadsView ? _downloadsGroupBy : _groupBy;
            PropertyGroupDescription? groupDescription = IsNetworkRoot
                ? new PropertyGroupDescription(nameof(FileSystemItem.NetworkCategoryLabel))
                : groupBy switch
            {
                "Name" => new PropertyGroupDescription("Name", new NameGroupConverter()),
                "Type" => new PropertyGroupDescription(null, new TypeGroupConverter()),
                "DateModified" when IsDownloadsView => DownloadsDateGroupConverter.CreateGroupDescription(),
                "DateModified" => new PropertyGroupDescription(nameof(FileSystemItem.LastModified), new DateModifiedGroupConverter()),
                _ => null
            };

            using (view.DeferRefresh())
            {
                view.GroupDescriptions.Clear();
                if (groupDescription != null)
                    view.GroupDescriptions.Add(groupDescription);
            }

            IsGroupingEnabled = groupDescription != null;
            OnPropertyChanged(nameof(FilteredItemsView));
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
                    System.Text.Rune.TryGetRuneAt(name, 0, out var firstRune);
                    var firstChar = System.Text.Rune.ToUpperInvariant(firstRune);
                    string result = System.Text.Rune.IsLetter(firstChar) ? firstChar.ToString() :
                                    System.Text.Rune.IsDigit(firstChar) ? "0-9" : "#";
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
                if (value is FileSystemItem item)
                {
                    if (item.IsDirectory)
                        return LocalizationHelper.GetString("Folder");
                    if (string.IsNullOrEmpty(item.Extension))
                        return LocalizationHelper.GetString("File");
                    
                    // 拡張子を大文字にして返す（例: .txt -> .TXT）
                    return item.Extension.ToUpperInvariant();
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

                    var dateModifiedDate = (dateModified.Kind == DateTimeKind.Utc ? dateModified.ToLocalTime() : dateModified).Date;

                    if (dateModifiedDate > today)
                        return LocalizationHelper.GetString("FutureDateGroup");
                    else if (dateModifiedDate == today)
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
                                                DateCreated = TryToDateTimeFromObject(TryGetExtendedProperty(item, "System.DateCreated")) ?? DateTime.MinValue,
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

                    string name = SafeToString(TryGetExtendedProperty(item, "System.ItemNameDisplay"))
                        ?? SafeToString(item.Name) ?? string.Empty;
                    string originalPath = SafeToString(TryGetExtendedProperty(item, "System.Recycle.DeletedFrom"))
                        ?? SafeToString(dynamicRecycleBin.GetDetailsOf(item, 1))
                        ?? string.Empty;
                    string deletedDateText = SafeToString(dynamicRecycleBin.GetDetailsOf(item, 2)) ?? string.Empty;
                    DateTime deletedDate = RecycleBinService.ToLocalDeletionTime(TryGetExtendedProperty(item, "System.Recycle.DateDeleted"))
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
                        DateCreated = TryToDateTimeFromObject(TryGetExtendedProperty(item, "System.DateCreated")) ?? DateTime.MinValue,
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
            return ShellFolderStaWorker.RunAsync<IEnumerable<FileSystemItem>>(
                () => GetShellFolderItems(shellPath).ToArray(), cancellationToken);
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
        private string? _watcherPath;
        private int _watcherRevision;

        internal bool SuspendForPathChange()
        {
            var watched = _watcherPath != null;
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
            if (string.Equals(path, _watcherPath, StringComparison.OrdinalIgnoreCase)) return;
            CleanupFileSystemWatcher();
            if (string.IsNullOrEmpty(path) || NetworkBrowserService.IsNetworkContainer(path) ||
                path.StartsWith(ShellPrefix, StringComparison.OrdinalIgnoreCase) ||
                path.StartsWith(TagPrefix, StringComparison.OrdinalIgnoreCase)) return;

            if (NetworkBrowserService.IsRemoteFileSystemPath(path))
            {
                if (!IsAutomaticRefreshEnabled) return;
                _watcherPath = path;
                _ = StartRemoteWatcherAsync(path, _watcherRevision);
                return;
            }

            _fileSystemWatcher = OpenFileSystemWatcher(path);
            if (_fileSystemWatcher != null) _watcherPath = path;
        }

        private async Task StartRemoteWatcherAsync(string path, int revision)
        {
            var dispatcher = _cachedDispatcher ?? Application.Current?.Dispatcher;
            if (dispatcher == null) { _watcherPath = null; return; }
            var watcher = await Task.Run(() => OpenFileSystemWatcher(path)).ConfigureAwait(false);
            try
            {
                await dispatcher.InvokeAsync(() =>
                {
                    if (revision != _watcherRevision) return;
                    if (watcher?.EnableRaisingEvents != true)
                    {
                        _watcherPath = null;
                        return;
                    }
                    _fileSystemWatcher = watcher;
                    watcher = null;
                }, System.Windows.Threading.DispatcherPriority.Background);
            }
            catch (OperationCanceledException) { }
            finally { watcher?.Dispose(); }
        }

        private FileSystemWatcher? OpenFileSystemWatcher(string path, PendingDirectoryWatch? pending = null)
        {
            FileSystemWatcher? watcher = null;
            try
            {
                watcher = new FileSystemWatcher(path)
                {
                    // 内容・属性の変更も一覧のサイズ、更新日時、プレビューに反映する。
                    NotifyFilter = NotifyFilters.FileName | NotifyFilters.DirectoryName |
                                   NotifyFilters.Size | NotifyFilters.LastWrite | NotifyFilters.Attributes,
                    IncludeSubdirectories = false,
                    InternalBufferSize = 32 * 1024 // SMB 上の上限は 64 KB
                };

                // イベントハンドラーを登録
                watcher.Created += OnFileSystemChanged;
                watcher.Deleted += OnFileSystemChanged;
                watcher.Renamed += OnFileSystemRenamed;
                watcher.Changed += OnFileSystemChanged;
                watcher.Error += OnFileSystemWatcherError;
                pending?.Observe(watcher);
                watcher.EnableRaisingEvents = true;
                return watcher;
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or ArgumentException or System.ComponentModel.Win32Exception)
            {
                watcher?.Dispose();
                return null;
            }
        }

        /// <summary>
        /// ファイルシステムの変更イベントハンドラー
        /// </summary>
        private void OnFileSystemChanged(object sender, FileSystemEventArgs e)
        {
            if (!ReferenceEquals(sender, _fileSystemWatcher)) return;
            CloudStatusCache.Shared.Invalidate(e.FullPath);
            // 初回移動の引き継ぎ中は CurrentPath がまだ空の場合もある。
            ScheduleRefresh();
        }

        /// <summary>
        /// ファイルシステムのリネームイベントハンドラー
        /// </summary>
        private void OnFileSystemRenamed(object sender, RenamedEventArgs e)
        {
            if (!ReferenceEquals(sender, _fileSystemWatcher)) return;
            CloudStatusCache.Shared.Invalidate(e.OldFullPath);
            CloudStatusCache.Shared.Invalidate(e.FullPath);
            // リネーム編集中もDB更新は必要。一覧の更新だけを末尾で抑制する。
            if (!string.IsNullOrEmpty(_watcherPath ?? CurrentPath))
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
            var currentPath = _watcherPath ?? CurrentPath;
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
                        // SMB は再列挙の成功後に張り直し、切断中の再接続ループを避ける。
                        // ローカルは編集中も通知を受けられるよう、その場で監視を復旧する。
                        CleanupFileSystemWatcher();
                        if (!NetworkBrowserService.IsRemoteFileSystemPath(currentPath))
                            UpdateFileSystemWatcher(currentPath);
                        ScheduleRefresh();
                    }), System.Windows.Threading.DispatcherPriority.Background);
                }
            }
        }

        internal bool HasPendingSessionEdits => _isRenaming ||
            (FilteredItemsView is IEditableCollectionView editable &&
             (editable.IsEditingItem || editable.IsAddingNew));

        private bool IsItemsViewEditing => HasPendingSessionEdits || _itemsViewRefreshDeferrals > 0;

        private long _lastFileListArrowInput = -1000;
        internal void RecordFileListArrowInput() => _lastFileListArrowInput = Environment.TickCount64;
        private bool IsFileListArrowInputRecent => Environment.TickCount64 - _lastFileListArrowInput < 250;

        /// <summary>
        /// リフレッシュをスケジュールします（スロットリング付き）
        /// </summary>
        private void ScheduleRefresh()
        {
            if (_isClosed) return;
            var dispatcher = _cachedDispatcher ?? System.Windows.Application.Current?.Dispatcher;
            if (dispatcher == null || dispatcher.HasShutdownStarted) return;
            int revision = Volatile.Read(ref _watcherRevision);
            if (Interlocked.Exchange(ref _postedRefreshRevision, revision) == revision) return;

            // UIスレッドで実行
            dispatcher.BeginInvoke(new System.Action(() =>
            {
                Interlocked.CompareExchange(ref _postedRefreshRevision, -1, revision);
                if (_isClosed || revision != _watcherRevision || _refreshPending) return;
                if (!IsAutomaticRefreshEnabled)
                {
                    _deferredFolderRefresh = true;
                    return;
                }
                _refreshPending = true;
                // タイマーが存在しない場合は作成
                if (_refreshTimer == null)
                {
                    _refreshTimer = new System.Windows.Threading.DispatcherTimer
                    {
                        Interval = TimeSpan.FromMilliseconds(500) // 500ms間隔で更新
                    };
                    _refreshTimer.Tick += async (s, e) =>
                    {
                        if (_isClosed || !ReferenceEquals(s, _refreshTimer))
                        {
                            (s as System.Windows.Threading.DispatcherTimer)?.Stop();
                            return;
                        }
                        if (!IsAutomaticRefreshEnabled)
                        {
                            _deferredFolderRefresh = true;
                            _refreshTimer.Stop();
                            _refreshPending = false;
                            return;
                        }
                        // 編集中はタイマーと保留状態を維持し、終了後にまとめて反映する。
                        // Refresh は同じパスの進行中の Task を返す。列挙が済んだ直後も
                        // 外側の Task が完了するまでは要求を消費せず、次の tick で再取得する。
                        if (FileOperationChanges.IsBatchActive || _atomicOperationChanges || IsItemsViewEditing ||
                            IsNavigationPending || IsFileListArrowInputRecent ||
                            _applyingOperationChanges || _operationChanges.Count != 0 ||
                            (_pendingExplicitRefresh is { IsCompleted: false } &&
                             NavigationPathIdentity.Equals(_pendingExplicitRefreshPath, CurrentPath))) return;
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
            _pasteRowsRequest = null;
            _operationChangesTimer?.Stop();
            _operationChanges.Clear();
            _operationRetries.Clear();
            CleanupGridLines();
            if (_windowSettingsService != null) _windowSettingsService.FolderSortModeChanged -= OnFolderSortModeChanged;
            NavigationRedirect = null;
            CancelPendingUiWork();
            CleanupStatusBar();
            _isClosed = true;
            _cloudStatus?.Dispose();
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
            Interlocked.Increment(ref _watcherRevision);
            _watcherPath = null;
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
        private async Task CutItems()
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
                
                // DataObjectを作成して、FileDropとFastExplorerCutFormatの両方を設定
                var dataObject = new System.Windows.DataObject();
                
                // Windows標準のFileDrop形式を設定（シェルコンテキストメニューで認識される）
                dataObject.SetFileDropList(fileList);
                
                // FastExplorer独自の形式も設定（Ctrl+Vでの貼り付け時に使用）
                dataObject.SetData(FastExplorerCutFormat, true);
                dataObject.SetData(CutClipboardState.DropEffectFormat, new MemoryStream(BitConverter.GetBytes(2u)));
                
                // クリップボードに設定
                System.Windows.Clipboard.SetDataObject(dataObject, copy: true);
                CutClipboardState.Current.RequestRefresh();
            }
            catch (Exception error)
            {
                System.Diagnostics.Trace.TraceError("切り取り処理に失敗: " + error);
                await ShowErrorDialogAsync(LocalizationHelper.GetString("Error", "エラー"),
                    LocalizationHelper.GetString("CutFailed"));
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
            try
            {
                var sequence = CutClipboardState.GetSequence();
                var dataObject = System.Windows.Clipboard.GetDataObject();
                if (dataObject != null) await PasteClipboardItemsAsync(dataObject, sequence);
            }
            catch (Exception error)
            {
                await ReportPasteErrorAsync(error);
            }
        }

        internal FileTransferContext? LastTransferOperation { get; private set; }

        internal Task PasteItemsAsync(System.Windows.IDataObject dataObject) => PasteClipboardItemsAsync(dataObject, null);

        private async Task PasteClipboardItemsAsync(System.Windows.IDataObject dataObject, uint? clipboardSequence)
        {
            if (IsNetworkContainer) return;
            // 操作開始時の貼り付け先を保持し、途中のタブ移動に影響されないようにする。
            var pasteTargetPath = CurrentPath;
            UndoRedoService? undoRedoService = null;
            try
            {
                // 現在のパスが空の場合はホームページなので、貼り付けできない
                if (string.IsNullOrEmpty(pasteTargetPath) || IsHomePage)
                {
                    return;
                }

                var paths = CutClipboardState.ReadFileDrop(dataObject);
                if (paths.Length == 0) return;

                // カット操作かどうかを判定
                // 仕様: Ctrl+X/Vで切り取り貼り付けする場合、ドライブが異なる場合はコピー、同じ場合は移動
                bool hasCutFormat = CutClipboardState.IsCut(dataObject);
                if (clipboardSequence is { } sequence)
                {
                    if (CutClipboardState.GetSequence() != sequence) return;
                    if (hasCutFormat)
                        paths = paths.Where(path => !CutClipboardState.Current.WasMoved(sequence, path)).ToArray();
                }
                if (paths.Length == 0) return;

                // 各ファイル/フォルダを処理
                var dispatcher = _cachedDispatcher ??= System.Windows.Application.Current?.Dispatcher;
                if (dispatcher == null)
                    return;

                undoRedoService = App.Services.GetService(typeof(UndoRedoService)) as UndoRedoService;
                var operation = new FileTransferContext();
                LastTransferOperation = operation;
                var pasteSources = await BackgroundFileWork.Run(() => TransferSource.Capture(paths));
                var planned = pasteSources.Select(source => operation.Plan(source.FullPath,
                    Path.Combine(pasteTargetPath, Path.GetFileName(source.FullPath)),
                    hasCutFormat && !ExplorerPageViewModel.IsDifferentDrive(source.FullPath, pasteTargetPath) ? TransferKind.Move : TransferKind.Copy)).ToArray();
                try
                {
                    for (int index = 0; index < pasteSources.Length; index++)
                    {
                        if (operation.IsCancellationRequested) break;
                        var source = pasteSources[index];
                        var sourcePath = source.FullPath;
                        var item = planned[index];
                        if (string.IsNullOrEmpty(Path.GetFileName(sourcePath)) || string.Equals(sourcePath, pasteTargetPath, StringComparison.OrdinalIgnoreCase))
                        {
                            item.Status = TransferStatus.Skipped;
                            continue;
                        }
                        if (!await BackgroundFileWork.Run(() => source.IsOriginal))
                        {
                            item.Status = TransferStatus.Failed;
                            item.Error = new IOException("操作元が変更されました。");
                            continue;
                        }
                        var sourceParent = Path.GetDirectoryName(sourcePath);
                        bool isCutOperation = item.Kind == TransferKind.Move;
                        if (isCutOperation && string.Equals(sourceParent, pasteTargetPath, StringComparison.OrdinalIgnoreCase))
                        {
                            item.Status = TransferStatus.Skipped;
                            continue;
                        }
                        if (isCutOperation)
                            await _fileSystemService.MoveItemWithResultAsync(sourcePath, pasteTargetPath, operation, undoRedoService != null, item);
                        else
                        {
                            var fileName = Path.GetFileName(sourcePath);
                            var destinationPath = Path.Combine(pasteTargetPath, fileName);
                            var finalDestinationPath = destinationPath;
                            bool isSameFolder = string.Equals(sourceParent, pasteTargetPath, StringComparison.OrdinalIgnoreCase);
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
                            await _fileSystemService.CopyItemWithResultAsync(sourcePath, finalDestinationPath, operation, undoRedoService != null, item);
                        }
                    }
                }
                finally
                {
                    operation.AddHistory(undoRedoService, "貼り付け");
                    if (clipboardSequence.HasValue)
                        CutClipboardState.Current.Complete(clipboardSequence.Value, operation);
                    CutClipboardState.Current.RequestRefresh();
                }

                // FileTransferの操作完了通知が該当タブへ差分を反映する。
                // Watcherを受信できない場合も、部分的に完了した項目を含めて更新する。
                if (clipboardSequence.HasValue)
                {
                    // サブフォルダーへの移動と復旧が必要な上書きには専用の通知がある。
                    var failures = operation.Items.Where(item => item.Error is not null and
                            not TransferIntoSubfolderException and not FileRecoveryRequiredException)
                        .DistinctBy(item => item.Error).ToArray();
                    if (failures.Length > 0)
                    {
                        foreach (var item in failures)
                            System.Diagnostics.Trace.TraceError($"貼り付け処理に失敗: {item.SourcePath}: {item.Error}");
                        var details = failures.Take(5).Select(item =>
                        {
                            var reason = GetPasteFailureReason(item.Error!);
                            return reason == null ? item.SourcePath : $"{item.SourcePath}{Environment.NewLine}{reason}";
                        });
                        await ShowErrorDialogAsync(LocalizationHelper.GetString("Error", "エラー"),
                            LocalizationHelper.GetString("PasteFailed") + Environment.NewLine + string.Join(Environment.NewLine + Environment.NewLine, details));
                    }
                }
            }
            catch (Exception error)
            {
                if (clipboardSequence.HasValue) await ReportPasteErrorAsync(error);
                else System.Diagnostics.Trace.TraceError("貼り付け処理に失敗: " + error);
            }
        }

        private async Task ReportPasteErrorAsync(Exception error)
        {
            System.Diagnostics.Trace.TraceError("貼り付け処理に失敗: " + error);
            await ShowErrorDialogAsync(LocalizationHelper.GetString("Error", "エラー"),
                LocalizationHelper.GetString("PasteFailed"));
        }

        internal static string? GetPasteFailureReason(Exception error)
            => RenameErrors.NativeCode(error.GetBaseException()) switch
            {
                5 => LocalizationHelper.GetString("TransferAccessDenied"),
                32 or 33 => LocalizationHelper.GetString("TransferItemInUse"),
                _ => null
            };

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
        private async Task CreateNewFolder() => await CreateNewFolderAsync();

        /// <summary>
        /// 現在のディレクトリに新しいファイルを作成します
        /// </summary>
        [RelayCommand]
        private async Task CreateNewFile()
        {
            if (IsRecycleBinView || IsNetworkContainer) return;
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

        private static readonly StaWorkScheduler RecycleWorker = new(1);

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
            var permanentSelection = parameter as PermanentDeleteSelection;
            bool permanently = permanentSelection != null;
            var fixedTargets = parameter as DeleteTarget[];
            if (fixedTargets != null)
            {
                itemsToDelete = new List<FileSystemItem>();
            }
            else if (permanentSelection != null)
            {
                itemsToDelete = permanentSelection.Items;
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

            if (IsRecycleBinView)
            {
                // 元パスを通常削除すると、同じ場所に作られた別のファイルを削除してしまう。
                // 完全削除の確認と実行は、ごみ箱のシェル項目に対して行う。
                if (fixedTargets == null)
                {
                    if (permanently) await DeleteRecycleBinSelectionAsync(itemsToDelete, shiftDelete: true);
                    else await DeleteRecycleBinItemsAsync(itemsToDelete);
                }
                return;
            }

            // 確認中に選択やWatcherの項目パスが変わっても、確認した対象だけを削除する。
            var deleteTargets = fixedTargets;
            DeleteTarget.Selection[]? selection = null;
            if (deleteTargets == null)
            {
                if (itemsToDelete.Count == 0) return;
                var parent = CurrentPath;
                selection = DeleteTarget.Snapshot(itemsToDelete);
                deleteTargets = await Task.Run(() => DeleteTarget.CaptureSelections(selection, permanently));
                if (_isClosed || !string.Equals(parent, CurrentPath, StringComparison.OrdinalIgnoreCase)) return;
            }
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
                var focus = FileListDialogFocus.Capture(this);
                var ownerWindow = focus?.Owner ?? System.Windows.Application.Current?.MainWindow;
                if (ownerWindow != null)
                {
                    ownerWindow.Activate();
                }

                var messageBox = permanently ? new PermanentDeleteConfirmation(selection!) : new Wpf.Ui.Controls.MessageBox
                {
                    Title = LocalizationHelper.GetString("DeleteConfirmTitle"),
                    Content = message,
                    PrimaryButtonText = LocalizationHelper.GetString("Yes"),
                    CloseButtonText = LocalizationHelper.GetString("No"),
                    Owner = ownerWindow
                };

                messageBox.Owner = ownerWindow;
                try { return await messageBox.ShowCenteredAsync(); }
                finally { if (focus != null) await focus.RestoreAsync(); }
            }, System.Windows.Threading.DispatcherPriority.Normal);

            var result = await await resultTask;

            if (result == Wpf.Ui.Controls.MessageBoxResult.Primary)
            {
                List<DeleteTarget> failedItems;
                if (permanently)
                    failedItems = await BackgroundFileWork.Run(() => DeleteTargets(deleteTargets, null, null, permanently: true));
                else
                {
                    var recycleBinService = App.Services.GetService(typeof(RecycleBinService)) as RecycleBinService;
                    var undoRedoService = App.Services.GetService(typeof(UndoRedoService)) as UndoRedoService;
                    failedItems = await BackgroundFileWork.RunAsync(() => RecycleWorker.RunAsync(
                        () => DeleteTargetsToRecycleBin(deleteTargets, recycleBinService, undoRedoService)));
                }

                if (failedItems.Count != 0)
                {
                    // 一部の削除に失敗した場合、エラーメッセージを表示
                    await await dispatcher.InvokeAsync(async () =>
                    {
                        var focus = FileListDialogFocus.Capture(this);
                        var errorOwnerWindow = focus?.Owner ?? System.Windows.Application.Current?.MainWindow;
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

                        try { await errorMessageBox.ShowCenteredAsync(); }
                        finally { if (focus != null) await focus.RestoreAsync(); }
                    });

                }
            }
        }

        // The confirmation owns one history entry, including when only some targets succeed.
        internal List<DeleteTarget> DeleteTargetsToRecycleBin(DeleteTarget[] targets,
            RecycleBinService? recycleBinService, UndoRedoService? history)
            => DeleteTargets(targets, recycleBinService, history, permanently: false);

        internal List<DeleteTarget> DeleteTargets(DeleteTarget[] targets,
            RecycleBinService? recycleBinService, UndoRedoService? history, bool permanently)
        {
            var changedPaths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var failed = new List<DeleteTarget>();
            var operations = new List<IUndoableOperation>();
            try
            {
                if (permanently)
                {
                    using var batch = FileOperationChanges.BeginBatch();
                    return _fileSystemService.DeletePermanently(targets, changedPaths);
                }
                foreach (var target in targets)
                {
                    if (_fileSystemService.DeleteToRecycleBin(target, changedPaths))
                    {
                        if (history != null && recycleBinService != null)
                            operations.Add(new DeleteOperation(target.FullPath, target.IsDirectory, recycleBinService));
                    }
                    else failed.Add(target);
                }
            }
            finally
            {
                // Reconcile the selected paths once, including partial changes after a Shell error.
                if (changedPaths.Count > 0) FileOperationChanges.Notify(changedPaths.ToArray());
                // Keep completed deletions undoable even if a later target unexpectedly throws.
                if (operations.Count > 0)
                    history!.AddOperation(operations.Count == 1 ? operations[0]
                        : new BatchOperation(operations, $"削除: {operations.Count}項目"));
            }
            return failed;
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
            if (parameter is (string oldPath, string newName))
                await RenameItemAsync(oldPath, newName);
        }

        internal async Task<bool> RenameItemAsync(string oldPath, string newName, bool preserveContainers = false)
        {
            if (IsNetworkContainer || IsRecycleBinView || IsHomePage || string.IsNullOrEmpty(CurrentPath) ||
                string.IsNullOrWhiteSpace(newName))
                return false;

            // 無効な文字が含まれていないかチェック
            var invalidChars = Path.GetInvalidFileNameChars();
            if (newName.IndexOfAny(invalidChars) >= 0)
            {
                await ShowErrorMessageAsync(LocalizationHelper.GetString("InvalidFileNameCharacters"));
                return false;
            }

            // 名前変更の完了までファイル監視による一覧更新を抑止する。
            BeginRename();
            try
            {
                var directory = Path.GetDirectoryName(oldPath);
                if (directory == null)
                    return false;

                var newPath = Path.Combine(directory, newName);

                // All probes, identity/history capture, native I/O and tag updates
                // run on a tracked worker, including for slow SMB paths.
                var result = await RenameFeedback.RunAsync(_fileSystemService, oldPath, newName, DialogPresentation.ActiveOwner());
                if (!result.Success) return false;

                // Undo/Redo操作を記録
                var undoRedoService = App.Services.GetService(typeof(UndoRedoService)) as UndoRedoService;
                if (undoRedoService != null)
                {
                    undoRedoService.AddOperation(result.History!);
                }

                UpdateRenamedItem(oldPath, newPath, result.Size, preserveContainers);
                return true;
            }
            catch (Exception ex)
            {
                await ShowErrorMessageAsync(LocalizationHelper.GetString("RenameFailedWithError", new object[] { ex.Message }));
                return false;
            }
            finally { EndRename(); }
        }

        /// <summary>
        /// リネームされたアイテムだけを更新します（全体のリフレッシュを避けてチラつきを防ぐ）
        /// </summary>
        /// <param name="oldPath">リネーム前のパス</param>
        /// <param name="newPath">リネーム後のパス</param>
        /// <returns>更新されたアイテム、見つからない場合はnull</returns>
        public FileSystemItem? UpdateRenamedItem(string oldPath, string newPath, long? size = null)
            => UpdateRenamedItem(oldPath, newPath, size, preserveContainers: false);

        internal bool CanRepositionRenameWithoutReset =>
            CanUpdateItemsWithoutReset && string.IsNullOrWhiteSpace(SearchText);

        private bool CanUpdateItemsWithoutReset =>
            _itemsViewRefreshDeferrals == 0 && _renamedItemsPendingSort.Count == 0 &&
            _itemsViewSource?.View is { } view && view.GroupDescriptions.Count == 0 &&
            view.Filter == FilterItem;

        internal FileSystemItem? UpdateRenamedItem(string oldPath, string newPath, long? size, bool preserveContainers,
            bool keepRowPosition = false)
        {
#if DEBUG
            using var timing = RenameDiagnostics.Measure("ui.reconcile");
#endif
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
                    // A listing read before this rename must never put the old
                    // path back or replace the row the user is navigating from.
                    ++_itemsRenameRevision;
                    item.ApplyRename(newPath, size);
                    if (keepRowPosition && CanRepositionRenameWithoutReset)
                    {
                        // The user has already started navigating. Publish the
                        // new path now and let the scheduled refresh sort after input.
                        ScheduleRefresh();
                        updatedItem = item;
                        return;
                    }
                    bool repositionOnly = preserveContainers && CanRepositionRenameWithoutReset;
                    _renamedItemsPendingSort.Add(item);
                    
                    // CollectionViewSourceのViewをリフレッシュして、ソート順序を更新
                    // ※ DataGrid の EditItem トランザクション中は Refresh が例外になるため、必要なら遅延させる
                    if (repositionOnly)
                        RepositionRenamedItems();
                    else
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
                        RefreshItemsView(v2);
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
                RefreshItemsView(view);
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

                await messageBox.ShowCenteredAsync();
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
            var searchText = _searchPattern;
            if (searchText.Length == 0)
                return true;

            if (_hasSearchWildcard)
            {
                if (_suffixDigits != 0 && (fileItem.Name.Length < _suffixOffset ||
                    !fileItem.Name.AsSpan(fileItem.Name.Length - _suffixOffset, _suffixDigits)
                        .SequenceEqual(searchText.AsSpan(searchText.Length - _suffixOffset, _suffixDigits))))
                    return false;
                return System.IO.Enumeration.FileSystemName.MatchesSimpleExpression(searchText, fileItem.Name, ignoreCase: true);
            }
            
            // 名前で検索（大文字小文字を区別しない）
            if (fileItem.Name.Contains(searchText, StringComparison.OrdinalIgnoreCase))
                return true;

            // 拡張子で検索（ドットなしで検索可能）
            return fileItem.Extension.AsSpan().TrimStart('.').Contains(searchText.AsSpan(), StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>
        /// フィルターを適用します
        /// </summary>
        private void ApplyFilter()
        {
            RefreshItemsView(FilteredItemsView);
        }

        internal event EventHandler? ItemsViewRefreshing;
        internal event EventHandler? ItemsViewRefreshed;

        private int _itemsViewRefreshDeferrals;
        private ICollectionView? _deferredItemsViewRefresh;
        private readonly HashSet<FileSystemItem> _renamedItemsPendingSort = [];
        private int _itemsRenameRevision;

        // Keep a right-click target in place until its menu has closed. Unlike
        // ICollectionView.DeferRefresh, this also permits selection and currency
        // operations while the menu is open.
        internal IDisposable DeferItemsViewRefresh()
        {
            _itemsViewRefreshDeferrals++;
            return new ItemsViewRefreshLease(this);
        }

        private sealed class ItemsViewRefreshLease(ExplorerViewModel owner) : IDisposable
        {
            private ExplorerViewModel? _owner = owner;
            public void Dispose()
            {
                var model = Interlocked.Exchange(ref _owner, null);
                if (model == null || --model._itemsViewRefreshDeferrals != 0) return;
                var view = model._deferredItemsViewRefresh;
                model._deferredItemsViewRefresh = null;
                if (view == null) return;
                var dispatcher = model._cachedDispatcher ?? Application.Current?.Dispatcher;
                // Closed may run inside a menu command. Let that command capture
                // its target before sorting invalidates virtualized containers.
                dispatcher?.BeginInvoke(System.Windows.Threading.DispatcherPriority.ContextIdle, new Action(() =>
                {
                    if (!model._isClosed && ReferenceEquals(model.FilteredItemsView, view))
                        model.TryRefreshItemsView();
                }));
            }
        }

        private void RefreshItemsView(ICollectionView? view)
        {
            if (view == null) return;
            if (_itemsViewRefreshDeferrals > 0)
            {
                _deferredItemsViewRefresh = view;
                return;
            }
            ItemsViewRefreshing?.Invoke(this, EventArgs.Empty);
            try
            {
                RepositionRenamedItems();
                view.Refresh();
            }
            finally { ItemsViewRefreshed?.Invoke(this, EventArgs.Empty); }
        }

        private void RepositionRenamedItems()
        {
            if (_renamedItemsPendingSort.Count == 0) return;
            var renamed = _renamedItemsPendingSort.Where(Items.Contains).ToArray();
            _renamedItemsPendingSort.Clear();
            var compare = CreateItemComparison();
            bool wasBulkUpdating = _isBulkUpdatingItems;
            _isBulkUpdatingItems = true;
            try
            {
                // The source collection owns ordering; View.Refresh only filters
                // it. Move a single renamed item before restoring row focus,
                // rather than leaving its eventual move to a watcher snapshot.
                if (renamed.Length == 1)
                {
                    var item = renamed[0];
                    int oldIndex = Items.IndexOf(item);
                    int low = 0, high = Items.Count - 1;
                    while (low < high)
                    {
                        int middle = low + (high - low) / 2;
                        var other = Items[middle >= oldIndex ? middle + 1 : middle];
                        if (compare(other, item) < 0) low = middle + 1;
                        else high = middle;
                    }
                    if (oldIndex != low) Items.Move(oldIndex, low);
                }
                else if (renamed.Length > 1)
                {
                    // Several command-driven renames may share a menu lease.
                    // Remove their changed keys before binary insertion into the
                    // unchanged, sorted remainder. Preserve the item instances.
                    foreach (var item in renamed) Items.Remove(item);
                    Array.Sort(renamed, compare);
                    foreach (var item in renamed)
                    {
                        int low = 0, high = Items.Count;
                        while (low < high)
                        {
                            int middle = low + (high - low) / 2;
                            if (compare(Items[middle], item) < 0) low = middle + 1;
                            else high = middle;
                        }
                        Items.Insert(low, item);
                    }
                }
            }
            finally { _isBulkUpdatingItems = wasBulkUpdating; }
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
                // 消えた行を先に除去する。残る行を先に Move すると、削除対象が
                // 末尾まで1行ずつ押し出され、選択・フォーカスもその行を追ってしまう。
                var retainedItems = new HashSet<FileSystemItem>(newItems.Select(next =>
                    existing.TryGetValue(next.FullPath, out var retained) && retained.IsDirectory == next.IsDirectory
                        ? retained : next), ReferenceEqualityComparer.Instance);
                for (int i = items.Count - 1; i >= 0; i--)
                {
                    if (!retainedItems.Contains(items[i])) items.RemoveAt(i);
                }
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
                RefreshAfterItemsSnapshot(preserveView: false, filterChanged: false);
                StatusBarText = Items.Count + LocalizationHelper.GetString("ItemsSuffix", "個の項目");
                // ExplorerPageViewModel は Items の PropertyChanged でステータスバーを更新しているため、
                // コレクション内容変更後に明示的に通知する（Items.Count が 0 のままに見えるのを防ぐ）
                OnPropertyChanged(nameof(Items));
            }
        }

        private bool RefreshRetainedItem(FileSystemItem retained, FileSystemItem next)
        {
            if (retained.HasSameSnapshot(next)) return false;
            bool filterChanged = FilterItem(retained) != FilterItem(next);
            retained.RefreshFrom(next);
            return filterChanged;
        }

        private void RefreshAfterItemsSnapshot(bool preserveView, bool filterChanged)
        {
            bool needsReset = !preserveView || filterChanged || _initialAppendFilterDirty || !CanUpdateItemsWithoutReset;
            _initialAppendFilterDirty = false;
            if (needsReset) TryRefreshItemsView();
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
                    using var stream = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
                    var metadata = BitmapDecoder.Create(stream, BitmapCreateOptions.DelayCreation, BitmapCacheOption.None).Frames[0];
                    int width = metadata.PixelWidth, height = metadata.PixelHeight;
                    stream.Position = 0;
                    var bmp = new BitmapImage();
                    bmp.BeginInit();
                    bmp.CacheOption = BitmapCacheOption.OnLoad;
                    bmp.StreamSource = stream;
                    // Bound the longer edge without stretching or enlarging small images.
                    if (width >= height) bmp.DecodePixelWidth = Math.Min(width, 800);
                    else bmp.DecodePixelHeight = Math.Min(height, 800);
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
            catch (Exception ex)
            {
                System.Diagnostics.Trace.TraceWarning($"Image preview failed: {ex}");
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
            if (_isClosed || IsHomePage || IsRecycleBinView || IsNetworkContainer || string.IsNullOrEmpty(CurrentPath))
                return null;

            var parent = CurrentPath;
            var revision = FolderPathRevision;
            try
            {
                var item = await RunNewItemWorkAsync(() =>
                {
                    var created = _fileSystemService.CreateFolderInfo(parent);
                    return new FileSystemItem
                    {
                        FullPath = created.FullName,
                        Name = created.Name,
                        IsDirectory = true,
                        Attributes = created.Attributes,
                        DateCreated = created.CreationTime,
                        LastModified = created.LastWriteTime
                    };
                });
                // A snapshot already being published can predate the create. Let it finish
                // before inserting, and discard the UI result if the folder was left.
                while (!_isClosed && !IsHomePage && revision == FolderPathRevision)
                {
                    if (_activeNavigationTask is { IsCompleted: false } navigation) await navigation;
                    else if (!PendingSort.IsCompleted) await PendingSort;
                    else if (_activeOperationChanges is { IsCompleted: false } changes) await changes;
                    else
                    {
                        PublishCreatedFolder(item);
                        OnNewItemCreated(item.FullPath);
                        return item.FullPath;
                    }
                }
                return null;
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

        private void PublishCreatedFolder(FileSystemItem item)
        {
            if (Items.Any(row => string.Equals(row.FullPath, item.FullPath, StringComparison.OrdinalIgnoreCase))) return;

            var compare = CreateItemComparison();
            int start = 0, end = Items.Count;
            while (start < end)
            {
                int middle = start + (end - start) / 2;
                if (compare(Items[middle], item) <= 0) start = middle + 1;
                else end = middle;
            }
            Items.Insert(start, item);
            StatusBarText = Items.Count + LocalizationHelper.GetString("ItemsSuffix", "個の項目");
            OnPropertyChanged(nameof(Items));
        }

        /// <summary>
        /// 新しいテキストファイルを作成します
        /// </summary>
        /// <returns>作成されたファイルのパス。失敗した場合はnull</returns>
        public async Task<string?> CreateNewTextFileAsync()
        {
            if (IsRecycleBinView || IsNetworkContainer) return null;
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
            if (IsRecycleBinView || IsNetworkContainer || string.IsNullOrEmpty(CurrentPath)) return null;
            var parent = CurrentPath; int revision = _navigationUiRevision;
            try
            {
                var filter = LocalizationHelper.GetString("AllFiles", "All files (*.*)|*.*");
                if (!filter.Contains('|')) filter = "All files (*.*)|*.*";
                var dialog = new Microsoft.Win32.OpenFileDialog
                {
                    Title = LocalizationHelper.GetString("SelectShortcutTarget", "ショートカットの作成先を選択"),
                    Filter = filter, CheckFileExists = true
                };
                if (dialog.ShowDialog() != true) return null;
                var path = await CreateShortcutInFolderAsync(parent, dialog.FileName, Path.GetFileNameWithoutExtension(dialog.FileName) + ".lnk");
                if (path == null || !CanPublishNewItem(parent, revision)) return null;
                var refresh = Refresh(); revision = _navigationUiRevision; await refresh;
                return CanPublishNewItem(parent, revision) ? path : null;
            }
            catch (Exception ex)
            {
                if (!_isClosed) await ShowErrorDialogAsync(LocalizationHelper.GetString("Error", "エラー"),
                    LocalizationHelper.GetString("FailedToCreateShortcut", "ショートカットの作成に失敗しました。") + "\n" + ex.Message);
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
            var type = Type.GetTypeFromProgID("WScript.Shell") ?? throw new InvalidOperationException(
                LocalizationHelper.GetString("WScriptShellCreationError", "WScript.Shell COMオブジェクトを作成できませんでした。"));
            dynamic? shell = Activator.CreateInstance(type);
            dynamic? shortcut = null;
            try
            {
                shortcut = shell?.CreateShortcut(shortcutPath);
                shortcut?.TargetPath = targetPath;
                shortcut?.Description = LocalizationHelper.GetString("ShortcutDescription", new object[] { targetPath });
                shortcut?.WorkingDirectory = Path.GetDirectoryName(targetPath) ?? "";
                shortcut?.Save();
            }
            finally
            {
                if (shortcut is object ownedShortcut && System.Runtime.InteropServices.Marshal.IsComObject(ownedShortcut))
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(ownedShortcut);
                if (shell is object ownedShell && System.Runtime.InteropServices.Marshal.IsComObject(ownedShell))
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(ownedShell);
            }
        }

        /// <summary>
        /// クリップボードからショートカットを貼り付けます
        /// </summary>
        public async Task<bool> PasteShortcutAsync()
        {
            if (IsNetworkContainer || string.IsNullOrEmpty(CurrentPath)) return false;
            var parent = CurrentPath; int revision = _navigationUiRevision;
            try
            {
                // OLEデータは画面側で取得し、plainな値だけをworkerに渡す。
                var data = System.Windows.Clipboard.GetDataObject();
                if (data == null) return false;
                var paths = ReadShortcutDropPaths(data);
                var text = ReadShortcutText(data);
                int count = await PasteShortcutDataAsync(parent, paths, text);
                if (!CanPublishNewItem(parent, revision)) return count > 0;
                if (count == 0)
                {
                    await ShowErrorDialogAsync(LocalizationHelper.GetString("Error", "エラー"),
                        LocalizationHelper.GetString("NoShortcutInClipboard", "クリップボードにショートカットファイルまたは有効なパスがありません。"));
                    return false;
                }
                await Refresh();
                return true;
            }
            catch (Exception ex)
            {
                if (!_isClosed) await ShowErrorDialogAsync(LocalizationHelper.GetString("Error", "エラー"),
                    LocalizationHelper.GetString("FailedToPasteShortcut", "ショートカットの貼り付けに失敗しました。") + "\n" + ex.Message);
                return false;
            }
        }

        /// <summary>
        /// スタートメニューにショートカットを作成します
        /// </summary>
        /// <param name="path">ショートカットを作成するパス</param>
        public async Task<bool> PinToStartMenuAsync(string path)
        {
            if (string.IsNullOrEmpty(path)) return false;
            try
            {
                return await RunShortcutWorkAsync(() =>
                {
                    bool folder = Directory.Exists(path);
                    if (!folder && !File.Exists(path)) return false;
                    var parent = StartMenuDirectoryOverride ?? Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.StartMenu), "Programs");
                    Directory.CreateDirectory(parent);
                    string name = folder ? Path.GetFileName(path.TrimEnd('\\', '/')) : Path.GetFileNameWithoutExtension(path);
                    CreateUniqueShortcut(parent, path, name + ".lnk");
                    return true;
                });
            }
            catch (Exception ex)
            {
                if (!_isClosed) await ShowErrorDialogAsync(LocalizationHelper.GetString("Error", "エラー"),
                    LocalizationHelper.GetString("FailedToCreateShortcut", "ショートカットの作成に失敗しました。") + "\n" + ex.Message);
                return false;
            }
        }

        /// <summary>
        /// ターミナルで開きます
        /// </summary>
        public async Task<bool> OpenTerminalAsync()
        {
            var path = CurrentPath;
            try
            {
                return await TerminalLauncher.OpenAsync(path);
            }
            catch (Exception ex)
            {
                // ログ出力は不要
                if (!_isClosed) await ShowErrorDialogAsync(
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
                    var contentDialogHost = MainWindow.GetContentDialogHost(mainWindow);
                    if (contentDialogHost != null)
                    {
                        var contentDialog = new Wpf.Ui.Controls.ContentDialog(contentDialogHost)
                        {
                            Title = MessageBoxPresentation.ResolveTitle(title),
                            Content = message,
                            CloseButtonText = LocalizationHelper.GetString("Close", "閉じる")
                        };

                        await contentDialog.ShowThemedAsync();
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
                await messageBox.ShowCenteredAsync();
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
                var modifiers = System.Windows.Input.Keyboard.Modifiers;
                bool forceCopy = modifiers.HasFlag(System.Windows.Input.ModifierKeys.Control);
                bool forceMove = !forceCopy && modifiers.HasFlag(System.Windows.Input.ModifierKeys.Shift);
                await ExplorerPageViewModel.DropItemsWithIntentCoreAsync(sourcePaths, destinationPath,
                    forceCopy, fileSystemService, undoRedoService, forceMove);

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



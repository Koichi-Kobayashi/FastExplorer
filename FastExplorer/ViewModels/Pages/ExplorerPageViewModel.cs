using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Input;
using CommunityToolkit.Mvvm.Input;
using Cysharp.Text;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;
using Wpf.Ui.Abstractions.Controls;

namespace FastExplorer.ViewModels.Pages
{
    /// <summary>
    /// エクスプローラーページのタブ管理を行うViewModel。
    /// 意図：ExplorerPage の背後でタブ・分割ペイン・アクティブペイン・表示モード等を管理する。各タブは ExplorerViewModel を持ち、フォルダ一覧を担当する。
    /// 必要性：複数タブ・分割ペインを View から切り離し、状態を一箇所で管理してナビゲーション・設定の永続化と連携する。
    /// </summary>
    public partial class ExplorerPageViewModel : ObservableObject, INavigationAware
    {
        #region フィールド

        private readonly FileSystemService _fileSystemService;
        private readonly FavoriteService? _favoriteService;
        private readonly WindowSettingsService? _windowSettingsService;

        // MainWindowViewModelをキャッシュ（パフォーマンス向上）
        private ViewModels.Windows.MainWindowViewModel? _cachedMainWindowViewModel;

        // サービス取得の最適化（キャッシュ）
        private SettingsViewModel? _cachedSettingsViewModel;
        private WindowSettingsService? _cachedWindowSettingsService;

        // 文字列定数（メモリ割り当てを削減）
        // 注: 多言語化対応のため、HomeTitleとReadyStatusはLocalizationHelperを使用

        // Dispatcherをキャッシュ（パフォーマンス向上）
        private System.Windows.Threading.Dispatcher? _cachedDispatcher;

        // 型をキャッシュ（パフォーマンス向上）
        private static readonly Type WindowSettingsServiceType = typeof(WindowSettingsService);
        private static readonly Type SettingsViewModelType = typeof(SettingsViewModel);
        private static readonly Type MainWindowViewModelType = typeof(ViewModels.Windows.MainWindowViewModel);

        // PropertyChangedイベントのプロパティ名を定数化（メモリ割り当てを削減）
        private const string CurrentPathPropertyName = "CurrentPath";
        private static readonly string CurrentPathPropertyNameFull = nameof(ExplorerViewModel.CurrentPath);
        private static readonly string ItemsPropertyName = nameof(ExplorerViewModel.Items);

        // UpdateStatusBarデリゲートをキャッシュ（メモリ割り当てを削減）
        private System.Action? _cachedUpdateStatusBarAction;

        // OnNavigatedToAsyncが初回実行されたかどうかを追跡
        private bool _hasNavigatedTo = false;

        // 起動時の初期化中かどうかを追跡（ActivePaneの自動変更を抑制）
        private bool _isInitializing = false;

        // ActivePaneの定数（パフォーマンス向上）
        private const int ActivePaneLeft = 0;
        private const int ActivePaneRight = 2;
        private const int ActivePaneNone = -1;

        // PropertyChangedイベントハンドラーの管理（メモリリーク防止）
        private readonly System.Collections.Generic.Dictionary<ExplorerTab, PropertyChangedEventHandler> _propertyChangedHandlers = new();

        private bool _isSettingsViewModelSubscribed = false;
        private PropertyChangedEventHandler? _settingsViewModelPropertyChangedHandler;

        // 表示モード用：アクティブタブの ViewModel を監視するためのハンドラー
        private ExplorerViewModel? _activeViewModelForViewMode;
        private PropertyChangedEventHandler? _viewModePropertyChangedHandler;

        #endregion

        #region プロパティ

        /// <summary>
        /// エクスプローラータブのコレクション
        /// </summary>
        [ObservableProperty]
        private ObservableCollection<ExplorerTab> _tabs = new();

        /// <summary>
        /// 左ペインのタブのコレクション
        /// </summary>
        [ObservableProperty]
        private ObservableCollection<ExplorerTab> _leftPaneTabs = new();

        /// <summary>
        /// 右ペインのタブのコレクション
        /// </summary>
        [ObservableProperty]
        private ObservableCollection<ExplorerTab> _rightPaneTabs = new();

        /// <summary>
        /// 現在選択されているタブ
        /// </summary>
        [ObservableProperty]
        private ExplorerTab? _selectedTab;

        /// <summary>
        /// 左ペインで現在選択されているタブ
        /// </summary>
        [ObservableProperty]
        private ExplorerTab? _selectedLeftPaneTab;

        /// <summary>
        /// 右ペインで現在選択されているタブ
        /// </summary>
        [ObservableProperty]
        private ExplorerTab? _selectedRightPaneTab;

        /// <summary>
        /// 分割ペインが有効かどうか
        /// </summary>
        [ObservableProperty]
        private bool _isSplitPaneEnabled;

        [ObservableProperty]
        [NotifyPropertyChangedFor(nameof(IsTopTabDisplayMode))]
        [NotifyPropertyChangedFor(nameof(IsSideTabDisplayMode))]
        private TabDisplayMode _tabDisplayMode;

        public bool IsTopTabDisplayMode => TabDisplayMode == TabDisplayMode.Top;
        public bool IsSideTabDisplayMode => TabDisplayMode == TabDisplayMode.Side;

        internal WindowSettingsService? TabSettingsService => _windowSettingsService ?? _cachedWindowSettingsService;

        [RelayCommand]
        private void ChangeTabDisplayMode(TabDisplayMode mode)
        {
            var service = _windowSettingsService ??
                (_cachedWindowSettingsService ??= App.Services.GetService(WindowSettingsServiceType) as WindowSettingsService);
            service?.SetTabDisplayMode(mode);
        }

        /// <summary>
        /// 現在アクティブなペイン（0=左ペイン、2=右ペイン、-1=未設定）
        /// </summary>
        [ObservableProperty]
        private int _activePane = -1;

        /// <summary>
        /// コマンドバーを表示するかどうか
        /// </summary>
        [ObservableProperty]
        private bool _isCommandBarVisible = false;

        /// <summary>
        /// DataGridの行選択を1列目のみに制限するかどうか。
        /// </summary>
        [ObservableProperty]
        private bool _isRowSelectionFirstColumnOnly = true;

        /// <summary>
        /// 表示モード（アクティブタブの ViewModel の ViewMode を転送）。
        /// ビュー表示モードメニュー用。
        /// </summary>
        public Models.ViewMode ViewMode
        {
            get => GetActiveViewModel()?.ViewMode ?? Models.ViewMode.Details;
        }

        /// <summary>
        /// 表示モード切り替えコマンド（アクティブタブの ViewModel に転送）。
        /// </summary>
#pragma warning disable CS8634 // この型を、ジェネリック型またはメソッド内で型パラメーターとして使用することはできません。型引数の Null 許容性が 'class' 制約と一致しません。
        public ICommand ChangeViewModeCommand => _changeViewModeCommand ??= new RelayCommand<object?>(OnChangeViewMode);
        private RelayCommand<object?>? _changeViewModeCommand;
#pragma warning restore CS8634 // この型を、ジェネリック型またはメソッド内で型パラメーターとして使用することはできません。型引数の Null 許容性が 'class' 制約と一致しません。

        private void OnChangeViewMode(object? parameter)
        {
            GetActiveViewModel()?.ChangeViewModeCommand.Execute(parameter);
        }

        /// <summary>
        /// アクティブなタブの ViewModel を取得します。
        /// 意図：ViewMode・ChangeViewModeCommand 等で「現在フォーカスされているペインの ExplorerViewModel」を参照するため。
        /// 必要性：分割ペイン時は ActivePane に応じて左/右タブを返し、単一ペイン時は SelectedTab の ViewModel を返す。
        /// </summary>
        private ExplorerViewModel? GetActiveViewModel()
        {
            if (IsSplitPaneEnabled)
            {
                return ActivePane == ActivePaneRight ? SelectedRightPaneTab?.ViewModel : SelectedLeftPaneTab?.ViewModel;
            }
            return SelectedTab?.ViewModel;
        }

        /// <summary>
        /// ViewMode 転送用の購読を更新し、ViewMode の変更を通知します。
        /// 意図：アクティブタブが変わったときに、そのタブの ViewMode を ViewMode プロパティに転送し、メニューのチェック状態を合わせる。
        /// 必要性：以前のタブの PropertyChanged 購読を解除し、新しいタブの購読に切り替えないと、古いタブの ViewMode が残ったりメモリリークする。
        /// </summary>
        private void UpdateViewModeSubscriptionAndNotify()
        {
            var active = GetActiveViewModel();
            if (active == _activeViewModelForViewMode)
                return;

            if (_activeViewModelForViewMode != null && _viewModePropertyChangedHandler != null)
            {
                _activeViewModelForViewMode.PropertyChanged -= _viewModePropertyChangedHandler;
                _activeViewModelForViewMode = null;
            }

            _activeViewModelForViewMode = active;
            if (active != null)
            {
                _viewModePropertyChangedHandler ??= (_, e) =>
                {
                    if (e.PropertyName == nameof(ExplorerViewModel.ViewMode))
                        OnPropertyChanged(nameof(ViewMode));
                };
                active.PropertyChanged += _viewModePropertyChangedHandler;
            }

            OnPropertyChanged(nameof(ViewMode));
        }

        #endregion

        #region プロパティ変更ハンドラー

        /// <summary>
        /// ActivePaneが変更されたときに呼び出されます
        /// </summary>
        partial void OnActivePaneChanged(int value)
        {
            // ActivePaneが変更されたとき、ステータスバーを更新
            if (IsSplitPaneEnabled)
            {
                UpdateStatusBar();
            }
            UpdateViewModeSubscriptionAndNotify();
        }

        /// <summary>
        /// IsSplitPaneEnabledが変更されたときに呼び出されます
        /// </summary>
        partial void OnIsSplitPaneEnabledChanged(bool value)
        {
            UpdateTabActivity();
        }

        #endregion

        #region コンストラクタ

        /// <summary>
        /// <see cref="ExplorerPageViewModel"/>クラスの新しいインスタンスを初期化します。
        /// 意図：FileSystemService・FavoriteService・WindowSettingsService を受け取り、日付形式変更イベントを購読する。
        /// 必要性：各タブの ExplorerViewModel がこれらのサービスを参照するため、ここで受け取り子タブに渡す。
        /// </summary>
        /// <param name="fileSystemService">ファイルシステムサービス</param>
        /// <param name="favoriteService">お気に入りサービス</param>
        /// <param name="windowSettingsService">ウィンドウ設定サービス</param>
        public ExplorerPageViewModel(FileSystemService fileSystemService, FavoriteService? favoriteService = null, WindowSettingsService? windowSettingsService = null)
        {
            _fileSystemService = fileSystemService;
            _favoriteService = favoriteService;
            _windowSettingsService = windowSettingsService;
            TrackTabGroupMemberships();
            TrackTabActivity();
            if (windowSettingsService != null)
            {
                windowSettingsService.DisplayDensityChanged += (_, _) =>
                {
                    foreach (var tab in Tabs.Concat(LeftPaneTabs).Concat(RightPaneTabs).Distinct())
                        tab.ViewModel.ApplyDisplayDensity(windowSettingsService.GetSettings().DisplayDensity);
                };
                TabDisplayMode = windowSettingsService.GetSettings().TabDisplayMode;
                windowSettingsService.TabDisplayModeChanged += (_, _) =>
                    TabDisplayMode = windowSettingsService.GetSettings().TabDisplayMode;
            }
            
            // 日付形式の変更を監視
            DateFormatHelper.DateFormatChanged += OnDateFormatChanged;
        }

        /// <summary>
        /// 日付形式が変更されたときに呼び出されます。
        /// 意図：DateFormatHelper.DateFormatChanged で「日付表示形式の変更」が通知されたら、全タブの Items の FormattedDate を更新する。
        /// 必要性：FormattedDate は計算プロパティのため、Items を再設定して ListView の更新をトリガーする。UI スレッドで Background 優先度で実行する。
        /// </summary>
        private void OnDateFormatChanged()
        {
            // UIスレッドで実行
            var dispatcher = _cachedDispatcher ??= System.Windows.Application.Current?.Dispatcher;
            if (dispatcher == null)
                return;

            dispatcher.BeginInvoke(new System.Action(() =>
            {
                // すべてのタブのItemsコレクションを更新
                // 選択状態を保持したまま、日付表示の変更をバインディングへ通知する。
                RefreshTabsItems(Tabs);
                RefreshTabsItems(LeftPaneTabs);
                RefreshTabsItems(RightPaneTabs);
            }), System.Windows.Threading.DispatcherPriority.Background);
        }

        /// <summary>
        /// 指定されたタブの項目を保持し、日付表示の更新を通知します。
        /// </summary>
        /// <param name="tabs">更新するタブのコレクション</param>
        private static void RefreshTabsItems(ObservableCollection<ExplorerTab> tabs)
        {
            foreach (var tab in tabs)
            {
                if (tab.ViewModel?.Items is { Count: > 0 } items)
                {
                    foreach (var item in items) item.RefreshDateDisplay();
                }
            }
        }

        #endregion

        #region 分割ペイン管理

        /// <summary>
        /// 分割ペインを切り替えます。
        /// 意図：メニューやコマンドから「分割ペイン」のオン/オフを切り替える。オン時は左右ペインにタブを振り分け、オフ時は単一タブに統合する。
        /// 必要性：WindowSettingsService に設定を保存し、次回起動時に復元する。分割→単一への切り替え時は左ペインのタブを残す。
        /// </summary>
        [RelayCommand]
        private void ToggleSplitPane()
        {
            // WindowSettingsServiceをキャッシュ（パフォーマンス向上）
            var windowSettingsService = _windowSettingsService ??
                (_cachedWindowSettingsService ??= App.Services.GetService(WindowSettingsServiceType) as WindowSettingsService);

            if (windowSettingsService == null)
                return;

            var settings = windowSettingsService.GetSettings();
            IsSplitPaneEnabled = !IsSplitPaneEnabled;
            settings.IsSplitPaneEnabled = IsSplitPaneEnabled;
            windowSettingsService.SaveSettings(settings);

            // SettingsViewModelを更新（キャッシュを使用）
            if (_cachedSettingsViewModel == null)
            {
                _cachedSettingsViewModel = App.Services.GetService(SettingsViewModelType) as SettingsViewModel;
            }
            if (_cachedSettingsViewModel != null && _cachedSettingsViewModel.IsSplitPaneEnabled != IsSplitPaneEnabled)
            {
                _cachedSettingsViewModel.IsSplitPaneEnabled = IsSplitPaneEnabled;
            }

            // 分割ペインを切り替えた場合、現在のタブを適切なペインに移動
            if (IsSplitPaneEnabled)
            {
                // 通常モードから分割モードへ
                if (Tabs.Count > 0)
                {
                    // パフォーマンス最適化：タブを一時リストに収集してから一括で移動
                    var selectedTab = SelectedTab;
                    var tabsToMove = new System.Collections.Generic.List<ExplorerTab>(Tabs);
                    Tabs.Clear();
                    
                    // 一括追加（各Addで通知が発行されるが、Clear()後なのでUIの再構築は1回）
                    foreach (var tab in tabsToMove)
                    {
                        LeftPaneTabs.Add(tab);
                    }
                    
                    // 選択されていたタブを左ペインの選択タブに設定
                    if (selectedTab != null)
                    {
                        SelectedLeftPaneTab = selectedTab;
                    }
                    else if (LeftPaneTabs.Count > 0)
                    {
                        // 選択タブがなかった場合は、最初のタブを選択
                        SelectedLeftPaneTab = LeftPaneTabs[0];
                    }
                    SelectedTab = null;
                }
                else
                {
                    // タブが存在しない場合は、新しいタブを作成
                    if (LeftPaneTabs.Count == 0)
                    {
                        CreateNewLeftPaneTab();
                    }
                    else if (SelectedLeftPaneTab == null)
                    {
                        // タブは存在するが選択されていない場合は、最初のタブを選択
                        SelectedLeftPaneTab = LeftPaneTabs[0];
                    }
                }
                // 右ペインに新しいタブを作成（存在しない場合）
                if (RightPaneTabs.Count == 0)
                {
                    CreateNewRightPaneTab();
                }
                else if (SelectedRightPaneTab == null)
                {
                    // タブは存在するが選択されていない場合は、最初のタブを選択
                    SelectedRightPaneTab = RightPaneTabs[0];
                }

                // 分割ペインモードが有効になったとき、ActivePaneを初期化
                // 最初は左ペインをデフォルトにする
                if (SelectedLeftPaneTab != null)
                {
                    ActivePane = ActivePaneLeft; // 左ペインをデフォルト
                }
                else if (SelectedRightPaneTab != null)
                {
                    ActivePane = ActivePaneRight; // 左ペインが存在しない場合のみ右ペインをデフォルト
                }
            }
            else
            {
                // 分割モードから通常モードへ
                // 左ペインのタブを通常のタブに移動
                var selectedLeftTab = SelectedLeftPaneTab;

                // 選択タブを先にnullに設定してからClear()を呼び出す（バインディングエラーを防ぐため）
                SelectedLeftPaneTab = null;

                // パフォーマンス最適化：タブを一時リストに収集してから一括で移動
                var tabsToMove = new System.Collections.Generic.List<ExplorerTab>(LeftPaneTabs);
                LeftPaneTabs.Clear();
                
                // 一括追加
                foreach (var tab in tabsToMove)
                {
                    Tabs.Add(tab);
                }

                // 右ペインは非表示のまま保持し、Splitへ戻ったときに同じタブを再利用する。

                // 選択タブを設定
                if (selectedLeftTab != null)
                {
                    SelectedTab = selectedLeftTab;
                }
                else
                {
                    if (Tabs.Count > 0)
                    {
                        // 選択タブがなかった場合は、最初のタブを選択
                        SelectedTab = Tabs[0];
                    }
                    else
                    {
                        // タブが存在しない場合は、新しいタブを作成
                        CreateNewTab();
                    }
                }
            }
        }

        #endregion

        #region ナビゲーション

        /// <summary>
        /// ページにナビゲートされたときに呼び出されます
        /// </summary>
        /// <returns>完了を表すタスク</returns>
        public async Task OnNavigatedToAsync()
        {
            // コマンドライン引数を一度だけ取得（パフォーマンス向上）
            var startupPath = App.GetStartupPath();
            var isSingleTabMode = App.IsSingleTabMode();

            // 初回実行時のみ初期化処理を実行
            if (!_hasNavigatedTo)
            {
                _hasNavigatedTo = true;

                SubscribeToSettingsViewModel();

                // UIスレッドに処理を戻して、ウィンドウが表示されるようにする
                await Task.Yield();

                // 設定を読み込む（設定の読み込みだけを非同期化）
                var settings = await Task.Run(() =>
                {
                    try
                    {
                        var windowSettingsService = _windowSettingsService ??
                            (_cachedWindowSettingsService ??= App.Services.GetService(WindowSettingsServiceType) as WindowSettingsService);
                        return windowSettingsService?.GetSettings();
                    }
                    catch
                    {
                        return null;
                    }
                });

                if (settings != null)
                {
                    // 1列目選択モードは常にオン（固定）
                    IsRowSelectionFirstColumnOnly = true;
                    IsCommandBarVisible = settings.IsCommandBarVisible;
                }

                // 単一タブモードの場合は、分割ペインを無効にする
                if (isSingleTabMode)
                {
                    IsSplitPaneEnabled = false;
                }
                else
                {
                    if (settings != null && IsSplitPaneEnabled != settings.IsSplitPaneEnabled)
                    {
                        IsSplitPaneEnabled = settings.IsSplitPaneEnabled;
                    }
                }

                // UIスレッドに処理を戻す
                await Task.Yield();

                if (IsSplitPaneEnabled)
                {
                    // 起動時の初期化中フラグを設定（ActivePaneの自動変更を抑制）
                    // RestoreTabsAsync()の前に設定することで、タブ復元時のActivePane変更を抑制
                    _isInitializing = true;

                    if (LeftPaneTabs.Count == 0 && RightPaneTabs.Count == 0)
                    {
                        // 保存されたタブ情報を復元（設定の読み込みだけを非同期化、タブの追加はUIスレッドで実行）
                        await RestoreTabsAsync();

                        // UIスレッドに処理を戻す
                        await Task.Yield();

                        // タブが復元されなかった場合は新しいタブを作成
                        // Countプロパティを再取得（RestoreTabs後）
                        if (LeftPaneTabs.Count == 0)
                        {
                            CreateNewLeftPaneTab();
                        }
                        if (RightPaneTabs.Count == 0)
                        {
                            CreateNewRightPaneTab();
                        }
                    }

                    // UIスレッドに処理を戻して、タブが表示されるようにする
                    await Task.Yield();

                    // 選択タブが設定されていない場合は、最初のタブを選択
                    InitializeSelectedTabsForSplitPane();

                    // 起動時に分割ペインモードが有効な場合、ActivePaneを左ペインに設定
                    SetDefaultActivePane();

                    // 初期化完了後、フラグを解除
                    _isInitializing = false;

                    // コマンドライン引数で指定されたパスがある場合は、左ペインのタブに移動（非同期）
                    await NavigateToStartupPathIfExistsAsync(startupPath, SelectedLeftPaneTab);
                }
                else
                {
                    // 単一タブモードの場合は、既存のタブを削除して新しいタブを作成
                    if (isSingleTabMode)
                    {
                        await InitializeSingleTabModeAsync(startupPath);
                    }
                    else
                    {
                        // 通常モードの場合
                        await InitializeNormalModeAsync(startupPath);
                    }
                }
            }
        }

        private void SubscribeToSettingsViewModel()
        {
            if (_isSettingsViewModelSubscribed)
            {
                return;
            }

            if (_cachedSettingsViewModel == null)
            {
                _cachedSettingsViewModel = App.Services.GetService(SettingsViewModelType) as SettingsViewModel;
            }

            if (_cachedSettingsViewModel == null)
            {
                return;
            }

            _settingsViewModelPropertyChangedHandler = (s, e) =>
            {
                if (e.PropertyName == nameof(SettingsViewModel.IsRowSelectionFirstColumnOnly))
                {
                    var value = _cachedSettingsViewModel.IsRowSelectionFirstColumnOnly;
                    if (IsRowSelectionFirstColumnOnly != value)
                    {
                        IsRowSelectionFirstColumnOnly = value;
                    }
                }
            };

            _cachedSettingsViewModel.PropertyChanged += _settingsViewModelPropertyChangedHandler;
            _isSettingsViewModelSubscribed = true;
        }

        /// <summary>
        /// 分割ペインモードの選択タブを初期化します
        /// </summary>
        private void InitializeSelectedTabsForSplitPane()
        {
            if (SelectedLeftPaneTab == null && LeftPaneTabs.Count > 0)
            {
                SelectedLeftPaneTab = LeftPaneTabs[0];
            }
            if (SelectedRightPaneTab == null && RightPaneTabs.Count > 0)
            {
                SelectedRightPaneTab = RightPaneTabs[0];
            }
        }

        /// <summary>
        /// デフォルトのアクティブペインを設定します
        /// </summary>
        private void SetDefaultActivePane()
        {
            if (SelectedLeftPaneTab != null)
            {
                ActivePane = ActivePaneLeft;
            }
            else if (SelectedRightPaneTab != null)
            {
                ActivePane = ActivePaneRight;
            }
        }

        /// <summary>
        /// 起動時のパスが存在する場合、タブを移動します
        /// </summary>
        /// <param name="startupPath">起動時に開くパス</param>
        /// <param name="tab">移動先のタブ</param>
        private static async Task NavigateToStartupPathIfExistsAsync(string? startupPath, ExplorerTab? tab)
        {
            if (!string.IsNullOrEmpty(startupPath) && tab != null)
            {
                // パス検証を非同期で実行（ネットワークドライブなどの場合にUIをブロックしないようにする）
                var pathExists = await Task.Run(() => System.IO.Directory.Exists(startupPath));
                if (pathExists)
                {
                    // 非同期でナビゲート（UIスレッドをブロックしない）
                    if (tab.ViewModel.NavigateToPathCommand is IAsyncRelayCommand<string?> asyncCommand)
                    {
                        await asyncCommand.ExecuteAsync(startupPath);
                    }
                    else
                    {
                        tab.ViewModel.NavigateToPathCommand.Execute(startupPath);
                    }
                }
            }
        }

        /// <summary>
        /// 単一タブモードを初期化します
        /// </summary>
        /// <param name="startupPath">起動時に開くパス</param>
        private async Task InitializeSingleTabModeAsync(string? startupPath)
        {
            // 既存のタブをすべて削除
            Tabs.Clear();
            SelectedTab = null;

            // コマンドライン引数で指定されたパスがある場合は、そのパスでタブを作成
            if (!string.IsNullOrEmpty(startupPath))
            {
                // パス検証を非同期で実行（ネットワークドライブなどの場合にUIをブロックしないようにする）
                var pathExists = await Task.Run(() => System.IO.Directory.Exists(startupPath));
                if (pathExists)
                {
                    // 初期ナビゲーションをスキップしてタブを作成（UIをブロックしない）
                    var tab = CreateTabInternal(startupPath, skipInitialNavigation: true);
                    Tabs.Add(tab);
                    SelectedTab = tab;
                    
                    // UIスレッドに処理を戻して、タブが表示されるようにする
                    await Task.Yield();
                    
                    // 非同期でナビゲート（UIスレッドをブロックしない）
                    if (tab.ViewModel.NavigateToPathCommand is IAsyncRelayCommand<string?> asyncCommand)
                    {
                        await asyncCommand.ExecuteAsync(startupPath);
                    }
                    else
                    {
                        tab.ViewModel.NavigateToPathCommand.Execute(startupPath);
                    }
                    UpdateTabTitle(tab);
                }
                else
                {
                    // パスが存在しない場合は、新しいタブを作成してホームに移動
                    CreateNewTab();
                    SelectedTab?.ViewModel.NavigateToHome();
                }
            }
            else
            {
                // パスが指定されていない場合は、新しいタブを作成（ホームに移動）
                CreateNewTab();
            }
        }

        /// <summary>
        /// 通常モードを初期化します
        /// </summary>
        /// <param name="startupPath">起動時に開くパス</param>
        private async Task InitializeNormalModeAsync(string? startupPath)
        {
            if (Tabs.Count == 0)
            {
                // 保存されたタブ情報を復元（設定の読み込みだけを非同期化、タブの追加はUIスレッドで実行）
                await RestoreTabsAsync();

                // UIスレッドに処理を戻す
                await Task.Yield();

                // タブが復元されなかった場合は新しいタブを作成
                if (Tabs.Count == 0)
                {
                    CreateNewTab();
                }
            }

            // UIスレッドに処理を戻して、タブが表示されるようにする
            await Task.Yield();

            // コマンドライン引数で指定されたパスがある場合は、選択されているタブに移動（非同期）
            await NavigateToStartupPathIfExistsAsync(startupPath, SelectedTab);
        }

        /// <summary>
        /// ページから離れるときに呼び出されます
        /// </summary>
        /// <returns>完了を表すタスク</returns>
        public Task OnNavigatedFromAsync() => Task.CompletedTask;

        #endregion

        #region タブ管理

        /// <summary>
        /// 新しいタブを作成します
        /// </summary>
        [RelayCommand]
        private void CreateNewTab(ExplorerTab? source = null)
        {
            var tab = InsertTabCopy(Tabs, source ?? SelectedTab);
            SelectedTab = tab;
            UpdateTabTitle(tab);
        }

        /// <summary>
        /// 左ペインに新しいタブを作成します
        /// </summary>
        [RelayCommand]
        private void CreateNewLeftPaneTab(ExplorerTab? source = null)
        {
            var tab = InsertTabCopy(LeftPaneTabs, source ?? SelectedLeftPaneTab ?? SelectedRightPaneTab);
            SelectedLeftPaneTab = tab;
            UpdateTabTitle(tab);
        }

        /// <summary>
        /// 右ペインに新しいタブを作成します
        /// </summary>
        [RelayCommand]
        private void CreateNewRightPaneTab(ExplorerTab? source = null)
        {
            var tab = InsertTabCopy(RightPaneTabs, source ?? SelectedRightPaneTab ?? SelectedLeftPaneTab);
            SelectedRightPaneTab = tab;
            UpdateTabTitle(tab);
        }

        // The tab metadata is available even before its content has finished loading.
        // Plus and Duplicate share the same source-path resolution and creation behavior.
        private ExplorerTab CreateTabFrom(ExplorerTab? source)
        {
            var path = !string.IsNullOrEmpty(source?.CurrentPath) ? source.CurrentPath : source?.ViewModel?.CurrentPath;
            if (string.IsNullOrEmpty(path)) return CreateTabInternal();
            var tab = CreateTabInternal(skipInitialNavigation: true);
            // Set the destination before selecting the tab. Starting asynchronous navigation
            // first leaves an empty path that selection treats as Home and can overwrite.
            tab.CurrentPath = path ?? string.Empty;
            tab.ViewModel.CurrentPath = tab.CurrentPath;
            if (!string.IsNullOrEmpty(path)) tab.ViewModel.IsHomePage = false;
            tab.Title = GetTabTitleFromPath(path);
            // Selection loads the content through the existing deferred-loading path.
            return tab;
        }

        private ExplorerTab InsertTabCopy(ObservableCollection<ExplorerTab> tabs, ExplorerTab? source)
        {
            var tab = CreateTabFrom(source);
            int index = source == null ? -1 : tabs.IndexOf(source);
            if (index < 0)
            {
                tabs.Add(tab);
                return tab;
            }
            var groups = tabs == RightPaneTabs ? RightPaneTabGroups : TabGroups;
            var group = groups.FirstOrDefault(g => g.Id == source!.GroupId);
            if (group != null)
            {
                tab.GroupId = group.Id;
                group.IsExpanded = true;
            }
            int insertAt = source!.IsLocked
                ? tabs.Where(t => t.GroupId == tab.GroupId && t.IsLocked).Select(t => tabs.IndexOf(t) + 1).DefaultIfEmpty(index + 1).Max()
                : index + 1;
            // Copies stay unlocked; a locked source inserts at the start of its normal region.
            tabs.Insert(insertAt, tab);
            return tab;
        }

        /// <summary>
        /// 指定されたペインにホームタブを作成します
        /// </summary>
        /// <param name="isLeftPane">左ペインかどうか（falseの場合は右ペイン）</param>
        public void CreateHomeTabForPane(bool isLeftPane)
        {
            var homeTab = CreateTabInternal(null);
            if (isLeftPane)
            {
                LeftPaneTabs.Add(homeTab);
                SelectedLeftPaneTab = homeTab;
            }
            else
            {
                RightPaneTabs.Add(homeTab);
                SelectedRightPaneTab = homeTab;
            }
            UpdateTabTitle(homeTab);
            homeTab.ViewModel.NavigateToHome();
        }

        /// <summary>
        /// タブを作成する内部メソッド
        /// </summary>
        /// <param name="pathToOpen">開くパス。nullまたは空の場合はホームディレクトリを開く</param>
        /// <param name="skipInitialNavigation">初期ナビゲーションをスキップするかどうか（起動時など）</param>
        internal ExplorerTab CreateTabInternal(string? pathToOpen = null, bool skipInitialNavigation = false)
        {
            var viewModel = new ExplorerViewModel(_fileSystemService, _favoriteService, _windowSettingsService);
            
            var tab = new ExplorerTab
            {
                Title = LocalizationHelper.GetString("Home", "ホーム"),
                CurrentPath = string.Empty,
                ViewModel = viewModel
            };

            // イベントハンドラーをアタッチ
            AttachPropertyChangedHandler(tab, viewModel);

            // タブを追加する前に初期化を完了させる
            // これにより、タブが追加された直後にフォルダーをダブルクリックしても問題が発生しない
            // ただし、起動時などは初期ナビゲーションをスキップして、後で非同期で実行する
            if (!skipInitialNavigation)
            {
                NavigateTabToPath(tab, pathToOpen);
            }

            return tab;
        }

        /// <summary>
        /// ViewModelにPropertyChangedイベントハンドラーをアタッチします
        /// </summary>
        /// <param name="tab">イベントハンドラーをアタッチするタブ</param>
        /// <param name="viewModel">イベントハンドラーをアタッチするViewModel</param>
        private void AttachPropertyChangedHandler(ExplorerTab tab, ExplorerViewModel viewModel)
        {
            viewModel.NavigationRedirect = (path, preserveHistory) => RedirectLockedNavigation(tab, path, preserveHistory);
            // UpdateStatusBarデリゲートをキャッシュ（メモリ割り当てを削減）
            _cachedUpdateStatusBarAction ??= UpdateStatusBar;

            // Dispatcherを事前にキャッシュ（イベントハンドラー内での取得を削減）
            var dispatcher = _cachedDispatcher ??= System.Windows.Application.Current?.Dispatcher;

            PropertyChangedEventHandler handler = (s, e) =>
            {
                var propertyName = e.PropertyName;
                // 文字列比較を最適化（定数を使用、早期リターン）
                if (propertyName == CurrentPathPropertyName || propertyName == CurrentPathPropertyNameFull)
                {
                    tab.CurrentPath = viewModel.CurrentPath;
                    // Keep the header and path consistent before input/focus can select this tab.
                    UpdateTabTitle(tab);
                    // UpdateStatusBarは遅延実行して頻繁な呼び出しを削減
                    dispatcher?.BeginInvoke(
                        System.Windows.Threading.DispatcherPriority.Background,
                        _cachedUpdateStatusBarAction);
                }
                else if (propertyName == ItemsPropertyName)
                {
                    // UpdateStatusBarは遅延実行して頻繁な呼び出しを削減
                    dispatcher?.BeginInvoke(
                        System.Windows.Threading.DispatcherPriority.Background,
                        _cachedUpdateStatusBarAction);
                }
            };
            viewModel.PropertyChanged += handler;
            // ハンドラーを保存して、後で解除できるようにする（メモリリーク防止）
            _propertyChangedHandlers[tab] = handler;
        }

        /// <summary>
        /// タブを指定されたパスに移動します
        /// </summary>
        /// <param name="tab">移動するタブ</param>
        /// <param name="pathToOpen">移動先のパス。nullまたは空の場合はホームに移動</param>
        private void NavigateTabToPath(ExplorerTab tab, string? pathToOpen)
        {
            if (!string.IsNullOrEmpty(pathToOpen))
            {
                // 起動時の高速化のため、Directory.Exists()の呼び出しを削減
                // パスが指定されている場合は、直接移動を試みる（存在チェックはViewModel内で行われる）
                tab.ViewModel.NavigateToPathCommand.Execute(pathToOpen);
            }
            else
            {
                // パスが指定されていない場合はホームに移動
                tab.ViewModel.NavigateToHome();
            }
        }

        #endregion

        #region タブ操作

        private ObservableCollection<ExplorerTab>? FindTabCollection(ExplorerTab tab) =>
            Tabs.Contains(tab) ? Tabs : LeftPaneTabs.Contains(tab) ? LeftPaneTabs :
            RightPaneTabs.Contains(tab) ? RightPaneTabs : null;

        public event Action<ExplorerTab>? TabLockChanged;

        [RelayCommand]
        private void LockTab(ExplorerTab? tab) => SetTabLocked(tab, true);

        [RelayCommand]
        private void UnlockTab(ExplorerTab? tab) => SetTabLocked(tab, false);

        [RelayCommand]
        private void ToggleTabLock(ExplorerTab? tab)
        {
            if (tab == null) return;
            if (tab.IsLocked) UnlockTabCommand.Execute(tab);
            else LockTabCommand.Execute(tab);
        }

        private void SetTabLocked(ExplorerTab? tab, bool locked)
        {
            if (tab == null || tab.IsLocked == locked || FindTabCollection(tab) is not { } tabs) return;
            var selected = SelectedTab;
            var left = SelectedLeftPaneTab;
            var right = SelectedRightPaneTab;
            var wasInitializing = _isInitializing;
            _isInitializing = true;
            try
            {
                tab.IsLocked = locked;
                TabOrderRules.NormalizeLocks(tabs, tab);
                // Moveによるコントロール側の一時的な選択変更を元に戻す。
                SelectedTab = selected;
                SelectedLeftPaneTab = left;
                SelectedRightPaneTab = right;
            }
            finally { _isInitializing = wasInitializing; }
            Application.Current?.Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.ContextIdle,
                new Action(() => TabLockChanged?.Invoke(tab)));
        }

        [RelayCommand]
        private void CloseSelectedTab() => CloseTab(IsSplitPaneEnabled
            ? ActivePane == ActivePaneRight ? SelectedRightPaneTab : SelectedLeftPaneTab
            : SelectedTab);

        /// <summary>保存順が各領域内の順序になる。パスとロック状態を同じインデックスで保存する。</summary>
        public void SaveTabSession(WindowSettings settings)
        {
            settings.SelectedTabIndex = Math.Max(0, Tabs.IndexOf(SelectedTab!));
            settings.SelectedLeftPaneTabIndex = Math.Max(0, LeftPaneTabs.IndexOf(SelectedLeftPaneTab!));
            if (IsSplitPaneEnabled)
            {
                settings.LeftPaneTabPaths = LeftPaneTabs.Select(t => t.CurrentPath ?? string.Empty).ToList();
                settings.LeftPaneTabLocks = LeftPaneTabs.Select(t => t.IsLocked).ToList();
                settings.LeftPaneTabGroupIds = LeftPaneTabs.Select(t => t.GroupId).ToList();
                settings.LeftPaneTabGroups = TabGroups.Select(TabGroupSession.Capture).ToList();
            }
            else
            {
                settings.TabPaths = Tabs.Select(t => t.CurrentPath ?? string.Empty).ToList();
                settings.TabLocks = Tabs.Select(t => t.IsLocked).ToList();
                settings.TabGroupIds = Tabs.Select(t => t.GroupId).ToList();
                settings.TabGroups = TabGroups.Select(TabGroupSession.Capture).ToList();
            }
            if (RightPaneTabs.Count > 0 || IsSplitPaneEnabled)
            {
                settings.SelectedRightPaneTabIndex = Math.Max(0, RightPaneTabs.IndexOf(SelectedRightPaneTab!));
                settings.RightPaneTabPaths = RightPaneTabs.Select(t => t.CurrentPath ?? string.Empty).ToList();
                settings.RightPaneTabLocks = RightPaneTabs.Select(t => t.IsLocked).ToList();
                settings.RightPaneTabGroupIds = RightPaneTabs.Select(t => t.GroupId).ToList();
                settings.RightPaneTabGroups = RightPaneTabGroups.Select(TabGroupSession.Capture).ToList();
            }
        }

        /// <summary>
        /// 指定されたタブを閉じます
        /// </summary>
        /// <param name="tab">閉じるタブ。nullの場合、またはタブが1つしかない場合は何もしません</param>
        [RelayCommand]
        private void CloseTab(ExplorerTab? tab)
        {
            if (tab == null || !tab.CanClose)
                return;

            if (IsSplitPaneEnabled)
            {
                // 左ペインのタブかチェック（IndexOfで存在確認とインデックス取得を同時に行う）
                var leftPaneTabs = LeftPaneTabs;
                var leftIndex = leftPaneTabs.IndexOf(tab);
                if (leftIndex >= 0)
                {
                    if (leftPaneTabs.Count <= 1)
                        return;

                    RemoveTabAndUpdateSelection(leftPaneTabs, leftIndex, tab,
                        () => SelectedLeftPaneTab, t => SelectedLeftPaneTab = t);
                    return;
                }

                // 右ペインのタブかチェック
                var rightPaneTabs = RightPaneTabs;
                var rightIndex = rightPaneTabs.IndexOf(tab);
                if (rightIndex >= 0)
                {
                    if (rightPaneTabs.Count <= 1)
                        return;

                    RemoveTabAndUpdateSelection(rightPaneTabs, rightIndex, tab,
                        () => SelectedRightPaneTab, t => SelectedRightPaneTab = t);
                }
            }
            else
            {
                var tabs = Tabs;
                if (tabs.Count <= 1)
                    return;

                var index = tabs.IndexOf(tab);
                if (index < 0)
                    return;

                RemoveTabAndUpdateSelection(tabs, index, tab,
                    () => SelectedTab, t => SelectedTab = t);
            }
        }

        /// <summary>
        /// タブ削除後に選択タブを更新します
        /// </summary>
        /// <param name="tabs">タブのコレクション</param>
        /// <param name="removedIndex">削除されたタブのインデックス</param>
        /// <param name="removedTab">削除されたタブ</param>
        /// <param name="getSelectedTab">現在選択されているタブを取得する関数</param>
        /// <param name="setSelectedTab">選択タブを設定するアクション</param>
        private void RemoveTabAndUpdateSelection(
            ObservableCollection<ExplorerTab> tabs,
            int removedIndex,
            ExplorerTab removedTab,
            Func<ExplorerTab?> getSelectedTab,
            Action<ExplorerTab?> setSelectedTab)
        {
            // Removal can change the bound selection synchronously. Remember the original
            // selection before the TabView chooses an adjacent item from another group.
            var selected = getSelectedTab();
            var closedTab = CaptureClosedTab(tabs, removedTab, removedIndex);
            CleanupTab(removedTab);
            tabs.RemoveAt(removedIndex);
            RecordClosedTab(closedTab);
            if (selected == removedTab)
            {
                var next = string.IsNullOrEmpty(removedTab.GroupId) ? null
                    : tabs.Skip(removedIndex).FirstOrDefault(t => t.GroupId == removedTab.GroupId)
                        ?? tabs.Take(removedIndex).LastOrDefault(t => t.GroupId == removedTab.GroupId);
                setSelectedTab(next ?? tabs.ElementAtOrDefault(removedIndex) ?? tabs.LastOrDefault());
            }
            else if (selected != null && tabs.Contains(selected)) setSelectedTab(selected);
        }

        /// <summary>
        /// タブの並び順を変更します
        /// </summary>
        /// <param name="draggedTab">ドラッグされたタブ</param>
        /// <param name="targetTab">ドロップ先のタブ</param>
        /// <param name="tabs">タブのコレクション</param>
        public void ReorderTab(ExplorerTab draggedTab, ExplorerTab targetTab, ObservableCollection<ExplorerTab> tabs)
        {
            if (draggedTab == null || targetTab == null || tabs == null)
                return;

            var draggedIndex = tabs.IndexOf(draggedTab);
            var targetIndex = tabs.IndexOf(targetTab);

            if (draggedIndex == -1 || targetIndex == -1 || draggedIndex == targetIndex)
                return;

            // タブを移動（Moveメソッドを使用してUI更新を1回に削減）
            // ObservableCollection.Moveは、RemoveAtとInsertを1回の操作として実行し、
            // CollectionChangedイベントを1回だけ発火するため、パフォーマンスが向上
            // 特にタブが多数ある場合に効果的
            TabOrderRules.Move(tabs, draggedTab, targetIndex);
        }

        #endregion

        #region タブタイトル管理

        /// <summary>
        /// タブのタイトルを現在のパスに基づいて更新します（必要な場合のみ）
        /// </summary>
        /// <param name="tab">タイトルを更新するタブ</param>
        private void UpdateTabTitleIfNeeded(ExplorerTab tab)
        {
            // nullチェックを最適化
            var viewModel = tab.ViewModel;
            if (viewModel == null)
                return;
                
            var expectedTitle = GetTabTitleFromPath(viewModel.CurrentPath);
            // 文字列比較を最適化（参照等価性チェックを先に実行）
            if (!ReferenceEquals(tab.Title, expectedTitle) && tab.Title != expectedTitle)
            {
                tab.Title = expectedTitle;
            }
        }

        /// <summary>
        /// タブのタイトルを現在のパスに基づいて更新します
        /// </summary>
        /// <param name="tab">タイトルを更新するタブ</param>
        internal void UpdateTabTitle(ExplorerTab tab)
        {
            tab.Title = GetTabTitleFromPath(tab.ViewModel.CurrentPath);
        }

        #endregion

        #region お気に入り操作

        /// <summary>
        /// 現在のパスをお気に入りに追加します
        /// </summary>
        /// <param name="parameter">お気に入りに追加するタブ（ExplorerTab）またはnull。nullの場合は、現在選択されているタブまたはアクティブなペインのタブを使用</param>
        [RelayCommand]
        private void AddCurrentPathToFavorites(object? parameter = null)
        {
            ExplorerTab? targetTab = null;

            // パラメータがExplorerTabの場合はそれを使用
            if (parameter is ExplorerTab tab)
            {
                targetTab = tab;
            }

            // タブが指定されていない場合は、現在選択されているタブまたはアクティブなペインのタブを使用
            if (targetTab == null)
            {
                if (IsSplitPaneEnabled)
                {
                    var activePane = ActivePane;
                    if (activePane == ActivePaneLeft)
                    {
                        targetTab = SelectedLeftPaneTab;
                    }
                    else if (activePane == ActivePaneRight)
                    {
                        targetTab = SelectedRightPaneTab;
                    }
                    else
                    {
                        // ActivePaneが未設定の場合は、左ペインを優先、なければ右ペイン
                        targetTab = SelectedLeftPaneTab ?? SelectedRightPaneTab;
                    }
                }
                else
                {
                    // 通常モードの場合は、SelectedTabを使用
                    targetTab = SelectedTab;
                }
            }

            if (targetTab == null)
                return;

            var path = targetTab.ViewModel.CurrentPath;
            if (string.IsNullOrEmpty(path))
                return;
            
            // ドライブのルートの場合、Path.GetFileNameは空文字列を返すため、ドライブ名を使用
            var name = Path.GetFileName(path);
            if (string.IsNullOrEmpty(name))
            {
                // ルートディレクトリの場合は、ドライブ名を使用
                var root = Path.GetPathRoot(path);
                if (!string.IsNullOrEmpty(root))
                {
                    name = root.TrimEnd('\\', '/');
                    // より良い表示名を取得するためにDriveInfoを使用
                    try
                    {
                        var driveInfo = new System.IO.DriveInfo(name);
                        if (driveInfo.IsReady && !string.IsNullOrEmpty(driveInfo.VolumeLabel))
                        {
                            name = $"{driveInfo.VolumeLabel} ({name})";
                        }
                        else
                        {
                            // ボリュームラベルがない場合は、ドライブ名のみを使用（nameは既に設定済み）
                        }
                    }
                    catch
                    {
                        // DriveInfoの取得に失敗した場合は、ドライブ名のみを使用（nameは既に設定済み）
                    }
                }
                else
                {
                    name = path;
                }
            }

            if (_favoriteService == null)
                return;

            _favoriteService.AddFavorite(name, path);

            // MainWindowViewModelを更新（キャッシュを使用）
            if (_cachedMainWindowViewModel == null)
            {
                _cachedMainWindowViewModel = App.Services.GetService(MainWindowViewModelType) as ViewModels.Windows.MainWindowViewModel;
            }
            _cachedMainWindowViewModel?.LoadFavorites();
        }

        #endregion

        #region ドライブ操作

        /// <summary>
        /// ドライブにナビゲートします
        /// </summary>
        /// <param name="parameter">(drivePath, pane)のタプル。drivePathはドライブのパス、paneはペイン番号（0=左ペイン、2=右ペイン、null=現在アクティブなペイン）</param>
        [RelayCommand]
        private void NavigateToDrive((string drivePath, int? pane)? parameter)
        {
            // 早期リターン：パラメータチェック
            if (parameter == null)
                return;

            var (drivePath, pane) = parameter.Value;

            // 早期リターン：ドライブパスチェック
            if (string.IsNullOrEmpty(drivePath))
                return;

            // プロパティアクセスをキャッシュ（パフォーマンス向上）
            var isSplitPaneEnabled = IsSplitPaneEnabled;
            ExplorerTab? targetTab;

            if (isSplitPaneEnabled)
            {
                // 分割ペインモードの場合、プロパティを一度だけ取得してキャッシュ
                var selectedLeftPaneTab = SelectedLeftPaneTab;
                var selectedRightPaneTab = SelectedRightPaneTab;

                if (pane.HasValue)
                {
                    // ペイン番号が指定されている場合は、そのペインのタブを使用
                    targetTab = pane.Value == ActivePaneLeft ? selectedLeftPaneTab : selectedRightPaneTab;
                }
                else
                {
                    // ペイン番号が指定されていない場合は、現在アクティブなペインのタブを使用
                    var activePane = ActivePane;
                    targetTab = activePane == ActivePaneLeft ? selectedLeftPaneTab : selectedRightPaneTab;
                }

                // タブが見つからない場合は、フォールバック（null合体演算子を使用）
                targetTab ??= selectedLeftPaneTab ?? selectedRightPaneTab;
            }
            else
            {
                // 通常モード
                targetTab = SelectedTab;
            }

            // 早期リターン：タブまたはViewModelがnullの場合
            if (targetTab?.ViewModel == null)
                return;

            targetTab.ViewModel.NavigateToPathCommand.Execute(drivePath);
        }

        /// <summary>
        /// アクティブなペインのタブにホームナビゲーションを実行します
        /// </summary>
        [RelayCommand]
        private void NavigateToHomeInActivePane()
        {
            // プロパティアクセスをキャッシュ（パフォーマンス向上）
            var isSplitPaneEnabled = IsSplitPaneEnabled;
            ExplorerTab? targetTab;

            if (isSplitPaneEnabled)
            {
                // 分割ペインモードの場合、アクティブなペインのタブを使用
                var selectedLeftPaneTab = SelectedLeftPaneTab;
                var selectedRightPaneTab = SelectedRightPaneTab;
                var activePane = ActivePane;
                
                // ActivePaneが未設定（-1）の場合は、左ペインをデフォルトとして使用
                if (activePane == ActivePaneNone)
                {
                    // 左ペインが存在する場合は左ペイン、存在しない場合は右ペインを使用
                    targetTab = selectedLeftPaneTab ?? selectedRightPaneTab;
                    // ActivePaneを更新（左ペインが存在する場合は左、存在しない場合は右）
                    if (selectedLeftPaneTab != null)
                    {
                        ActivePane = ActivePaneLeft;
                    }
                    else if (selectedRightPaneTab != null)
                    {
                        ActivePane = ActivePaneRight;
                    }
                }
                else
                {
                    targetTab = activePane == ActivePaneLeft ? selectedLeftPaneTab : selectedRightPaneTab;
                }

                // タブが見つからない場合は、フォールバック（null合体演算子を使用）
                targetTab ??= selectedLeftPaneTab ?? selectedRightPaneTab;
            }
            else
            {
                // 通常モード
                targetTab = SelectedTab;
            }

            // 早期リターン：タブまたはViewModelがnullの場合
            if (targetTab?.ViewModel == null)
                return;
            
            // NavigateToPathCommandを使用してホームにナビゲート（空文字列を渡すとNavigateToHomeが呼ばれる）
            // これにより、シングルペインモードと同じ動作になる
            targetTab.ViewModel.NavigateToPathCommand.Execute(string.Empty);
        }

        /// <summary>
        /// 指定されたタブのパスをクリップボードにコピーします
        /// </summary>
        /// <param name="tab">パスをコピーするタブ</param>
        [RelayCommand]
        private void CopyTabPath(ExplorerTab? tab)
        {
            if (tab == null)
            {
                // タブが指定されていない場合は、現在選択されているタブを使用
                if (IsSplitPaneEnabled)
                {
                    // 分割ペインモードの場合は、アクティブなペインのタブを使用
                    tab = ActivePane == ActivePaneLeft ? SelectedLeftPaneTab : SelectedRightPaneTab;
                }
                else
                {
                    tab = SelectedTab;
                }
            }

            if (tab == null)
                return;

            var path = tab.ViewModel?.CurrentPath;
            // 最適化：string.IsNullOrEmpty()を1回だけ呼び出し
            if (string.IsNullOrEmpty(path))
            {
                // パスが空の場合はホームディレクトリのパスを使用
                path = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
            }

            // pathは上記で必ず設定されるため、再度チェックは不要
            try
            {
                System.Windows.Clipboard.SetText(path);
            }
            catch
            {
                // クリップボードへのコピーに失敗した場合は何もしない
            }
        }

        #endregion

        #region タブ選択変更ハンドラー

        // デリゲートをキャッシュ（メモリ割り当てを削減）
        private System.Action? _cachedUpdateStatusBarDelegate;
        private readonly System.Collections.Generic.Dictionary<ExplorerTab, System.Action> _cachedUpdateTabTitleDelegates = new();
        
        // ActivePane設定用のデリゲートをキャッシュ（メモリ割り当てを削減）
        private System.Action? _cachedSetActivePaneLeftAction;
        private System.Action? _cachedSetActivePaneRightAction;
        private System.Action? _cachedSetActivePaneNoneAction;

        /// <summary>
        /// タブ選択変更時の共通処理を実行します
        /// </summary>
        /// <param name="tab">選択されたタブ</param>
        /// <param name="activePaneToSet">設定するアクティブペイン（0=左ペイン、2=右ペイン、null=設定しない）</param>
        private void HandleTabSelectionChanged(ExplorerTab? tab, int? activePaneToSet = null)
        {
            var dispatcher = _cachedDispatcher ?? (_cachedDispatcher = System.Windows.Application.Current?.Dispatcher);
            if (dispatcher == null)
                return;

            // アクティブペインの設定（分割ペインモードの場合）
            // 起動時の初期化中はActivePaneの自動変更を抑制（SetDefaultActivePaneで明示的に設定するため）
            if (tab != null && activePaneToSet.HasValue && IsSplitPaneEnabled && ActivePane != activePaneToSet.Value && !_isInitializing)
            {
                var paneToSet = activePaneToSet.Value;
                System.Action? setActivePaneAction = paneToSet switch
                {
                    ActivePaneLeft => _cachedSetActivePaneLeftAction ??= () => ActivePane = ActivePaneLeft,
                    ActivePaneRight => _cachedSetActivePaneRightAction ??= () => ActivePane = ActivePaneRight,
                    _ => _cachedSetActivePaneNoneAction ??= () => ActivePane = ActivePaneNone
                };
                dispatcher.BeginInvoke(
                    System.Windows.Threading.DispatcherPriority.SystemIdle,
                    setActivePaneAction);
            }

            if (tab == null)
            {
                // タブがnullの場合はステータスバーのみ更新
                _cachedUpdateStatusBarDelegate ??= UpdateStatusBar;
                dispatcher.BeginInvoke(
                    System.Windows.Threading.DispatcherPriority.Background,
                    _cachedUpdateStatusBarDelegate);
                return;
            }

            // ViewModelのCurrentPathをタブのCurrentPathと同期（既に読み込まれているタブの場合）
            // ホームページが一瞬表示されるのを防ぐため、同期的に実行
            var currentPath = tab.CurrentPath;
            var viewModel = tab.ViewModel;
            // 文字列比較を最適化
            if (!string.IsNullOrEmpty(currentPath))
            {
                var viewModelPath = viewModel.CurrentPath;
                // パスが異なる場合のみ更新（参照等価性チェックを先に実行して高速化）
                if (!ReferenceEquals(viewModelPath, currentPath) && viewModelPath != currentPath)
                {
                    viewModel.CurrentPath = currentPath;
                }
            }
            else
            {
                // パスが空の場合はViewModelも空にする
                viewModel.CurrentPath = string.Empty;
            }

            // 「ホームタブ（空パス）」は、復元時などに NavigateToHome() が呼ばれないケースがあるため、
            // 最初の表示時にここでホームデータ（クイックアクセス等）を読み込む。
            if (!tab.IsItemsLoaded && !viewModel.IsNavigationPending && string.IsNullOrEmpty(currentPath))
            {
                int requestVersion = viewModel.NavigationRequestVersion;
                _ = dispatcher.InvokeAsync(() =>
                {
                    if (!viewModel.IsTabVisible || requestVersion != viewModel.NavigationRequestVersion || viewModel.IsNavigationPending || tab.IsItemsLoaded || FindTabCollection(tab) == null) return;
                    // 履歴は増やさない（タブ選択による表示切り替えのため）
                    viewModel.NavigateToHome(addToHistory: false);
                    tab.IsItemsLoaded = true;
                }, System.Windows.Threading.DispatcherPriority.Loaded);
            }

            // タブが最初に表示される場合のみ、非同期でアイテムを読み込む
            if (!tab.IsItemsLoaded && !viewModel.IsNavigationPending && !string.IsNullOrEmpty(currentPath))
            {
                // ViewModelのCurrentPathを確実に設定（同期的に）
                // これにより、IsHomePageが適切に更新される（NavigateToPath内で設定される）
                viewModel.CurrentPath = currentPath;
                
                // IsHomePageを即座にfalseに設定して、ホームページが表示されないようにする
                // NavigateToPathが呼ばれる前に、UIがホームページを表示するのを防ぐ
                if (viewModel.IsHomePage)
                {
                    viewModel.IsHomePage = false;
                }
                
                // A newer explicit request owns this tab, even before its path is published.
                int requestVersion = viewModel.NavigationRequestVersion;
                // タブを表示してから、非同期でアイテムを読み込む
                _ = dispatcher.InvokeAsync(async () =>
                {
                    // タブが表示されるまで少し待機（UIの応答性を保つ）
                    await Task.Yield();
                    if (!viewModel.IsTabVisible || requestVersion != viewModel.NavigationRequestVersion || viewModel.IsNavigationPending || tab.IsItemsLoaded || FindTabCollection(tab) == null) return;

                    if (viewModel.NavigateToPathCommand is IAsyncRelayCommand<string?> asyncCommand)
                    {
                        await asyncCommand.ExecuteAsync(currentPath);
                    }
                    else
                    {
                        viewModel.NavigateToPathCommand.Execute(currentPath);
                    }

                    // アイテムが読み込まれたことをマーク
                    tab.IsItemsLoaded = true;
                }, System.Windows.Threading.DispatcherPriority.Loaded);
            }

            // タイトル更新デリゲートをキャッシュ（メモリ割り当てを削減）
            if (!_cachedUpdateTabTitleDelegates.TryGetValue(tab, out var updateTabTitleDelegate))
            {
                updateTabTitleDelegate = () => UpdateTabTitleIfNeeded(tab);
                _cachedUpdateTabTitleDelegates[tab] = updateTabTitleDelegate;
            }

            // タイトル更新を非同期で遅延実行（UIスレッドをブロックしない）
            dispatcher.BeginInvoke(
                System.Windows.Threading.DispatcherPriority.Background,
                updateTabTitleDelegate);

            // ステータスバー更新は遅延実行して、タブ切り替えの応答性を優先
            _cachedUpdateStatusBarDelegate ??= UpdateStatusBar;
            dispatcher.BeginInvoke(
                System.Windows.Threading.DispatcherPriority.Background,
                _cachedUpdateStatusBarDelegate);
        }

        /// <summary>
        /// SelectedTabが変更されたときに呼び出されます
        /// </summary>
        partial void OnSelectedTabChanged(ExplorerTab? value)
        {
            UpdateTabActivity();
            HandleTabSelectionChanged(value);
            UpdateViewModeSubscriptionAndNotify();
        }

        /// <summary>
        /// SelectedLeftPaneTabが変更されたときに呼び出されます
        /// </summary>
        partial void OnSelectedLeftPaneTabChanged(ExplorerTab? value)
        {
            UpdateTabActivity();
            HandleTabSelectionChanged(value, ActivePaneLeft);
            UpdateViewModeSubscriptionAndNotify();
        }

        /// <summary>
        /// SelectedRightPaneTabが変更されたときに呼び出されます
        /// </summary>
        partial void OnSelectedRightPaneTabChanged(ExplorerTab? value)
        {
            UpdateTabActivity();
            HandleTabSelectionChanged(value, ActivePaneRight);
            UpdateViewModeSubscriptionAndNotify();
        }

        #endregion

        #region ステータスバー管理

        // ステータスバー更新のスロットリング（頻繁な更新を抑制）
        private System.Windows.Threading.DispatcherTimer? _statusBarUpdateTimer;
        private bool _statusBarUpdatePending = false;

        /// <summary>
        /// ステータスバーのテキストを更新します（スロットリング付き）
        /// </summary>
        private void UpdateStatusBar()
        {
            // 既に更新が保留中の場合は何もしない
            if (_statusBarUpdatePending)
                return;

            _statusBarUpdatePending = true;

            // タイマーが存在しない場合は作成
            if (_statusBarUpdateTimer == null)
            {
                // タイマーのIntervalを定数化（メモリ割り当てを削減）
                const int StatusBarUpdateIntervalMs = 100;
                _statusBarUpdateTimer = new System.Windows.Threading.DispatcherTimer
                {
                    Interval = TimeSpan.FromMilliseconds(StatusBarUpdateIntervalMs) // 100ms間隔で更新
                };
                // Tickイベントハンドラーを最適化（タイマー参照をキャッシュ）
                var timer = _statusBarUpdateTimer;
                timer.Tick += (s, e) =>
                {
                    timer.Stop();
                    _statusBarUpdatePending = false;
                    UpdateStatusBarInternal();
                };
            }

            // タイマーをリセットして再開始
            _statusBarUpdateTimer.Stop();
            _statusBarUpdateTimer.Start();
        }

        /// <summary>
        /// ステータスバーのテキストを実際に更新します
        /// </summary>
        private void UpdateStatusBarInternal()
        {
            // プロパティアクセスを一度だけ取得してキャッシュ（パフォーマンス向上）
            var isSplitPaneEnabled = IsSplitPaneEnabled;

            // 分割ペインの場合は、左右のペインそれぞれのステータスバーを更新
            if (isSplitPaneEnabled)
            {
                UpdateTabStatusBar(SelectedLeftPaneTab);
                UpdateTabStatusBar(SelectedRightPaneTab);
            }
            else
            {
                UpdateTabStatusBar(SelectedTab);
            }
        }

        /// <summary>
        /// 指定されたタブのステータスバーを更新します
        /// </summary>
        /// <param name="tab">更新するタブ</param>
        private void UpdateTabStatusBar(ExplorerTab? tab)
        {
            // nullチェックを最適化（パターンマッチング）
            if (tab?.ViewModel is not { } viewModel)
                return;

            // タブのタイトルも更新（必要な場合のみ）
            UpdateTabTitleIfNeeded(tab);

            // ViewModelのプロパティを一度だけ取得してキャッシュ（パフォーマンス向上）
            // Items.CountはObservableCollectionのプロパティでO(1)のため、即座に取得可能
            var itemCount = viewModel.Items.Count;

            // 文字列補間を最適化（ZString.Concatを使用してメモリ割り当てを削減）
            // 項目数のみを表示（パスはパンくずリストで確認可能）
            var itemSuffix = LocalizationHelper.GetString("ItemsSuffix", "個の項目");
            var statusText = ZString.Concat(itemCount, itemSuffix);

            // 値が変更された場合のみ更新（不要なPropertyChangedイベントを削減）
            // 文字列比較を最適化（参照等価性チェックを先に実行）
            if (!ReferenceEquals(viewModel.StatusBarText, statusText) && viewModel.StatusBarText != statusText)
            {
                viewModel.StatusBarText = statusText;
            }
        }

        #endregion

        #region 設定管理

        /// <summary>
        /// 分割ペインの設定を読み込みます
        /// </summary>
        private void LoadSplitPaneSettings()
        {
            try
            {
                // WindowSettingsServiceをキャッシュ（パフォーマンス向上）
                var windowSettingsService = _windowSettingsService ??
                    (_cachedWindowSettingsService ??= App.Services.GetService(WindowSettingsServiceType) as WindowSettingsService);

                if (windowSettingsService == null)
                    return;

                var settings = windowSettingsService.GetSettings();
                // 値が変更された場合のみ更新（不要なPropertyChangedイベントを削減）
                if (IsSplitPaneEnabled != settings.IsSplitPaneEnabled)
                {
                    IsSplitPaneEnabled = settings.IsSplitPaneEnabled;
                }
            }
            catch
            {
                if (IsSplitPaneEnabled)
                {
                    IsSplitPaneEnabled = false;
                }
            }
        }

        /// <summary>
        /// 保存されたタブ情報を復元します（非同期版）
        /// </summary>
        private async Task RestoreTabsAsync()
        {
            try
            {
                // 設定の読み込みだけを非同期化
                var settings = await Task.Run(() =>
                {
                    var windowSettingsService = _windowSettingsService ??
                        (_cachedWindowSettingsService ??= App.Services.GetService(WindowSettingsServiceType) as WindowSettingsService);
                    return windowSettingsService?.GetSettings();
                });

                if (settings == null)
                    return;

                RestoreTabGroups(settings);
                // UIスレッドでタブを復元（ObservableCollectionへの追加はUIスレッドで実行する必要がある）
                if (IsSplitPaneEnabled)
                {
                    // 分割ペインの場合は左右のペインのタブを復元
                    RestorePaneTabs(settings.LeftPaneTabPaths, LeftPaneTabs, (tab) => SelectedLeftPaneTab = tab, settings.SelectedLeftPaneTabIndex, settings.LeftPaneTabLocks, settings.LeftPaneTabGroupIds);
                    RestorePaneTabs(settings.RightPaneTabPaths, RightPaneTabs, (tab) => SelectedRightPaneTab = tab, settings.SelectedRightPaneTabIndex, settings.RightPaneTabLocks, settings.RightPaneTabGroupIds);
                }
                else
                {
                    // 通常モードの場合は従来通り
                    RestorePaneTabs(settings.RightPaneTabPaths, RightPaneTabs, (tab) => SelectedRightPaneTab = tab, settings.SelectedRightPaneTabIndex, settings.RightPaneTabLocks, settings.RightPaneTabGroupIds);
                    var tabPaths = settings.TabPaths;
                    if (tabPaths == null || tabPaths.Count == 0)
                        return;

                    RestorePaneTabs(tabPaths, Tabs, (tab) => SelectedTab = tab, settings.SelectedTabIndex, settings.TabLocks, settings.TabGroupIds);
                }
            }
            catch
            {
                // エラーハンドリング：復元に失敗した場合は新しいタブを作成
            }
        }

        /// <summary>
        /// 保存されたタブ情報を復元します
        /// </summary>
        private void RestoreTabs()
        {
            try
            {
                // WindowSettingsServiceを取得（コンストラクタで取得できなかった場合はApp.Servicesから取得）
                // WindowSettingsServiceをキャッシュ（パフォーマンス向上）
                var windowSettingsService = _windowSettingsService ??
                    (_cachedWindowSettingsService ??= App.Services.GetService(WindowSettingsServiceType) as WindowSettingsService);

                if (windowSettingsService == null)
                    return;

                var settings = windowSettingsService.GetSettings();
                RestoreTabGroups(settings);

                if (IsSplitPaneEnabled)
                {
                    // 分割ペインの場合は左右のペインのタブを復元
                    RestorePaneTabs(settings.LeftPaneTabPaths, LeftPaneTabs, (tab) => SelectedLeftPaneTab = tab, settings.SelectedLeftPaneTabIndex, settings.LeftPaneTabLocks, settings.LeftPaneTabGroupIds);
                    RestorePaneTabs(settings.RightPaneTabPaths, RightPaneTabs, (tab) => SelectedRightPaneTab = tab, settings.SelectedRightPaneTabIndex, settings.RightPaneTabLocks, settings.RightPaneTabGroupIds);
                }
                else
                {
                    // 通常モードの場合は従来通り
                    RestorePaneTabs(settings.RightPaneTabPaths, RightPaneTabs, (tab) => SelectedRightPaneTab = tab, settings.SelectedRightPaneTabIndex, settings.RightPaneTabLocks, settings.RightPaneTabGroupIds);
                    var tabPaths = settings.TabPaths;
                    if (tabPaths == null || tabPaths.Count == 0)
                        return;

                    RestorePaneTabs(tabPaths, Tabs, (tab) => SelectedTab = tab, settings.SelectedTabIndex, settings.TabLocks, settings.TabGroupIds);
                }
            }
            catch
            {
                // エラーハンドリング：復元に失敗した場合は新しいタブを作成
            }
        }

        /// <summary>
        /// 指定されたペインのタブを復元します
        /// </summary>
        /// <param name="tabPaths">復元するタブのパスのリスト</param>
        /// <param name="tabs">タブを追加するコレクション</param>
        /// <param name="setSelectedTab">選択タブを設定するアクション</param>
        private void RestorePaneTabs(List<string> tabPaths, ObservableCollection<ExplorerTab> tabs, Action<ExplorerTab> setSelectedTab, int selectedIndex = 0, List<bool>? locks = null, List<string?>? groupIds = null)
        {
            if (tabPaths == null || tabPaths.Count == 0)
                return;

            // タブのメタデータを先に確定する。ファイル一覧の読み込みは選択タブだけで遅延実行する。
            // 復元完了前のナビゲーション・分割切り替えと競合するDispatcherコールバックを残さない。
            RestoreRemainingTabs(tabPaths, tabs, locks, groupIds);
            if (tabs.Count == 0) return;
            var selected = tabs[Math.Clamp(selectedIndex, 0, tabs.Count - 1)];
            TabOrderRules.NormalizeLocks(tabs);

            var wasInitializing = _isInitializing;
            _isInitializing = true;
            try { setSelectedTab(selected); }
            finally { _isInitializing = wasInitializing; }
        }

        /// <summary>
        /// タブを作成して復元します
        /// </summary>
        /// <param name="path">復元するパス</param>
        /// <returns>作成されたタブ。作成に失敗した場合はnull</returns>
        private ExplorerTab? CreateAndRestoreTab(string? path)
        {
            try
            {
                var viewModel = new ExplorerViewModel(_fileSystemService, _favoriteService, _windowSettingsService);
                var tab = new ExplorerTab
                {
                    Title = GetTabTitleFromPath(path),
                    CurrentPath = path ?? string.Empty,
                    ViewModel = viewModel
                };

                // イベントハンドラーをアタッチ
                AttachPropertyChangedHandler(tab, viewModel);

                // ViewModelのCurrentPathをタブのCurrentPathと同期（初期表示時のパス表示を防ぐため）
                // ただし、実際のアイテム読み込み（ナビゲーション）はHandleTabSelectionChangedで行う
                // IsItemsLoadedはfalseのままにして、タブが選択されたときに読み込むようにする
                // これにより、タブが復元されたときとクリックされたときの二重読み込みを防ぐ
                if (!string.IsNullOrEmpty(path))
                {
                    viewModel.CurrentPath = path;
                    // IsHomePageをfalseに設定して、ホームページが表示されないようにする
                    if (viewModel.IsHomePage)
                    {
                        viewModel.IsHomePage = false;
                    }
                }

                return tab;
            }
            catch
            {
                return null;
            }
        }

        /// <summary>
        /// 保存順にタブのモデルを復元します
        /// </summary>
        /// <param name="tabPaths">復元するタブのパスのリスト</param>
        /// <param name="tabs">タブを追加するコレクション</param>
        private void RestoreRemainingTabs(System.Collections.Generic.List<string> tabPaths, ObservableCollection<ExplorerTab> tabs, List<bool>? locks = null, List<string?>? groupIds = null)
        {
            for (int i = 0; i < tabPaths.Count; i++)
            {
                var tab = CreateAndRestoreTab(tabPaths[i]);
                if (tab != null)
                {
                    tab.IsLocked = locks != null && i < locks.Count && locks[i];
                    var id = groupIds != null && i < groupIds.Count ? groupIds[i] : null;
                    tab.GroupId = (tabs == RightPaneTabs ? RightPaneTabGroups : TabGroups).Any(g => g.Id == id) ? id : null;
                    tabs.Add(tab);
                }
            }
        }

        /// <summary>
        /// パスからタブのタイトルを取得します
        /// </summary>
        /// <param name="path">タイトルを取得するパス</param>
        /// <returns>タブのタイトル。パスが空の場合は「ホーム」</returns>
        private string GetTabTitleFromPath(string? path)
        {
            if (string.IsNullOrEmpty(path))
                return LocalizationHelper.GetString("Home", "ホーム");

            if (path.StartsWith("shell:", StringComparison.OrdinalIgnoreCase))
            {
                if (string.Equals(path, "shell:RecycleBinFolder", StringComparison.OrdinalIgnoreCase))
                    return LocalizationHelper.GetString("RecycleBin", "ごみ箱");
                if (string.Equals(path, "shell:NetworkPlacesFolder", StringComparison.OrdinalIgnoreCase))
                    return LocalizationHelper.GetString("Network", "ネットワーク");

                return path;
            }

            if (KnownFolderDisplayNames.TryGetDisplayName(path, out var knownFolderName))
                return knownFolderName;

            var folderName = Path.GetFileName(Path.TrimEndingDirectorySeparator(path));
            // ルートディレクトリ（例：C:\）の場合は、パス自体を表示
            if (string.IsNullOrEmpty(folderName))
            {
                var root = Path.GetPathRoot(path);
                if (string.IsNullOrEmpty(root))
                    return path;
                
                return root.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
            }

            return folderName;
        }

        #endregion

        #region タブ複製・移動

        /// <summary>
        /// タブを複製します
        /// </summary>
        /// <param name="tab">複製するタブ</param>
        [RelayCommand]
        private void DuplicateTab(ExplorerTab? tab)
        {
            if (tab == null)
                return;

            ExplorerTab newTab;

            if (IsSplitPaneEnabled)
            {
                // 分割ペインモードの場合、同じペインに追加（IndexOfで存在確認）
                var leftPaneTabs = LeftPaneTabs;
                if (leftPaneTabs.IndexOf(tab) >= 0)
                {
                    newTab = InsertTabCopy(leftPaneTabs, tab);
                    SelectedLeftPaneTab = newTab;
                }
                else
                {
                    var rightPaneTabs = RightPaneTabs;
                    if (rightPaneTabs.IndexOf(tab) >= 0)
                    {
                        newTab = InsertTabCopy(rightPaneTabs, tab);
                        SelectedRightPaneTab = newTab;
                    }
                    else
                    {
                        return;
                    }
                }
            }
            else
            {
                newTab = InsertTabCopy(Tabs, tab);
                SelectedTab = newTab;
            }

            UpdateTabTitle(newTab);
        }

        /// <summary>
        /// 新しいウィンドウにタブを移動します
        /// </summary>
        /// <param name="tab">移動するタブ</param>
        [RelayCommand]
        private void MoveTabToNewWindow(ExplorerTab? tab)
        {
            MoveTabToNewWindow(tab, null);
        }

        /// <summary>
        /// 移動するアクティブなタブを取得します
        /// </summary>
        /// <param name="tab">ドラッグされたタブ</param>
        /// <returns>移動するアクティブなタブ</returns>
        private ExplorerTab GetActiveTabForMove(ExplorerTab tab)
        {
            if (IsSplitPaneEnabled)
            {
                var leftPaneTabs = LeftPaneTabs;
                var rightPaneTabs = RightPaneTabs;

                // IndexOfの結果をキャッシュ（重複呼び出しを削減）
                var leftIndex = leftPaneTabs.IndexOf(tab);
                if (leftIndex >= 0)
                {
                    // 左ペインの選択タブを使用（存在しない場合はドラッグされたタブ）
                    var activeTab = SelectedLeftPaneTab;
                    if (activeTab != null)
                    {
                        // 選択タブが左ペインに存在するか確認（既に左ペインに存在することが分かっているので、直接比較）
                        if (activeTab == tab || leftPaneTabs.IndexOf(activeTab) >= 0)
                        {
                            return activeTab;
                        }
                    }
                    return tab;
                }

                var rightIndex = rightPaneTabs.IndexOf(tab);
                if (rightIndex >= 0)
                {
                    // 右ペインの選択タブを使用（存在しない場合はドラッグされたタブ）
                    var activeTab = SelectedRightPaneTab;
                    if (activeTab != null)
                    {
                        // 選択タブが右ペインに存在するか確認
                        if (activeTab == tab || rightPaneTabs.IndexOf(activeTab) >= 0)
                        {
                            return activeTab;
                        }
                    }
                    return tab;
                }

                return tab;
            }

            // 通常モード
            var tabs = Tabs;
            var tabIndex = tabs.IndexOf(tab);
            if (tabIndex >= 0)
            {
                var selectedTab = SelectedTab;
                if (selectedTab != null)
                {
                    // 選択タブが存在するか確認
                    if (selectedTab == tab || tabs.IndexOf(selectedTab) >= 0)
                    {
                        return selectedTab;
                    }
                }
            }
            return tab;
        }

        /// <summary>
        /// 新しいウィンドウにタブを移動します（マウス位置を指定）
        /// </summary>
        /// <param name="tab">移動するタブ</param>
        /// <param name="dropPosition">ドロップ位置（nullの場合はデフォルト位置）</param>
        public void MoveTabToNewWindow(ExplorerTab? tab, System.Windows.Point? dropPosition)
        {
            if (tab == null || !tab.CanClose)
                return;

            // 【重要】削除・移動するのはアクティブタブ
            tab = GetActiveTabForMove(tab);
            if (!tab.CanClose) return;

            // タブのパスを取得（削除する前に取得する必要がある）
            var pathToOpen = tab.ViewModel?.CurrentPath;

            // CurrentPathが空またはnullの場合、ホームディレクトリを使用
            if (string.IsNullOrEmpty(pathToOpen))
            {
                pathToOpen = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
            }

            try
            {
                var exePath = GetApplicationExecutablePath();
                if (string.IsNullOrEmpty(exePath))
                    return;

                // パフォーマンス最適化：ZStringを使用して文字列の割り当てを削減
                var pathArgument = BuildPathArgument(pathToOpen);
                
                string arguments;
                // ドロップ位置がある場合は、コマンドライン引数に追加
                if (dropPosition.HasValue)
                {
                    // ZString.Concatを使用してメモリ割り当てを削減
                    if (!string.IsNullOrEmpty(pathArgument))
                    {
                        arguments = ZString.Concat("--single-tab --position ", dropPosition.Value.X, ",", dropPosition.Value.Y, " ", pathArgument);
                    }
                    else
                    {
                        arguments = ZString.Concat("--single-tab --position ", dropPosition.Value.X, ",", dropPosition.Value.Y);
                    }
                }
                else
                {
                    // パスをコマンドライン引数として渡す
                    if (!string.IsNullOrEmpty(pathArgument))
                    {
                        arguments = ZString.Concat("--single-tab ", pathArgument);
                    }
                    else
                    {
                        arguments = "--single-tab";
                    }
                }

                // 元のウィンドウからタブを削除（新しいプロセス起動前に実行して、即座にUIを更新）
                // タブの削除処理を関数に抽出して、新しいプロセス起動前に実行
                void RemoveTabFromCurrentWindow()
                {
                    if (IsSplitPaneEnabled)
                    {
                        var leftPaneTabs = LeftPaneTabs;
                        var rightPaneTabs = RightPaneTabs;

                        var leftIndex = leftPaneTabs.IndexOf(tab);
                        if (leftIndex >= 0)
                        {
                            var index = leftIndex;
                            // タブを削除する前に、タブが1つだけかどうかを確認
                            bool wasOnlyTab = leftPaneTabs.Count == 1;

                            // タブのクリーンアップを実行
                            CleanupTab(tab);
                            leftPaneTabs.RemoveAt(index);

                            // 選択タブを更新（削除されたタブが選択されていなくても更新）
                            bool wasSelected = (SelectedLeftPaneTab == tab);

                            // 削除されたタブが選択されていた場合、または選択タブがない場合
                            if (wasSelected || SelectedLeftPaneTab == null || leftPaneTabs.IndexOf(SelectedLeftPaneTab) < 0)
                            {
                                if (index > 0 && leftPaneTabs.Count > 0)
                                {
                                    SelectedLeftPaneTab = leftPaneTabs[index - 1];
                                }
                                else if (leftPaneTabs.Count > 0)
                                {
                                    SelectedLeftPaneTab = leftPaneTabs[0];
                                }
                                else
                                {
                                    SelectedLeftPaneTab = null;
                                }
                            }
                            else
                            {
                                // 選択タブが変更されなくても、コレクションが変更されたのでUIを強制更新
                                OnPropertyChanged(nameof(SelectedLeftPaneTab));
                            }

                            // タブが1つしかなかった場合（削除後に0個になった場合）、新しいタブを作成してホームページを表示
                            if (wasOnlyTab && leftPaneTabs.Count == 0)
                            {
                                // 新しいタブを作成（pathToOpenをnullにして、ホームページを表示）
                                var newTab = CreateTabInternal(null);
                                leftPaneTabs.Add(newTab);
                                SelectedLeftPaneTab = newTab;
                                UpdateTabTitle(newTab);
                                // CreateTabInternal内で既にNavigateToHome()が呼ばれているが、
                                // 確実にホームページが表示されるように再度呼び出す
                                newTab.ViewModel.NavigateToHome();

                                // 左ペインにフォーカスを設定
                                ActivePane = ActivePaneLeft;
                            }
                            else
                            {
                                // タブが複数あった場合でも、左ペインにフォーカスを設定してUIを更新
                                if (leftPaneTabs.Count > 0)
                                {
                                    // ActivePaneが既にLeftの場合でも、強制的にUIを更新するため、一度別の値に設定してから戻す
                                    var currentActivePane = ActivePane;
                                    if (currentActivePane == ActivePaneLeft)
                                    {
                                        ActivePane = ActivePaneNone;
                                    }
                                    ActivePane = ActivePaneLeft;

                                    // 明示的にPropertyChangedを発火させる
                                    OnPropertyChanged(nameof(SelectedLeftPaneTab));
                                }
                            }
                        }
                        else
                        {
                            var rightIndex = rightPaneTabs.IndexOf(tab);
                            if (rightIndex >= 0)
                            {
                                var index = rightIndex;
                                // タブを削除する前に、タブが1つだけかどうかを確認
                                bool wasOnlyTab = rightPaneTabs.Count == 1;

                                // タブのクリーンアップを実行
                                CleanupTab(tab);
                                rightPaneTabs.RemoveAt(index);

                                // 選択タブを更新（削除されたタブが選択されていなくても更新）
                                bool wasSelected = (SelectedRightPaneTab == tab);

                                // 削除されたタブが選択されていた場合、または選択タブがない場合
                                if (wasSelected || SelectedRightPaneTab == null || rightPaneTabs.IndexOf(SelectedRightPaneTab) < 0)
                                {
                                    if (index > 0 && rightPaneTabs.Count > 0)
                                    {
                                        SelectedRightPaneTab = rightPaneTabs[index - 1];
                                    }
                                    else if (rightPaneTabs.Count > 0)
                                    {
                                        SelectedRightPaneTab = rightPaneTabs[0];
                                    }
                                    else
                                    {
                                        SelectedRightPaneTab = null;
                                    }
                                }
                                else
                                {
                                    // 選択タブが変更されなくても、コレクションが変更されたのでUIを強制更新
                                    OnPropertyChanged(nameof(SelectedRightPaneTab));
                                }

                                // タブが1つしかなかった場合（削除後に0個になった場合）、新しいタブを作成してホームページを表示
                                if (wasOnlyTab && rightPaneTabs.Count == 0)
                                {
                                    // 新しいタブを作成（pathToOpenをnullにして、ホームページを表示）
                                    var newTab = CreateTabInternal(null);
                                    rightPaneTabs.Add(newTab);
                                    SelectedRightPaneTab = newTab;
                                    UpdateTabTitle(newTab);
                                    // CreateTabInternal内で既にNavigateToHome()が呼ばれているが、
                                    // 確実にホームページが表示されるように再度呼び出す
                                    newTab.ViewModel.NavigateToHome();

                                    // 右ペインにフォーカスを設定
                                    ActivePane = ActivePaneRight;
                                }
                                else
                                {
                                    // タブが複数あった場合でも、右ペインにフォーカスを設定してUIを更新
                                    if (rightPaneTabs.Count > 0)
                                    {
                                        // ActivePaneが既にRightの場合でも、強制的にUIを更新するため、一度別の値に設定してから戻す
                                        var currentActivePane = ActivePane;
                                        if (currentActivePane == ActivePaneRight)
                                        {
                                            ActivePane = ActivePaneNone;
                                        }
                                        ActivePane = ActivePaneRight;

                                        // 明示的にPropertyChangedを発火させる
                                        OnPropertyChanged(nameof(SelectedRightPaneTab));
                                    }
                                }
                            }
                            else
                            {
                                // タブが左ペインにも右ペインにも見つからない場合、通常モードのTabsコレクションを確認

                                // 通常モードのTabsコレクションにタブがあるか確認
                                var tabs = Tabs;
                                var tabIndex = tabs.IndexOf(tab);
                                if (tabIndex >= 0)
                                {
                                    // タブのクリーンアップを実行
                                    CleanupTab(tab);
                                    // 通常モードのTabsコレクションからタブを削除
                                    tabs.RemoveAt(tabIndex);

                                    // 選択タブを更新
                                    if (SelectedTab == tab)
                                    {
                                        if (tabIndex > 0 && tabs.Count > 0)
                                        {
                                            SelectedTab = tabs[tabIndex - 1];
                                        }
                                        else if (tabs.Count > 0)
                                        {
                                            SelectedTab = tabs[0];
                                        }
                                        else
                                        {
                                            SelectedTab = null;
                                        }
                                    }
                                }
                                else
                                {
                                    // 通常モードのTabsコレクションにも見つからない場合

                                    // 左ペインと右ペインのタブ数を確認して、どちらかが空の場合は新しいタブを作成
                                    bool leftPaneWasEmpty = false;
                                    bool rightPaneWasEmpty = false;

                                    if (leftPaneTabs.Count == 0)
                                    {
                                        var newTab = CreateTabInternal(null);
                                        leftPaneTabs.Add(newTab);
                                        SelectedLeftPaneTab = newTab;
                                        UpdateTabTitle(newTab);
                                        newTab.ViewModel.NavigateToHome();
                                        leftPaneWasEmpty = true;
                                    }
                                    if (rightPaneTabs.Count == 0)
                                    {
                                        var newTab = CreateTabInternal(null);
                                        rightPaneTabs.Add(newTab);
                                        SelectedRightPaneTab = newTab;
                                        UpdateTabTitle(newTab);
                                        newTab.ViewModel.NavigateToHome();
                                        rightPaneWasEmpty = true;
                                    }

                                    // 両方のペインが空だった場合は左ペインにフォーカスを設定
                                    // 左ペインのみが空だった場合は左ペインにフォーカスを設定
                                    // 右ペインのみが空だった場合は右ペインにフォーカスを設定
                                    if (leftPaneWasEmpty && rightPaneWasEmpty)
                                    {
                                        ActivePane = ActivePaneLeft;
                                    }
                                    else if (leftPaneWasEmpty)
                                    {
                                        ActivePane = ActivePaneLeft;
                                    }
                                    else if (rightPaneWasEmpty)
                                    {
                                        ActivePane = ActivePaneRight;
                                    }
                                }
                            }
                        }
                    }
                    else
                    {
                        var tabs = Tabs;
                        var index = tabs.IndexOf(tab);
                        if (index >= 0)
                        {
                            // タブを削除する前に、タブが1つだけかどうかを確認
                            bool wasOnlyTab = tabs.Count == 1;

                            // タブのクリーンアップを実行
                            CleanupTab(tab);
                            tabs.RemoveAt(index);

                            // 選択タブを更新（削除されたタブが選択されていなくても更新）
                            bool wasSelected = (SelectedTab == tab);

                            // 削除されたタブが選択されていた場合、または選択タブがない場合
                            if (wasSelected || SelectedTab == null || tabs.IndexOf(SelectedTab) < 0)
                            {
                                if (index > 0 && tabs.Count > 0)
                                {
                                    SelectedTab = tabs[index - 1];
                                }
                                else if (tabs.Count > 0)
                                {
                                    SelectedTab = tabs[0];
                                }
                                else
                                {
                                    SelectedTab = null;
                                }
                            }
                            else
                            {
                                // 選択タブが変更されなくても、コレクションが変更されたのでUIを強制更新
                                OnPropertyChanged(nameof(SelectedTab));
                            }

                            // タブが1つしかなかった場合（削除後に0個になった場合）、新しいタブを作成してホームページを表示
                            if (wasOnlyTab && tabs.Count == 0)
                            {
                                // 新しいタブを作成（pathToOpenをnullにして、ホームページを表示）
                                var newTab = CreateTabInternal(null);
                                tabs.Add(newTab);
                                SelectedTab = newTab;
                                UpdateTabTitle(newTab);
                                // CreateTabInternal内で既にNavigateToHome()が呼ばれているが、
                                // 確実にホームページが表示されるように再度呼び出す
                                newTab.ViewModel.NavigateToHome();
                            }
                        }
                    }
                }

                // 【重要】先にタブを削除（新しいウィンドウを作成する前に元のウィンドウから削除）
                // タブが複数ある場合: タブを削除して次のタブを選択
                // タブが1つだけの場合: タブを削除してホームタブを作成
                RemoveTabFromCurrentWindow();

                // UIの更新を強制的に処理（新しいウィンドウを作成する前にUIを更新）
                var dispatcher = _cachedDispatcher ??= System.Windows.Application.Current?.Dispatcher;
                dispatcher?.Invoke(() => { }, System.Windows.Threading.DispatcherPriority.Background);

                // この後、新しいプロセスを起動して新しいウィンドウを作成
                try
                {
                    StartNewProcess(exePath, arguments);
                }
                catch
                {
                    // プロセス起動に失敗した場合でも、既にタブは削除されている
                }
            }
            catch (System.ComponentModel.Win32Exception)
            {
                // Win32Exceptionの場合は、詳細なエラー情報をログに記録（デバッグ用）
            }
            catch (System.Exception)
            {
                // その他の例外もログに記録（デバッグ用）
            }
        }

        /// <summary>
        /// 新しいウィンドウにタブを複製します
        /// </summary>
        /// <param name="tab">複製するタブ</param>
        [RelayCommand]
        private void DuplicateTabToNewWindow(ExplorerTab? tab)
        {
            if (tab == null)
                return;

            var pathToOpen = tab.ViewModel?.CurrentPath ?? string.Empty;

            try
            {
                var exePath = GetApplicationExecutablePath();
                if (string.IsNullOrEmpty(exePath))
                    return;

                // コマンドライン引数を構築
                var arguments = BuildPathArgument(pathToOpen);

                // 新しいプロセスを起動
                StartNewProcess(exePath, arguments);
            }
            catch (System.ComponentModel.Win32Exception)
            {
                // Win32Exceptionの場合は、詳細なエラー情報をログに記録（デバッグ用）
            }
            catch (System.Exception)
            {
                // その他の例外もログに記録（デバッグ用）
            }
        }

        /// <summary>
        /// 現在のアプリケーションの実行ファイルパスを取得します
        /// </summary>
        /// <returns>実行ファイルのパス。取得できない場合はnull</returns>
        private static string? GetApplicationExecutablePath()
        {
            // .NET 6以降では、Environment.ProcessPathを使用
            if (Environment.ProcessPath != null && System.IO.File.Exists(Environment.ProcessPath))
            {
                return Environment.ProcessPath;
            }

            // EntryAssemblyから取得を試みる
            var entryAssembly = System.Reflection.Assembly.GetEntryAssembly();
            if (entryAssembly != null && !string.IsNullOrEmpty(entryAssembly.Location))
            {
                return entryAssembly.Location;
            }

            // GetExecutingAssemblyを使用
            var executingAssembly = System.Reflection.Assembly.GetExecutingAssembly();
            if (!string.IsNullOrEmpty(executingAssembly.Location))
            {
                return executingAssembly.Location;
            }

            // Process.GetCurrentProcess().MainModuleを使用
            try
            {
                var currentProcess = System.Diagnostics.Process.GetCurrentProcess();
                var exePath = currentProcess.MainModule?.FileName;
                if (!string.IsNullOrEmpty(exePath) && System.IO.File.Exists(exePath))
                {
                    return exePath;
                }
            }
            catch
            {
                // MainModuleの取得に失敗した場合は無視
            }

            return null;
        }

        /// <summary>
        /// パスからコマンドライン引数を構築します
        /// </summary>
        /// <param name="pathToOpen">コマンドライン引数に変換するパス</param>
        /// <returns>コマンドライン引数として使用可能な文字列。パスが無効な場合は空文字列</returns>
        private static string BuildPathArgument(string? pathToOpen)
        {
            if (string.IsNullOrEmpty(pathToOpen) || !System.IO.Directory.Exists(pathToOpen))
                return string.Empty;

            // パフォーマンス最適化：パスにスペースが含まれている場合は引用符で囲む
            // IndexOfの方がContainsより高速、ZStringで文字列割り当てを削減
            return pathToOpen.IndexOf(' ') >= 0 ? ZString.Concat("\"", pathToOpen, "\"") : pathToOpen;
        }

        /// <summary>
        /// 新しいプロセスを起動します
        /// </summary>
        /// <param name="exePath">実行ファイルのパス</param>
        /// <param name="arguments">コマンドライン引数</param>
        private static void StartNewProcess(string exePath, string arguments)
        {
            var processStartInfo = new System.Diagnostics.ProcessStartInfo
            {
                FileName = exePath,
                Arguments = arguments,
                UseShellExecute = true,
                WorkingDirectory = System.IO.Path.GetDirectoryName(exePath) ?? string.Empty
            };

            System.Diagnostics.Process.Start(processStartInfo);
        }

        #endregion

        #region タブ一括操作

        /// <summary>
        /// タブのイベントハンドラーとデリゲートをクリーンアップします
        /// </summary>
        /// <param name="tab">クリーンアップするタブ</param>
        private void CleanupTab(ExplorerTab tab)
        {
            // イベントハンドラーを解除（メモリリーク防止）
            if (tab.ViewModel is ExplorerViewModel viewModel)
            {
                if (_propertyChangedHandlers.Remove(tab, out var handler))
                    viewModel.PropertyChanged -= handler;
                
                // 読み込み中の処理も停止し、閉じたタブの監視が再開されないようにする。
                viewModel.CleanupTabResources();
            }

            // キャッシュされたデリゲートを削除（メモリリーク防止）
            _cachedUpdateTabTitleDelegates.Remove(tab);
        }

        /// <summary>
        /// タブを一括削除するヘルパーメソッド（逆順で削除してパフォーマンスを向上）
        /// </summary>
        /// <param name="tabs">タブのコレクション</param>
        /// <param name="startIndex">削除開始インデックス</param>
        /// <param name="endIndex">削除終了インデックス</param>
        /// <param name="cleanupAction">タブ削除前に実行するクリーンアップアクション</param>
        private void RemoveTabsInRange(ObservableCollection<ExplorerTab> tabs, int startIndex, int endIndex, System.Action<ExplorerTab> cleanupAction)
        {
            // 逆順で削除してインデックスのずれを防ぐ
            for (int i = endIndex - 1; i >= startIndex; i--)
            {
                var tab = tabs[i];
                if (!tab.CanClose) continue;
                var closedTab = CaptureClosedTab(tabs, tab, i);
                cleanupAction(tab);
                tabs.RemoveAt(i);
                RecordClosedTab(closedTab);
            }
        }

        /// <summary>
        /// 指定されたタブより左のタブをすべて閉じます
        /// </summary>
        /// <param name="tab">基準となるタブ</param>
        [RelayCommand]
        private void CloseTabsToLeft(ExplorerTab? tab)
        {
            if (tab == null)
                return;

            if (IsSplitPaneEnabled)
            {
                var leftPaneTabs = LeftPaneTabs;
                var leftIndex = leftPaneTabs.IndexOf(tab);
                if (leftIndex > 0)
                {
                    RemoveTabsInRange(leftPaneTabs, 0, leftIndex, CleanupTab);
                    SelectedLeftPaneTab = tab;
                    ActivePane = ActivePaneLeft;
                    return;
                }

                var rightPaneTabs = RightPaneTabs;
                var rightIndex = rightPaneTabs.IndexOf(tab);
                if (rightIndex > 0)
                {
                    RemoveTabsInRange(rightPaneTabs, 0, rightIndex, CleanupTab);
                    SelectedRightPaneTab = tab;
                    ActivePane = ActivePaneRight;
                }
            }
            else
            {
                var tabs = Tabs;
                var index = tabs.IndexOf(tab);
                if (index > 0)
                {
                    RemoveTabsInRange(tabs, 0, index, CleanupTab);
                    SelectedTab = tab;
                }
            }
        }

        /// <summary>
        /// 指定されたタブより右のタブをすべて閉じます
        /// </summary>
        /// <param name="tab">基準となるタブ</param>
        [RelayCommand]
        private void CloseTabsToRight(ExplorerTab? tab)
        {
            if (tab == null)
                return;

            if (IsSplitPaneEnabled)
            {
                var leftPaneTabs = LeftPaneTabs;
                var leftIndex = leftPaneTabs.IndexOf(tab);
                if (leftIndex >= 0)
                {
                    var count = leftPaneTabs.Count;
                    if (leftIndex < count - 1)
                    {
                        RemoveTabsInRange(leftPaneTabs, leftIndex + 1, count, CleanupTab);
                        SelectedLeftPaneTab = tab;
                        ActivePane = ActivePaneLeft;
                    }
                    return;
                }

                var rightPaneTabs = RightPaneTabs;
                var rightIndex = rightPaneTabs.IndexOf(tab);
                if (rightIndex >= 0)
                {
                    var count = rightPaneTabs.Count;
                    if (rightIndex < count - 1)
                    {
                        RemoveTabsInRange(rightPaneTabs, rightIndex + 1, count, CleanupTab);
                        SelectedRightPaneTab = tab;
                        ActivePane = ActivePaneRight;
                    }
                }
            }
            else
            {
                var tabs = Tabs;
                var index = tabs.IndexOf(tab);
                if (index >= 0)
                {
                    var count = tabs.Count;
                    if (index < count - 1)
                    {
                        RemoveTabsInRange(tabs, index + 1, count, CleanupTab);
                        SelectedTab = tab;
                    }
                }
            }
        }

        /// <summary>
        /// 指定されたタブ以外のすべてのタブを閉じます
        /// </summary>
        /// <param name="tab">残すタブ</param>
        [RelayCommand]
        private void CloseOtherTabs(ExplorerTab? tab)
        {
            if (tab == null)
                return;

            if (IsSplitPaneEnabled)
            {
                var leftPaneTabs = LeftPaneTabs;
                var leftIndex = leftPaneTabs.IndexOf(tab);
                if (leftIndex >= 0)
                {
                    // 左側を削除してから右側を削除
                    if (leftIndex > 0)
                        RemoveTabsInRange(leftPaneTabs, 0, leftIndex, CleanupTab);
                    var newIndex = leftPaneTabs.IndexOf(tab);
                    var count = leftPaneTabs.Count;
                    if (newIndex >= 0 && newIndex < count - 1)
                        RemoveTabsInRange(leftPaneTabs, newIndex + 1, count, CleanupTab);
                    SelectedLeftPaneTab = tab;
                    return;
                }

                var rightPaneTabs = RightPaneTabs;
                var rightIndex = rightPaneTabs.IndexOf(tab);
                if (rightIndex >= 0)
                {
                    // 左側を削除してから右側を削除
                    if (rightIndex > 0)
                        RemoveTabsInRange(rightPaneTabs, 0, rightIndex, CleanupTab);
                    var newIndex = rightPaneTabs.IndexOf(tab);
                    var count = rightPaneTabs.Count;
                    if (newIndex >= 0 && newIndex < count - 1)
                        RemoveTabsInRange(rightPaneTabs, newIndex + 1, count, CleanupTab);
                    SelectedRightPaneTab = tab;
                }
            }
            else
            {
                var tabs = Tabs;
                var index = tabs.IndexOf(tab);
                if (index >= 0)
                {
                    // 左側を削除してから右側を削除
                    if (index > 0)
                        RemoveTabsInRange(tabs, 0, index, CleanupTab);
                    var newIndex = tabs.IndexOf(tab);
                    var count = tabs.Count;
                    if (newIndex >= 0 && newIndex < count - 1)
                        RemoveTabsInRange(tabs, newIndex + 1, count, CleanupTab);
                    SelectedTab = tab;
                }
            }
        }

        #endregion

        #region 設定取得

        /// <summary>
        /// 右クリックメニューの設定を取得します（毎回最新の設定を読み込む）
        /// </summary>
        /// <returns>FastExplorer独自の右クリックメニューを使用する場合はtrue、それ以外の場合はfalse</returns>
        public bool GetUseFastExplorerContextMenu()
        {
            // WindowSettingsServiceを取得（キャッシュがあれば使用）
            if (_cachedWindowSettingsService == null)
            {
                _cachedWindowSettingsService = App.Services.GetService(WindowSettingsServiceType) as WindowSettingsService;
            }

            if (_cachedWindowSettingsService != null)
            {
                var settings = _cachedWindowSettingsService.GetSettings();
                return settings?.UseFastExplorerContextMenu ?? false;
            }

            return false;
        }

        /// <summary>
        /// ContextMenuType設定を取得します（毎回最新の設定を読み込む）
        /// </summary>
        /// <returns>コンテキストメニューの種類</returns>
        public Services.ContextMenuType GetContextMenuType() => Services.ContextMenuType.Custom;

        #endregion

        #region タブ管理（リネーム・削除後）

        /// <summary>
        /// フォルダー名の変更後、影響を受けるタブのパスを更新します
        /// </summary>
        /// <param name="oldPath">変更前のフォルダーパス</param>
        /// <param name="newPath">変更後のフォルダーパス</param>
        /// <param name="excludeTab">更新から除外するタブ（リネームを実行したタブ）</param>
        public void UpdateTabPathsAfterRename(string oldPath, string newPath, ExplorerTab? excludeTab)
        {
            if (string.IsNullOrEmpty(oldPath) || string.IsNullOrEmpty(newPath))
                return;

            oldPath = Path.TrimEndingDirectorySeparator(oldPath);
            newPath = Path.TrimEndingDirectorySeparator(newPath);

            var separator = Path.DirectorySeparatorChar;
            var oldPathLength = oldPath.Length;
            var oldPathWithSeparator = oldPath + separator;

            // すべてのタブを処理
            var tabsToProcess = IsSplitPaneEnabled
                ? LeftPaneTabs.Concat(RightPaneTabs)
                : (IEnumerable<ExplorerTab>)Tabs;

            foreach (var tab in tabsToProcess)
            {
                // 除外対象のタブはスキップ
                if (tab == excludeTab)
                    continue;

                var viewModel = tab.ViewModel;
                if (viewModel == null)
                    continue;

                var currentPath = viewModel.CurrentPath;
                if (string.IsNullOrEmpty(currentPath))
                    continue;

                var currentPathLength = currentPath.Length;
                
                // 現在のパスが古いパスより短い場合はスキップ
                if (currentPathLength < oldPathLength)
                    continue;

                // パスが変更されたフォルダー自体、またはその配下の場合
                if (currentPath.Equals(oldPath, StringComparison.OrdinalIgnoreCase) ||
                    (currentPathLength > oldPathLength && 
                     currentPath.StartsWith(oldPathWithSeparator, StringComparison.OrdinalIgnoreCase)))
                {
                    viewModel.UpdatePathsAfterRename(oldPath, newPath);
                    tab.CurrentPath = viewModel.CurrentPath;
                }
            }
        }


        /// <summary>
        /// ファイル/フォルダーをドロップ先にコピーまたは移動します
        /// </summary>
        /// <param name="sourcePaths">コピー/移動元のパスのリスト</param>
        /// <param name="destinationPath">コピー/移動先のパス</param>
        /// <param name="isCopy">trueなら全項目をコピー。falseなら各項目のドライブに応じて移動またはコピー。</param>
        /// <returns>成功した場合はtrue、それ以外の場合はfalse</returns>
        public async Task<bool> DropItemsAsync(List<string> sourcePaths, string destinationPath, bool isCopy)
        {
            if (sourcePaths == null || sourcePaths.Count == 0 || string.IsNullOrEmpty(destinationPath))
                return false;

            var fileSystemService = App.Services.GetService(typeof(FileSystemService)) as FileSystemService;
            if (fileSystemService == null)
                return false;

            var undoRedoService = App.Services.GetService(typeof(UndoRedoService)) as UndoRedoService;
            return await DropItemsCoreAsync(sourcePaths, destinationPath, isCopy, fileSystemService, undoRedoService);
        }

        internal static async Task<bool> DropItemsCoreAsync(List<string> sourcePaths, string destinationPath,
            bool forceCopy, FileSystemService fileSystemService, UndoRedoService? undoRedoService)
        {
            bool anySuccess = false;
            var failedPaths = new List<string>();
            var undoOperations = new List<IUndoableOperation>();

            // 全対象を待機前に記録し、途中で同じパスに作られた別ファイルを移動しない。
            var sources = TransferSource.Capture(sourcePaths);
            foreach (var source in sources)
            {
                var sourcePath = source.FullPath;
                try
                {
                    if (!source.IsOriginal)
                    {
                        failedPaths.Add(sourcePath);
                        continue;
                    }
                    // 自分自身、または元の親フォルダーへのドロップは何もしない。
                    if (IsNoOpDrop(sourcePath, destinationPath))
                        continue;

                    var targetPath = System.IO.Path.Combine(destinationPath, System.IO.Path.GetFileName(sourcePath));
                    bool destinationExisted = File.Exists(targetPath) || Directory.Exists(targetPath);
                    bool isDirectory = Directory.Exists(sourcePath);
                    bool isCopy = ShouldCopyDrop(sourcePath, destinationPath, forceCopy);
                    var moveHistory = !isCopy && undoRedoService != null && !destinationExisted
                        ? MoveOperation.FromPending(sourcePath, targetPath, isDirectory, fileSystemService) : null;
                    bool success;
                    CopyOperation? copyHistory = null;
                    
                    if (isCopy)
                    {
                        // コピーの場合（上書き確認付き）
                        // 仕様: コピーや移動先に同じファイル名やフォルダー名がある場合は確認ダイアログを表示
                        if (undoRedoService == null) success = await fileSystemService.CopyItemAsync(sourcePath, destinationPath, overwrite: false);
                        else (success, copyHistory) = await fileSystemService.CopyItemWithHistoryAsync(sourcePath, destinationPath, overwrite: false);
                    }
                    else
                    {
                        // 移動の場合（上書き確認付き）
                        // 仕様: コピーや移動先に同じファイル名やフォルダー名がある場合は確認ダイアログを表示
                        success = await fileSystemService.MoveItemAsync(sourcePath, destinationPath);
                    }

                    if (success)
                    {
                        anySuccess = true;
                        // DataGrid の旧経路と同様、既存項目の上書き・統合は取り消し対象にしない。
                        if (undoRedoService != null && !destinationExisted)
                        {
                            if (isCopy)
                            {
                                if (copyHistory != null) undoOperations.Add(copyHistory);
                            }
                            else if (moveHistory != null) undoOperations.Add(moveHistory);
                        }
                    }
                    else
                    {
                        failedPaths.Add(sourcePath);
                    }
                }
                catch (Exception)
                {
                    // ログ出力は不要
                    failedPaths.Add(sourcePath);
                }
            }

            if (undoRedoService != null && undoOperations.Count > 0)
            {
                IUndoableOperation operation = undoOperations.Count == 1
                    ? undoOperations[0]
                    : new BatchOperation(undoOperations, "ドラッグ＆ドロップ");
                undoRedoService.AddOperation(operation);
            }

            return anySuccess;
        }

        internal static bool ShouldCopyDrop(string sourcePath, string destinationPath, bool forceCopy = false)
            => forceCopy || IsDifferentDrive(sourcePath, destinationPath);

        internal static bool IsNoOpDrop(string sourcePath, string destinationPath)
        {
            var source = System.IO.Path.TrimEndingDirectorySeparator(System.IO.Path.GetFullPath(sourcePath));
            var destination = System.IO.Path.TrimEndingDirectorySeparator(System.IO.Path.GetFullPath(destinationPath));
            var parent = System.IO.Path.GetDirectoryName(source);
            return string.Equals(source, destination, StringComparison.OrdinalIgnoreCase) ||
                   string.Equals(parent, destination, StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>
        /// 2つのパスが異なるドライブにあるかどうかを判定します
        /// </summary>
        /// <param name="path1">パス1</param>
        /// <param name="path2">パス2</param>
        /// <returns>異なるドライブの場合はtrue、それ以外の場合はfalse</returns>
        public static bool IsDifferentDrive(string path1, string path2)
        {
            if (string.IsNullOrEmpty(path1) || string.IsNullOrEmpty(path2))
                return false;

            var root1 = System.IO.Path.GetPathRoot(path1);
            var root2 = System.IO.Path.GetPathRoot(path2);

            if (string.IsNullOrEmpty(root1) || string.IsNullOrEmpty(root2))
                return false;

            return !root1.Equals(root2, StringComparison.OrdinalIgnoreCase);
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
        private System.Windows.IDataObject? BuildDragPayloadImpl(System.Collections.IList items)
        {
            // 現在のタブのViewModelを取得
            var currentTab = SelectedTab ?? SelectedLeftPaneTab ?? SelectedRightPaneTab;
            if (currentTab?.ViewModel == null)
            {
                return null;
            }

            // ExplorerViewModelのBuildDragPayloadを呼び出す
            // items は DataGrid.SelectedItems 由来で null の想定はないが、念のためガード
            if (items == null)
                return null;

            return currentTab.ViewModel.BuildDragPayload(items);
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
        private void OnDropImpl(System.Windows.IDataObject dataObject, object? targetItem)
        {
            // 現在のタブのViewModelを取得
            var currentTab = SelectedTab ?? SelectedLeftPaneTab ?? SelectedRightPaneTab;
            if (currentTab?.ViewModel == null)
            {
                return;
            }

            // ExplorerViewModelのOnDropを呼び出す
            currentTab.ViewModel.OnDrop(dataObject, targetItem);
        }

        #endregion

    }
}

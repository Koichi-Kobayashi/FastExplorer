using Chappy.Wpf.Controls.Behaviors;
using Chappy.Wpf.Controls.Util;
using FastExplorer.Controls;
using FastExplorer.DevTools;
using FastExplorer.Helpers;
using FastExplorer.Helpers.Converter;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Data;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Threading;
using Wpf.Ui.Abstractions.Controls;
using Wpf.Ui.Appearance;
using Button = Wpf.Ui.Controls.Button;
using DataFormats = System.Windows.DataFormats;
using DataObject = System.Windows.DataObject;
using DragDropEffects = System.Windows.DragDropEffects;
using DragEventArgs = System.Windows.DragEventArgs;
using KeyEventArgs = System.Windows.Input.KeyEventArgs;
using MenuItem = Wpf.Ui.Controls.MenuItem;
using MessageBox = Wpf.Ui.Controls.MessageBox;
using MouseEventArgs = System.Windows.Input.MouseEventArgs;
using TabAddingEventArgs = Wpf.Ui.Controls.TabViewItemAddingEventArgs;
using TabClosingEventArgs = Wpf.Ui.Controls.TabViewItemClosingEventArgs;
using TextBlock = Wpf.Ui.Controls.TextBlock;

namespace FastExplorer.Views.Pages
{
    /// <summary>
    /// エクスプローラーページを表すクラス。
    /// 意図：メインのフォルダ一覧・タブ・コマンドバー・ドラッグドロップ等の UI を束ねる View。ViewModel の状態に応じて表示を更新し、
    /// ユーザー操作を ViewModel に伝える。必要性：ナビゲーション先としてこの 1 ページに責務を集約し、MainWindow と ViewModel の橋渡し役とする。
    /// </summary>
    public partial class ExplorerPage : UserControl, INavigableView<ExplorerPageViewModel>
    {
        /// <summary>
        /// 静的コンストラクタ：アニメーションのフレームレートを上げて滑らかにする。
        /// 意図：WPF のデフォルトはタイムライン 30fps のため、アニメーションがカクつく場合がある。60fps に上書きすることで
        /// タブ切り替えやフェード等の体感を滑らかにする。必要性：このページで行うアニメーションはここで一度だけメタデータを上書きすればよい。
        /// </summary>
        static ExplorerPage()
        {
            // アニメーションのフレームレートを60fpsに設定（デフォルトは30fps）
            System.Windows.Media.Animation.Timeline.DesiredFrameRateProperty.OverrideMetadata(
                typeof(System.Windows.Media.Animation.Timeline),
                new System.Windows.FrameworkPropertyMetadata { DefaultValue = 60 });
        }

        #region プロパティ

        /// <summary>
        /// エクスプローラーページのViewModelを取得します。
        /// 意図：XAML の Binding やコードビハインドからタブ・選択状態・コマンド等にアクセスするための窓口。必要性：MVVM では View が
        /// ViewModel を 1 つ保持し、DataContext にも設定してバインド可能にすることが一般的。
        /// </summary>
        public ExplorerPageViewModel ViewModel { get; }

        #region Attached Property: IsDragActive（DataGridでドラッグ操作が進行中かどうかを示す）
        
        /// <summary>
        /// IsDragActive Attached Property - DataGridでドラッグ操作が進行中かどうかを示す（DataGridレベルで設定、子要素に継承）。
        /// 意図：ドラッグ中はマウスが行の上に残るため IsMouseOver が true のままになり、ホバー背景が残って見た目が乱れる。
        /// 本プロパティを true にしておくことで、XAML の Trigger から「ドラッグ中はホバー効果を適用しない」「選択行背景を透明にする」などの制御が可能になる。
        /// </summary>
        public static readonly DependencyProperty IsDragActiveProperty =
            DependencyProperty.RegisterAttached(
                "IsDragActive",
                typeof(bool),
                typeof(ExplorerPage),
                new FrameworkPropertyMetadata(false, 
                    FrameworkPropertyMetadataOptions.AffectsRender | FrameworkPropertyMetadataOptions.Inherits));

        /// <summary>
        /// 指定したオブジェクトに設定された IsDragActive の値を取得します。
        /// 必要性：WPF の Attached Property では Get アクセサが必須。XAML のスタイルや MultiBinding 等で
        /// 「IsDragActive が false のときだけホバー効果を出す」といった条件判定に使用される。
        /// </summary>
        /// <param name="obj">値を取得する対象の DependencyObject</param>
        /// <returns>ドラッグ操作が進行中の場合は true、それ以外の場合は false</returns>
        public static bool GetIsDragActive(DependencyObject obj)
        {
            return (bool)obj.GetValue(IsDragActiveProperty);
        }

        /// <summary>
        /// 指定したオブジェクトに IsDragActive の値を設定します。
        /// 意図：ドラッグ開始時にドラッグ元の DataGrid で true、ドラッグ終了または別 DataGrid へ移ったときに false を設定し、
        /// スタイル側で「ドラッグ中はホバー・選択ハイライトを抑止する」挙動を実現する。コード側ではこちらの Set のみ呼び出している。
        /// </summary>
        /// <param name="obj">値を設定する対象の DependencyObject</param>
        /// <param name="value">ドラッグ操作が進行中の場合は true、それ以外の場合は false</param>
        public static void SetIsDragActive(DependencyObject obj, bool value)
        {
            obj.SetValue(IsDragActiveProperty, value);
        }
        
        #endregion

        /// <summary>
        /// デバッグ用グリッド線の表示可否を取得または設定する依存関係プロパティを識別します。
        /// 意図：開発時やレイアウト調整時に、DataGrid のセル境界や行の範囲を視覚的に確認するためのフラグ。
        /// 本番では通常 false。XAML の DataTrigger 等でバインドし、true のときだけグリッド線用要素を表示する。
        /// </summary>
        public static readonly DependencyProperty IsDebugGridLinesVisibleProperty =
            DependencyProperty.Register(
                nameof(IsDebugGridLinesVisible),
                typeof(bool),
                typeof(ExplorerPage),
                new PropertyMetadata(false));

        /// <summary>
        /// デバッグ用グリッド線を表示するかどうかを取得または設定します。
        /// 意図：上記 IsDebugGridLinesVisibleProperty の CLR ラッパー。設定画面やデバッグ用ショートカット等から
        /// オン/オフを切り替え、レイアウト確認や不具合再現時に利用する。
        /// </summary>
        public bool IsDebugGridLinesVisible
        {
            get => (bool)GetValue(IsDebugGridLinesVisibleProperty);
            set => SetValue(IsDebugGridLinesVisibleProperty, value);
        }

        #endregion

        #region 定数

        // 初期フォーカス設定のリトライ設定
        private const int InitialFocusMaxRetries = 15;
        private const int InitialFocusRetryDelayMs = 150;

        #endregion

        #region フィールド

        // パフォーマンス最適化用のキャッシュ
        private ListView? _cachedLeftListView;
        private ListView? _cachedRightListView;
        private ListView? _cachedSinglePaneListView;
        private DataGrid? _cachedLeftDataGrid;
        private DataGrid? _cachedRightDataGrid;
        private DataGrid? _cachedSinglePaneDataGrid;
        private Brush? _cachedFocusedBackground;
        private Brush? _cachedUnfocusedBackground;
        private WindowSettingsService? _cachedWindowSettingsService;
        private Brush? _cachedUnfocusedPaneBackgroundBrush;
        private Brush? _cachedControlFillColorDefaultBrush;
        // 前回のテーマ状態を追跡（テーマまたはテーマカラーが変更された場合のみ背景色キャッシュをクリア）
        private bool? _lastCachedIsDark = null;
        // 前回のテーマカラーを追跡（テーマカラーが変更された場合にキャッシュをクリア）
        private string? _lastCachedThemeColorCode = null;
        private string? _lastCachedSecondaryColorCode = null;
        private string? _lastCachedThirdColorCode = null;
        // TabControlのキャッシュ（ビジュアルツリー走査を削減）
        private TabControl? _cachedLeftTabControl;
        private TabControl? _cachedRightTabControl;
        private TabControl? _cachedSingleTabControl;
        // DataGridの列幅変更ハンドラーを追跡（メモリリークを防ぐため）
        private readonly Dictionary<DataGrid, EventHandler> _columnWidthChangedHandlers = new();

        // 選択タブのViewModelのPropertyChangedイベントハンドラーを追跡
        private System.ComponentModel.PropertyChangedEventHandler? _selectedTabViewModelPropertyChangedHandler;
        // 以前の選択タブを追跡
        private ExplorerTab? _previousSelectedTab = null;
        // 分割ペイン用：左右のペインのタブのViewModelのPropertyChangedイベントハンドラーを追跡
        private System.ComponentModel.PropertyChangedEventHandler? _selectedLeftPaneTabViewModelPropertyChangedHandler;
        private System.ComponentModel.PropertyChangedEventHandler? _selectedRightPaneTabViewModelPropertyChangedHandler;
        // 以前の選択タブを追跡
        private ExplorerTab? _previousSelectedLeftPaneTab = null;
        private ExplorerTab? _previousSelectedRightPaneTab = null;

        // UndoRedoService
        private readonly UndoRedoService? _undoRedoService;

        // CommandBarService
        private readonly CommandBarService? _commandBarService;
        private Controls.CommandBar CommandBarControl => (Controls.CommandBar)Resources["TitleBarCommandBar"];

        // コンテキストメニュー表示の重複を防ぐためのフラグ
        private bool _isShowingContextMenu = false;
        
        // PreviewMouseRightButtonDownで処理済みかどうかを追跡するフラグ
        private bool _previewMouseRightButtonDownHandled = false;
        
        // 空領域（アイテムのない列）をクリックしたかどうかを追跡するフラグ
        private bool _clickedOnEmptyColumnArea = false;

        // ShellContextMenuServiceのインスタンスを共有（パフォーマンス向上）
        private static readonly FastExplorer.ShellContextMenu.ShellContextMenuService s_shellContextMenuService = new FastExplorer.ShellContextMenu.ShellContextMenuService();

        // スペースキー2回押下検出用のタイマー
        private DispatcherTimer? _spaceKeyDoublePressTimer = null;
        private int _spaceKeyPressCount = 0;

        // 起動時の初期化中かどうかを追跡（フォーカス移動を抑制）
        private bool _isInitializing = true;

        private bool _renameCandidate;
        private FileSystemItem? _renameCandidateItem;
        private DataGrid? _renameCandidateGrid;
        private bool _suppressDelayedRenameOnMouseUp;

        #endregion

        #region コンストラクタ

        /// <summary>
        /// <see cref="ExplorerPage"/>クラスの新しいインスタンスを初期化します。
        /// 意図：ViewModel の受け取り、CommandBar や UndoRedo 等のサービス紐付け、PreviewMouse でのドラッグ抑止・タブ/タグのイベント購読、
        /// Loaded/Unloaded の登録までを一括で行う。必要性：初期化が分散すると抜けや順序不備が起きるため、コンストラクタで一箇所にまとめている。
        /// </summary>
        /// <param name="viewModel">エクスプローラーページのViewModel</param>
        public ExplorerPage(ExplorerPageViewModel viewModel)
        {
            ViewModel = viewModel;
            DataContext = this;

            // UndoRedoServiceを取得
            _undoRedoService = App.Services.GetService(typeof(UndoRedoService)) as UndoRedoService;

            // CommandBarServiceを初期化
            var fileSystemService = App.Services.GetService(typeof(FileSystemService)) as FileSystemService;
            if (fileSystemService != null)
            {
                _commandBarService = new CommandBarService(fileSystemService);
                // イベントを購読
                _commandBarService.NavigationRequested += CommandBarService_NavigationRequested;
                _commandBarService.NewTabRequested += CommandBarService_NewTabRequested;
                _commandBarService.RefreshRequested += CommandBarService_RefreshRequested;
                _commandBarService.ViewModeChangeRequested += CommandBarService_ViewModeChangeRequested;
                _commandBarService.SortChangeRequested += CommandBarService_SortChangeRequested;
                _commandBarService.FilterRequested += CommandBarService_FilterRequested;
                _commandBarService.SelectionRequested += CommandBarService_SelectionRequested;
                _commandBarService.ToggleHiddenRequested += CommandBarService_ToggleHiddenRequested;
                _commandBarService.SettingsRequested += CommandBarService_SettingsRequested;
            }

            InitializeComponent();
            CommandBarControl.DataContext = this;

            // 2列目クリック時にDataGridより先に_draggedItemsをクリア（トンネリングでExplorerPageが先に届く）
            AddHandler(UIElement.PreviewMouseLeftButtonDownEvent,
                (MouseButtonEventHandler)ExplorerPage_PreviewMouseLeftButtonDown_PrepareFileListInput,
                handledEventsToo: true);
            // MouseUpで_suppressDragFromNonPrimaryColumnを確実にリセット
            AddHandler(UIElement.PreviewMouseLeftButtonUpEvent,
                (MouseButtonEventHandler)ExplorerPage_PreviewMouseLeftButtonUp_ResetDragSuppress,
                handledEventsToo: true);
            AddHandler(Mouse.LostMouseCaptureEvent,
                (MouseEventHandler)ExplorerPage_LostBoxSelectionCapture, handledEventsToo: true);

            // CommandBarにサービスを設定
            if (_commandBarService != null)
            {
                CommandBarControl.SetCommandBarService(_commandBarService);
            }

            DebugKeyEventTracer.Attach(this);
            // ActivePaneの変更を監視して、ListViewの背景色を更新
            ViewModel.PropertyChanged += ViewModel_PropertyChanged;

            // 選択タブの変更を監視して、タブのViewModelのIsHomePageプロパティの変更を監視
            // 非同期で実行してUIの応答性を保つ
            ViewModel.PropertyChanged += (s, e) =>
            {
                if (e.PropertyName == nameof(ExplorerPageViewModel.SelectedLeftPaneTab) ||
                    e.PropertyName == nameof(ExplorerPageViewModel.SelectedRightPaneTab) ||
                    e.PropertyName == nameof(ExplorerPageViewModel.SelectedTab))
                {
                    // 非同期で実行してUIの応答性を保つ
                    Dispatcher.BeginInvoke(
                        DispatcherPriority.Background,
                        new System.Action(() =>
                        {
                            SubscribeToSelectedTabViewModel();
                            SubscribeToNewItemCreatedEvent();
                            SubscribeToItemsDeletedEvent();
                            SubscribeToItemsMovedEvent();
                        }));
                }
            };

            Loaded += ExplorerPage_Loaded;
            Unloaded += ExplorerPage_Unloaded;

            // タグ割り当て変更通知（右クリックの「タグ付与」等）で表示中のタグを更新
            TagAssignmentsChangeNotifier.TagAssignmentsChanged -= TagAssignmentsChangeNotifier_TagAssignmentsChanged;
            TagAssignmentsChangeNotifier.TagAssignmentsChanged += TagAssignmentsChangeNotifier_TagAssignmentsChanged;
            TagChangeNotifier.TagsChanged += TagAssignmentsChangeNotifier_TagAssignmentsChanged;

            // 初期の選択タブのViewModelのPropertyChangedイベントを購読
            SubscribeToSelectedTabViewModel();

            // 選択タブのViewModelのNewItemCreatedイベントを購読
            SubscribeToNewItemCreatedEvent();

            // 選択タブのViewModelのItemsDeletedイベントを購読
            SubscribeToItemsDeletedEvent();

            // 選択タブのViewModelのItemsMovedイベントを購読
            SubscribeToItemsMovedEvent();
        }

        private void TagAssignmentsChangeNotifier_TagAssignmentsChanged(object? sender, EventArgs e)
        {
            if (!Dispatcher.CheckAccess())
            {
                Dispatcher.BeginInvoke(new Action(() => TagAssignmentsChangeNotifier_TagAssignmentsChanged(sender, e)));
                return;
            }
            var change = e as TagChangeEventArgs ?? new TagChangeEventArgs();
            var tabs = ViewModel.Tabs.Concat(ViewModel.LeftPaneTabs).Concat(ViewModel.RightPaneTabs).Distinct().ToArray();
            _ = TabTagPresentation.RefreshAsync(tabs.Where(tab => change.Paths == null || change.Paths.Contains(tab.CurrentPath, StringComparer.OrdinalIgnoreCase)));
            foreach (var tab in tabs)
            {
                var vm = tab.ViewModel;
                if (vm == null) continue;
                if (change.AffectsSearch(vm.CurrentPath)) _ = vm.RequestAutomaticRefreshAsync();
                else if (!vm.IsTagView && (change.Paths == null || vm.Items.Any(item => change.Paths.Contains(item.FullPath, StringComparer.OrdinalIgnoreCase))))
                    _ = vm.RefreshTagsAsync();
            }
        }

        private void TagLanguageChanged(object? sender, string language)
        {
            Dispatcher.BeginInvoke(new Action(() =>
            {
                foreach (var tab in ViewModel.Tabs.Concat(ViewModel.LeftPaneTabs).Concat(ViewModel.RightPaneTabs).Distinct())
                    tab.RefreshTagToolTip();
            }));
        }

        #endregion

        #region 初期化・イベント購読

        /// <summary>
        /// 現在の選択タブのViewModelのPropertyChangedイベントを購読します。
        /// 意図：タブ切り替え時に、新しいタブの ViewMode・IsHomePage・CurrentPath 等の変更を検知して、コンテキストメニューの更新や
        /// 背景色・フォーカス制御を行う。必要性：選択タブが変わるたびに購読先を切り替えないと、古いタブのイベントが残り二重実行や表示不整合の原因になる。
        /// </summary>
        private void SubscribeToSelectedTabViewModel()
        {
            if (ViewModel.IsSplitPaneEnabled)
            {
                // 分割ペインの場合、左右両方のペインのタブのViewModelのPropertyChangedイベントを購読

                // 左ペインのタブのViewModelのPropertyChangedイベントを購読
                if (_previousSelectedLeftPaneTab?.ViewModel != null && _selectedLeftPaneTabViewModelPropertyChangedHandler != null)
                {
                    _previousSelectedLeftPaneTab.ViewModel.PropertyChanged -= _selectedLeftPaneTabViewModelPropertyChangedHandler;
                }

                var newLeftTab = ViewModel.SelectedLeftPaneTab;
                _previousSelectedLeftPaneTab = newLeftTab;

                if (newLeftTab?.ViewModel != null)
                {
                    _selectedLeftPaneTabViewModelPropertyChangedHandler = (s2, e2) =>
                    {
                        HandleTabViewModelPropertyChanged(newLeftTab, e2);
                    };
                    newLeftTab.ViewModel.PropertyChanged += _selectedLeftPaneTabViewModelPropertyChangedHandler;
                }

                // 右ペインのタブのViewModelのPropertyChangedイベントを購読
                if (_previousSelectedRightPaneTab?.ViewModel != null && _selectedRightPaneTabViewModelPropertyChangedHandler != null)
                {
                    _previousSelectedRightPaneTab.ViewModel.PropertyChanged -= _selectedRightPaneTabViewModelPropertyChangedHandler;
                }

                var newRightTab = ViewModel.SelectedRightPaneTab;
                _previousSelectedRightPaneTab = newRightTab;

                if (newRightTab?.ViewModel != null)
                {
                    _selectedRightPaneTabViewModelPropertyChangedHandler = (s2, e2) =>
                    {
                        HandleTabViewModelPropertyChanged(newRightTab, e2);
                    };
                    newRightTab.ViewModel.PropertyChanged += _selectedRightPaneTabViewModelPropertyChangedHandler;
                }

                // タブ切り替え時にListViewにフォーカスを設定（操作可能にする）
                FocusListViewForActivePane();
            }
            else
            {
                // 単一ペインの場合、選択タブのViewModelのPropertyChangedイベントを購読
                if (_previousSelectedTab?.ViewModel != null && _selectedTabViewModelPropertyChangedHandler != null)
                {
                    _previousSelectedTab.ViewModel.PropertyChanged -= _selectedTabViewModelPropertyChangedHandler;
                }

                var newTab = ViewModel.SelectedTab;
                _previousSelectedTab = newTab;

                if (newTab?.ViewModel != null)
                {
                    _selectedTabViewModelPropertyChangedHandler = (s2, e2) =>
                    {
                        HandleTabViewModelPropertyChanged(newTab, e2);
                    };
                    newTab.ViewModel.PropertyChanged += _selectedTabViewModelPropertyChangedHandler;
                }

                // タブ切り替え時にListViewにフォーカスを設定（操作可能にする）
                FocusListViewForSinglePane();
            }
        }

        /// <summary>
        /// 現在の選択タブのViewModelのNewItemCreatedイベントを購読します。
        /// 意図：「新しいフォルダ」等でアイテム作成後に、そのタブで作成されたアイテムを選択してリネームモードに入るため。
        /// 必要性：タブ切り替えのたびに購読先を新しい選択タブに付け替えないと、別タブで作成されたときに誤ったタブにフォーカスする。
        /// </summary>
        private void SubscribeToNewItemCreatedEvent()
        {
            if (ViewModel.IsSplitPaneEnabled)
            {
                // 分割ペインの場合、左右両方のペインのタブのViewModelのNewItemCreatedイベントを購読
                
                // 以前の左ペインのタブのイベントを解除
                if (_previousSelectedLeftPaneTab?.ViewModel != null)
                {
                    _previousSelectedLeftPaneTab.ViewModel.NewItemCreated -= OnNewItemCreated;
                }

                var leftTab = ViewModel.SelectedLeftPaneTab;
                if (leftTab?.ViewModel != null)
                {
                    leftTab.ViewModel.NewItemCreated += OnNewItemCreated;
                }

                // 以前の右ペインのタブのイベントを解除
                if (_previousSelectedRightPaneTab?.ViewModel != null)
                {
                    _previousSelectedRightPaneTab.ViewModel.NewItemCreated -= OnNewItemCreated;
                }

                var rightTab = ViewModel.SelectedRightPaneTab;
                if (rightTab?.ViewModel != null)
                {
                    rightTab.ViewModel.NewItemCreated += OnNewItemCreated;
                }
            }
            else
            {
                // 単一ペインの場合、選択タブのViewModelのNewItemCreatedイベントを購読
                
                // 以前のタブのイベントを解除
                if (_previousSelectedTab?.ViewModel != null)
                {
                    _previousSelectedTab.ViewModel.NewItemCreated -= OnNewItemCreated;
                }

                var tab = ViewModel.SelectedTab;
                if (tab?.ViewModel != null)
                {
                    tab.ViewModel.NewItemCreated += OnNewItemCreated;
                }
            }
        }

        /// <summary>
        /// 現在の選択タブのViewModelのItemsDeletedイベントを購読します。
        /// FileSystemWatcherが自動的にファイル変更を検知して更新するため、イベント購読は不要になりました。
        /// 意図：以前は削除通知で一覧を更新していたが、FileSystemWatcher に一本化した。メソッドは空のまま残し、購読呼び出しのインターフェースを維持している。
        /// </summary>
        private void SubscribeToItemsDeletedEvent()
        {
            // FileSystemWatcherが自動的にタブを更新するため、ItemsDeletedイベントの購読は不要
        }

        /// <summary>
        /// 現在の選択タブのViewModelのItemsMovedイベントを購読します。
        /// FileSystemWatcherが自動的にファイル変更を検知して更新するため、イベント購読は不要になりました。
        /// 意図：ItemsDeleted と同様、移動も FileSystemWatcher で検知するため実装は空。購読の入口だけ残して呼び出し元のコードを変えずに済ませている。
        /// </summary>
        private void SubscribeToItemsMovedEvent()
        {
            // FileSystemWatcherが自動的にタブを更新するため、ItemsMovedイベントの購読は不要
        }

        /// <summary>
        /// 新規アイテムが作成されたときのイベントハンドラー。
        /// 意図：「新しいフォルダ」作成後、作成されたアイテムを選択してすぐリネームできるようにする。必要性：アクティブなペインの
        /// ListView/DataGrid を特定し、Dispatcher で少し遅延してから StartRenameForNewItem を呼ぶことで、一覧更新完了後にリネームを開始する。
        /// </summary>
        private void OnNewItemCreated(object? sender, string itemPath)
        {
            // 作成されたアイテムを選択してリネームモードを開始
            ExplorerTab? targetTab = null;
            ListView? targetListView = null;
            DataGrid? targetDataGrid = null;

            if (ViewModel.IsSplitPaneEnabled)
            {
                // 分割ペインモードの場合、アクティブなペインのタブとListViewを取得
                var activePane = ViewModel.ActivePane;
                if (activePane == 0)
                {
                    targetTab = ViewModel.SelectedLeftPaneTab;
                    targetListView = _cachedLeftListView ?? FindListViewInPane(0);
                    targetDataGrid = _cachedLeftDataGrid ?? FindDataGridInPane(0);
                }
                else if (activePane == 2)
                {
                    targetTab = ViewModel.SelectedRightPaneTab;
                    targetListView = _cachedRightListView ?? FindListViewInPane(2);
                    targetDataGrid = _cachedRightDataGrid ?? FindDataGridInPane(2);
                }
            }
            else
            {
                // 通常モード
                targetTab = ViewModel.SelectedTab;
                targetListView = _cachedSinglePaneListView ?? FindListViewInSinglePane();
                targetDataGrid = _cachedSinglePaneDataGrid ?? FindDataGridInSinglePane();
            }

            if (targetTab?.ViewModel != null)
            {
                // 少し待ってからリネームを開始（リフレッシュが完了するまで待つ）
                Dispatcher.BeginInvoke(
                    DispatcherPriority.Loaded,
                    new System.Action(() =>
                    {
                        StartRenameForNewItem(itemPath, targetListView, targetDataGrid, targetTab);
                    }));
            }
        }

        /// <summary>
        /// 分割ペインモードでアクティブなペインのListViewにフォーカスを設定します。
        /// 意図：タブ切り替えやペイン切り替え後に、キーボード操作がそのペインの一覧に効くようにする。必要性：フォーカスが外れたままだと
        /// 矢印キー等が効かず、ユーザーが毎回クリックする必要が出る。初期化中は右ペインにフォーカスが飛ぶのを防ぐためスキップする。
        /// </summary>
        private void FocusListViewForActivePane()
        {
            // 起動時の初期化中はフォーカスを設定しない（右ペインにフォーカスが移るのを防ぐ）
            if (_isInitializing)
                return;

            var activePane = ViewModel.ActivePane;
            ListView? listView = null;

            if (activePane == 0)
            {
                // 左ペイン
                listView = _cachedLeftListView ?? FindListViewInPane(0);
                if (listView != null && _cachedLeftListView == null)
                {
                    _cachedLeftListView = listView;
                }
            }
            else if (activePane == 2)
            {
                // 右ペイン
                listView = _cachedRightListView ?? FindListViewInPane(2);
                if (listView != null && _cachedRightListView == null)
                {
                    _cachedRightListView = listView;
                }
            }

            // ListViewが見つかった場合、非同期でフォーカスを設定（UIの応答性を保つ）
            if (listView != null)
            {
                Dispatcher.BeginInvoke(
                    DispatcherPriority.Input,
                    new System.Action(() =>
                    {
                        if (listView.IsVisible && listView.IsLoaded)
                        {
                            listView.Focus();
                        }
                    }));
            }
        }

        /// <summary>
        /// 単一ペインモードでListViewにフォーカスを設定します。
        /// 意図：FocusListViewForActivePane と同様に、タブ切り替え後に一覧にフォーカスを当ててキーボード操作を有効にする。
        /// 必要性：単一ペイン時は選択タブが 1 つなので、そのタブの ListView を取得してフォーカスする。
        /// </summary>
        private void FocusListViewForSinglePane()
        {
            var listView = _cachedSinglePaneListView ?? FindListViewInSinglePane();
            if (listView != null && _cachedSinglePaneListView == null)
            {
                _cachedSinglePaneListView = listView;
            }

            // ListViewが見つかった場合、非同期でフォーカスを設定（UIの応答性を保つ）
            if (listView != null)
            {
                Dispatcher.BeginInvoke(
                    DispatcherPriority.Input,
                    new System.Action(() =>
                    {
                        if (listView.IsVisible && listView.IsLoaded)
                        {
                            listView.Focus();
                        }
                    }));
            }
        }

        /// <summary>
        /// 初期表示時に左ペイン（またはシングルペイン）の最初のアイテムにフォーカスを当てます（リトライあり）。
        /// 意図：起動直後やフォルダ移動直後に一覧の先頭が選択されキーボード操作が効くようにする。必要性：DataGrid/ListView の生成や
        /// アイテムの準備が非同期のため、準備できていなければ DispatcherTimer でリトライする。
        /// </summary>
        private void FocusFirstItemOnInitialLoad(int retryCount = 0)
        {
            var isSplit = ViewModel.IsSplitPaneEnabled;
            
            // ホームページの場合はスキップ
            if ((isSplit ? ViewModel.SelectedLeftPaneTab : ViewModel.SelectedTab)?.ViewModel?.IsHomePage == true)
                return;

            // DataGridを取得
            var dataGrid = isSplit
                ? FindDataGridInPane(0)
                : (FindName("SinglePaneTabControl") is TabControl tc ? FindChild<DataGrid>(tc, null) : null);

            // 準備ができていない場合はリトライ
            if (dataGrid == null || !dataGrid.IsVisible || !dataGrid.IsLoaded || dataGrid.Items.Count == 0)
            {
                if (retryCount < InitialFocusMaxRetries)
                {
                    var timer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(InitialFocusRetryDelayMs) };
                    timer.Tick += (s, e) => { timer.Stop(); FocusFirstItemOnInitialLoad(retryCount + 1); };
                    timer.Start();
                }
                return;
            }

            // 最初のアイテムを選択してフォーカス
            var firstItem = dataGrid.Items[0];
            dataGrid.SelectedItem = firstItem;
            dataGrid.ScrollIntoView(firstItem);
            Dispatcher.BeginInvoke(DispatcherPriority.Background, () =>
            {
                if (!dataGrid.IsVisible || !dataGrid.IsLoaded) return;
                dataGrid.Focus();
                (dataGrid.ItemContainerGenerator.ContainerFromItem(firstItem) as DataGridRow)
                    ?.MoveFocus(new TraversalRequest(FocusNavigationDirection.First));
            });
        }

        /// <summary>
        /// アドレスバーで Enter を押してナビゲーションに成功した後、DataGrid/ListView の先頭セルにフォーカスを移動します。
        /// 意図：アドレスバーからフォルダ移動したあと、一覧の先頭にフォーカスを移してすぐキーボードで操作できるようにする。
        /// 必要性：Details ビューでは先頭セルを CurrentCell にし、ListView では先頭アイテムを選択してからフォーカスする。
        /// </summary>
        /// <param name="targetTab">フォーカス対象のタブ</param>
        private void FocusFileListFirstItem(ExplorerTab targetTab)
        {
            if (targetTab?.ViewModel == null)
                return;

            DataGrid? dataGrid = null;
            ListView? listView = null;

            if (ViewModel.IsSplitPaneEnabled)
            {
                var pane = targetTab == ViewModel.SelectedLeftPaneTab ? 0 : 2;
                dataGrid = pane == 0 ? (_cachedLeftDataGrid ?? FindDataGridInPane(0)) : (_cachedRightDataGrid ?? FindDataGridInPane(2));
                listView = pane == 0 ? (_cachedLeftListView ?? FindListViewInPane(0)) : (_cachedRightListView ?? FindListViewInPane(2));
            }
            else
            {
                dataGrid = _cachedSinglePaneDataGrid ?? FindDataGridInSinglePane();
                listView = _cachedSinglePaneListView ?? FindListViewInSinglePane();
            }

            var viewMode = targetTab.ViewModel.ViewMode;
            var isDetailsView = viewMode == Models.ViewMode.Details && !targetTab.ViewModel.IsNetworkRoot;
            if (targetTab.ViewModel.IsNetworkRoot)
                listView = FindChild<ListView>(this, list => list.IsVisible && ReferenceEquals(list.DataContext, targetTab));

            if (isDetailsView && dataGrid != null && dataGrid.Items.Count > 0)
            {
                var firstItem = dataGrid.Items[0];
                dataGrid.SelectedItem = firstItem;
                dataGrid.ScrollIntoView(firstItem);
                dataGrid.CurrentCell = new DataGridCellInfo(firstItem, dataGrid.Columns[0]);
                // DataGridCell にフォーカスを当てる（DataGrid だけではセルにフォーカスが当たらない）
                Dispatcher.BeginInvoke(DispatcherPriority.Loaded, () =>
                {
                    if (!dataGrid.IsVisible || !dataGrid.IsLoaded) return;
                    dataGrid.Focus();
                    var row = dataGrid.ItemContainerGenerator.ContainerFromItem(firstItem) as DataGridRow;
                    if (row != null)
                    {
                        row.MoveFocus(new TraversalRequest(FocusNavigationDirection.First));
                    }
                });
            }
            else if (!isDetailsView && listView != null && listView.Items.Count > 0)
            {
                listView.SelectedIndex = 0;
                listView.ScrollIntoView(listView.Items[0]);
                Dispatcher.BeginInvoke(DispatcherPriority.Input, () =>
                {
                    if (listView.IsVisible && listView.IsLoaded)
                        listView.Focus();
                });
            }
            else if (dataGrid != null)
            {
                dataGrid.Focus();
            }
            else if (listView != null)
            {
                listView.Focus();
            }
        }

        /// <summary>
        /// タブのViewModelのPropertyChangedイベントを処理します。
        /// 意図：ViewMode 変更時にコンテキストメニューのチェック状態を更新、IsHomePage/CurrentPath 変更時に背景色やアクティブペインを更新する。
        /// 必要性：タブごとの ViewModel の状態は View の見た目に直結するため、変更をここで受け取り UI に反映する。
        /// </summary>
        private void HandleTabViewModelPropertyChanged(ExplorerTab newTab, System.ComponentModel.PropertyChangedEventArgs e2)
        {
            if (newTab?.ViewModel == null)
                return;

            // ViewModeが変更された場合、コンテキストメニューのチェック状態を更新
            if (e2.PropertyName == "ViewMode")
            {
                // UIスレッドで実行
                Dispatcher.BeginInvoke(() =>
                {
                    UpdateViewModeContextMenuCheckState();
                }, DispatcherPriority.Normal);
            }

            if (e2.PropertyName == "IsHomePage" || e2.PropertyName == "CurrentPath")
            {
                // IsHomePageプロパティが変更された場合、背景色を更新
                if (e2.PropertyName == "IsHomePage")
                {
                    // IsHomePageがfalseになった場合（ホームタブから通常のディレクトリビューに切り替わった場合）
                    // そのタブが属するペインをアクティブにする
                    if (ViewModel.IsSplitPaneEnabled && newTab != null && newTab.ViewModel != null)
                    {
                        // IsHomePageがfalseになった場合のみアクティブにする
                        if (!newTab.ViewModel.IsHomePage)
                        {
                            // タブがどのペインに属しているかを判定
                            int? targetPane = null;
                            if (ViewModel.SelectedLeftPaneTab == newTab)
                            {
                                // 左ペインのタブがホームから通常のディレクトリビューに切り替わった場合
                                targetPane = 0;
                            }
                            else if (ViewModel.SelectedRightPaneTab == newTab)
                            {
                                // 右ペインのタブがホームから通常のディレクトリビューに切り替わった場合
                                targetPane = 2;
                            }

                            if (targetPane.HasValue)
                            {
                                // アクティブペインを設定
                                ViewModel.ActivePane = targetPane.Value;
                            }
                        }
                    }

                    // ListViewのキャッシュをクリアして、背景色を更新
                    _cachedLeftListView = null;
                    _cachedRightListView = null;
                    _cachedSinglePaneListView = null;
                    _cachedLeftDataGrid = null;
                    _cachedRightDataGrid = null;
                    _cachedSinglePaneDataGrid = null;

                    // UI構築完了後に背景色を更新（IsHomePageが変更された後、ListViewが表示されるまで少し時間がかかる可能性があるため）
                    UpdateListViewBackgroundColorsDelayed();
                }
                // CurrentPathプロパティが変更された場合（ホームタブでドライブをクリックした場合など）
                // ただし、タブ切り替え時の同期処理による変更の場合は、背景色更新をスキップ
                else if (e2.PropertyName == "CurrentPath")
                {
                    // ホームタブの状態でドライブをクリックした場合、そのタブが属するペインをアクティブにする
                    if (ViewModel.IsSplitPaneEnabled && newTab != null && newTab.ViewModel != null)
                    {
                        // CurrentPathが設定されている場合
                        if (!string.IsNullOrEmpty(newTab.ViewModel.CurrentPath))
                        {
                            // タブがどのペインに属しているかを判定
                            int? targetPane = null;
                            if (ViewModel.SelectedLeftPaneTab == newTab)
                            {
                                targetPane = 0;
                            }
                            else if (ViewModel.SelectedRightPaneTab == newTab)
                            {
                                targetPane = 2;
                            }

                            if (targetPane.HasValue)
                            {
                                // アクティブペインを設定
                                ViewModel.ActivePane = targetPane.Value;

                                // IsHomePageがfalseの場合（既にListViewが表示されている場合）、すぐに背景色を更新
                                // ただし、タブ切り替え時の同期処理による変更の場合は、背景色更新をスキップ
                                // （タブのCurrentPathとViewModelのCurrentPathが一致している場合は、同期処理による変更と判断）
                                if (!newTab.ViewModel.IsHomePage && newTab.CurrentPath != newTab.ViewModel.CurrentPath)
                                {
                                    _cachedLeftListView = null;
                                    _cachedRightListView = null;
                                    _cachedSinglePaneListView = null;
                                    UpdateListViewBackgroundColorsDelayed();
                                }
                                // IsHomePageがtrueの場合（ホームタブの状態）、IsHomePageがfalseになるまで待つ
                                // IsHomePageがfalseになったときに背景色が更新される（IsHomePage変更時の処理で対応）
                            }
                        }
                    }
                }
            }
        }

        /// <summary>
        /// ページが読み込まれたときに呼び出されます。
        /// 意図：ビジュアルツリーが構築された後に、DataGrid のドロップ完了コールバック設定・背景色更新・ホームデータ再読込・初期フォーカス・リネーム確定用の購読を行う。
        /// 必要性：XAML がロードされるまでは子要素を検索できないため、Loaded で初回 UI 設定をまとめて実行する。初期化完了は Dispatcher で遅延し、フォーカス移動をそれ以降に有効にする。
        /// </summary>
        private void ExplorerPage_Loaded(object sender, RoutedEventArgs e)
        {
            TagAssignmentsChangeNotifier.TagAssignmentsChanged -= TagAssignmentsChangeNotifier_TagAssignmentsChanged;
            TagAssignmentsChangeNotifier.TagAssignmentsChanged += TagAssignmentsChangeNotifier_TagAssignmentsChanged;
            TagChangeNotifier.TagsChanged -= TagAssignmentsChangeNotifier_TagAssignmentsChanged;
            TagChangeNotifier.TagsChanged += TagAssignmentsChangeNotifier_TagAssignmentsChanged;
            _ = TabTagPresentation.RefreshAsync(ViewModel.Tabs.Concat(ViewModel.LeftPaneTabs).Concat(ViewModel.RightPaneTabs));
            LocalizationHelper.LanguageChanged -= TagLanguageChanged;
            LocalizationHelper.LanguageChanged += TagLanguageChanged;
            CommandBarControl.DataContext = this;
            if (Window.GetWindow(this) is Windows.MainWindow mainWindow)
                mainWindow.AttachTitleBarCommandBar(CommandBarControl);
            // DataGridのドロップ完了後のコールバックを設定（ホバー効果のクリア）
            // TabControl内のDataGridを検索して設定
            SetDropCompleteCallbackForAllDataGrids();
            
            // 初期状態の背景色を更新（UI構築完了後に実行）
            UpdateListViewBackgroundColorsDelayed();

            // 初期の選択タブのViewModelのPropertyChangedイベントを購読（Loaded後に実行）
            SubscribeToSelectedTabViewModel();

            // 起動直後はウィンドウが非アクティブのまま表示されることがあり、
            // Activated イベント依存の更新が走らずホームのドライブ情報が空になる場合がある。
            // そのため、ページロード時にもホーム表示中タブの動的データを再読込しておく。
            Dispatcher.BeginInvoke(
                DispatcherPriority.Background,
                new System.Action(RefreshHomeDataIfNeededOnStartup));

            // 初期化完了を遅延実行（ListViewの表示が完了した後）
            Dispatcher.BeginInvoke(
                DispatcherPriority.Loaded,
                new System.Action(() =>
                {
                    // 初期化完了後、フラグを解除（これ以降はフォーカス移動が有効になる）
                    _isInitializing = false;

                    // 初期表示時に左ペインの最初のアイテムにフォーカスを当てる
                    FocusFirstItemOnInitialLoad();
                }));

            // F2で編集中から抜けたときの処理を登録
            SubscribeToNameCloseEditing();

#if DEBUG
            RouteKeyTracer.AttachRouteByName<DataGrid>(
                this,
                "SplitFileDataGrid",
                Key.F5);
#endif
        }

        private void RefreshHomeDataIfNeededOnStartup()
        {
            try
            {
                if (ViewModel.IsSplitPaneEnabled)
                {
                    RefreshHomeIfNeeded(ViewModel.SelectedLeftPaneTab?.ViewModel);
                    RefreshHomeIfNeeded(ViewModel.SelectedRightPaneTab?.ViewModel);
                }
                else
                {
                    RefreshHomeIfNeeded(ViewModel.SelectedTab?.ViewModel);
                }
            }
            catch
            {
                // 起動処理で例外が出ても UI を落とさない
            }

            static void RefreshHomeIfNeeded(ViewModels.Pages.ExplorerViewModel? vm)
            {
                if (vm?.IsHomePage == true)
                    vm.RefreshHomePageDataOnActivated();
            }
        }

        /// <summary>
        /// ページがアンロードされたときに呼び出されます。
        /// 意図：ナビゲーションでページが切り替わるときに、TagAssignmentsChangeNotifier やウィンドウの Deactivated/Activated・PreviewMouseDown/PreviewKeyDown の購読を解除する。
        /// 必要性：購読を残すと参照が残りメモリリークや二重実行の原因になるため、Unloaded で確実に解除する。
        /// </summary>
        private void ExplorerPage_Unloaded(object sender, RoutedEventArgs e)
        {
            EndBoxSelection();
            if (Window.GetWindow(this) is Windows.MainWindow mainWindow)
                mainWindow.DetachTitleBarCommandBar(CommandBarControl);
            // 通知購読解除（リーク防止）
            TagAssignmentsChangeNotifier.TagAssignmentsChanged -= TagAssignmentsChangeNotifier_TagAssignmentsChanged;

            TagChangeNotifier.TagsChanged -= TagAssignmentsChangeNotifier_TagAssignmentsChanged;

            LocalizationHelper.LanguageChanged -= TagLanguageChanged;

            var _hostWindow = Window.GetWindow(this);
            if (_hostWindow == null) return;

            _hostWindow.Deactivated -= HostWindow_Deactivated;
            _hostWindow.Activated -= HostWindow_Activated;
            _hostWindow.RemoveHandler(UIElement.PreviewMouseDownEvent,
                new MouseButtonEventHandler(HostWindow_PreviewMouseDown));
            _hostWindow.RemoveHandler(UIElement.PreviewKeyDownEvent,
                new KeyEventHandler(HostWindow_PreviewKeyDown));

            _hostWindow = null;
        }

        /// <summary>
        /// ContextMenuType設定を取得します（毎回最新の設定を読み込む）
        /// </summary>
        private Services.ContextMenuType GetContextMenuType()
        {
            return ViewModel.GetContextMenuType();
        }

        /// <summary>
        /// ファイルまたはフォルダーの右クリックメニューを表示します
        /// </summary>
        private void ShowFileContextMenu(string filePath, Window window, Point screenPoint, FrameworkElement? placementTarget = null, ExplorerTab? targetTab = null)
        {
            // アクティブなタブを取得（リフレッシュ用）
            // targetTabが指定されていない場合は、GetActiveTab()またはSelectedTabを使用
            if (targetTab == null)
            {
                targetTab = ViewModel.IsSplitPaneEnabled ? GetActiveTab() : ViewModel.SelectedTab;
            }
            var viewModel = targetTab?.ViewModel;

            if (viewModel != null && viewModel.Items.Any(i => i.FullPath == filePath && i.IsNetworkResource))
            {
                ShowNetworkContextMenu(viewModel, filePath, placementTarget ?? this);
                return;
            }
            if (viewModel?.IsRecycleBinView == true)
            {
                ShowRecycleBinItemContextMenu(window, screenPoint, placementTarget, viewModel, filePath);
                return;
            }

            // リフレッシュ用のコールバック（高速化のため、最小限の処理のみ）
            Action? onClosed = null;
            Action? onMenuItemClicked = null;
            if (viewModel != null)
            {
                // メニューが閉じたときのコールバック（フラグのリセットのみ）
                onClosed = () =>
                {
                    _isShowingContextMenu = false;
                    _previewMouseRightButtonDownHandled = false;
                    _clickedOnEmptyColumnArea = false;
                };
                // メニュー項目がクリックされたときのコールバック
                // FileSystemWatcherが自動的に更新するため、明示的なRefreshは不要
                onMenuItemClicked = () =>
                {
                    // FileSystemWatcherが自動的に更新するため、何もしない
                };
            }
            else
            {
                // ViewModelがない場合でも、フラグをリセットするコールバックを設定
                onClosed = () =>
                {
                    _isShowingContextMenu = false;
                    _previewMouseRightButtonDownHandled = false;
                    _clickedOnEmptyColumnArea = false;
                };
            }

            // FilesContextMenuWrapper内で設定を判定して、適切なメニューを表示する
            try
            {
                // メニューを表示する直前にフラグを設定（既にPreviewMouseRightButtonDownで設定されている場合はスキップ）
                if (!_isShowingContextMenu)
                {
                    _isShowingContextMenu = true;
                }
                
                // 複数選択がある場合はそれを優先（右クリックで「選択中まとめて」操作できるようにする）
                var selectedPaths = viewModel?.SelectedItems != null && viewModel.SelectedItems.Count > 0
                    ? viewModel.SelectedItems
                        .Where(i => i != null && !string.IsNullOrWhiteSpace(i.FullPath))
                        .Select(i => i.FullPath)
                        .ToList()
                    : new List<string>();

                if (selectedPaths.Count == 0 && !string.IsNullOrWhiteSpace(filePath))
                {
                    selectedPaths.Add(filePath);
                }
                else if (!string.IsNullOrWhiteSpace(filePath) && !selectedPaths.Contains(filePath, StringComparer.OrdinalIgnoreCase))
                {
                    selectedPaths.Add(filePath);
                }

                FastExplorer.ShellContextMenu.FilesContextMenuWrapper.ShowContextMenu(
                    selectedPaths.Distinct(StringComparer.OrdinalIgnoreCase).ToArray(),
                    window,
                    (int)screenPoint.X,
                    (int)screenPoint.Y,
                    onClosed,
                    placementTarget,
                    onMenuItemClicked,
                    viewModel,
                    openFolder: path => viewModel?.NavigateToPathCommand.Execute(path),
                    openTab: path => ViewModel.OpenFolderInNewTab(path, targetTab),
                    openWindow: ViewModel.OpenFolderInNewWindow,
                    rename: () => Dispatcher.BeginInvoke(new Action(() =>
                    {
                        var grid = placementTarget as DataGrid ?? VirtualTreeUtil.FindAncestor<DataGrid>(placementTarget);
                        var list = placementTarget as ListView ?? VirtualTreeUtil.FindAncestor<ListView>(placementTarget);
                        if (grid != null && viewModel?.SelectedItem is FileSystemItem item) StartRename(grid, item);
                        else if (list != null) StartRename(list);
                    })));
            }
            catch (Exception)
            {
                // エラーが発生した場合はフラグをリセット
                _isShowingContextMenu = false;
                _previewMouseRightButtonDownHandled = false;
                _clickedOnEmptyColumnArea = false;
                onClosed?.Invoke();
                throw;
            }
        }


        private void ShowRecycleBinItemContextMenu(Window window, Point screenPoint, FrameworkElement? placementTarget, ExplorerViewModel viewModel, string filePath)
        {
            var selectedItems = viewModel.SelectedItems != null && viewModel.SelectedItems.Count > 0
                ? viewModel.SelectedItems.Where(i => i != null).ToList()
                : new List<FileSystemItem>();

            if (selectedItems.Count == 0 && !string.IsNullOrWhiteSpace(filePath))
            {
                var item = viewModel.Items.FirstOrDefault(i => string.Equals(i.FullPath, filePath, StringComparison.OrdinalIgnoreCase));
                if (item != null)
                {
                    selectedItems.Add(item);
                }
            }

            if (selectedItems.Count == 0)
            {
                return;
            }

            _isShowingContextMenu = true;

            var contextMenu = new System.Windows.Controls.ContextMenu();

            var restoreItem = new MenuItem
            {
                Header = LocalizationHelper.GetString("RestoreToOriginalLocation", "元の場所に戻す")
            };
            restoreItem.Click += async (_, __) =>
            {
                await RestoreRecycleBinItemsAsync(selectedItems, viewModel);
            };

            var deleteItem = new MenuItem
            {
                Header = LocalizationHelper.GetString("DeleteFromRecycleBin", "ごみ箱から削除する")
            };
            deleteItem.Click += async (_, __) =>
            {
                await DeleteRecycleBinItemsAsync(selectedItems, viewModel);
            };

            contextMenu.Items.Add(restoreItem);
            contextMenu.Items.Add(deleteItem);
            contextMenu.Closed += (_, __) =>
            {
                _isShowingContextMenu = false;
                _previewMouseRightButtonDownHandled = false;
                _clickedOnEmptyColumnArea = false;
            };

            contextMenu.PlacementTarget = placementTarget ?? window;
            contextMenu.Placement = PlacementMode.AbsolutePoint;
            contextMenu.HorizontalOffset = screenPoint.X;
            contextMenu.VerticalOffset = screenPoint.Y;
            contextMenu.IsOpen = true;
        }

        private async Task RestoreRecycleBinItemsAsync(IReadOnlyList<FileSystemItem> items, ExplorerViewModel viewModel)
        {
            var recycleBinService = App.Services.GetService(typeof(RecycleBinService)) as RecycleBinService;
            if (recycleBinService == null)
                return;

            await ProcessRecycleBinItemsAsync(items, viewModel,
                (path, deletedAt) => Task.Run(() => recycleBinService.RestoreFromRecycleBin(path, deletedAt)));
        }

        private async Task RestoreRecycleBinItemsToAsync(IReadOnlyList<FileSystemItem> items, ExplorerViewModel viewModel, string destinationPath)
        {
            var recycleBinService = App.Services.GetService(typeof(RecycleBinService)) as RecycleBinService;
            var fileSystemService = App.Services.GetService(typeof(FileSystemService)) as FileSystemService;
            if (recycleBinService == null || fileSystemService == null)
                return;

            await ProcessRecycleBinItemsAsync(items, viewModel,
                (path, deletedAt) => Task.Run(() => recycleBinService.RestoreFromRecycleBin(path, deletedAt)),
                async originalPath =>
            {
                var originalDirectory = Path.GetDirectoryName(originalPath);
                if (!string.IsNullOrEmpty(originalDirectory) &&
                    !string.Equals(originalDirectory, destinationPath, StringComparison.OrdinalIgnoreCase))
                {
                    await fileSystemService.MoveItemAsync(originalPath, destinationPath);
                }
            });
        }

        private async Task DeleteRecycleBinItemsAsync(IReadOnlyList<FileSystemItem> items, ExplorerViewModel viewModel)
        {
            var recycleBinService = App.Services.GetService(typeof(RecycleBinService)) as RecycleBinService;
            if (recycleBinService == null)
                return;

            await ProcessRecycleBinItemsAsync(items, viewModel,
                (path, deletedAt) => Task.Run(() => recycleBinService.DeleteFromRecycleBin(path, deletedAt)));
        }

        internal static async Task ProcessRecycleBinItemsAsync(IReadOnlyList<FileSystemItem> items,
            ExplorerViewModel viewModel, Func<string, DateTime?, Task<bool>> operation,
            Func<string, Task>? afterSuccess = null)
        {
            // 一覧の再読み込みで項目が変わっても、削除先と削除世代を変更しない。
            var targets = items.Where(item => item != null).Select(item => (
                Item: item, FullPath: item.FullPath, OriginalPath: item.OriginalPath, DeletedDate: item.DeletedDate,
                Path: string.IsNullOrWhiteSpace(item.FullPath) ? item.OriginalPath : item.FullPath)).ToArray();
            foreach (var target in targets)
            {
                var item = target.Item;
                var originalPath = target.Path;
                if (string.IsNullOrWhiteSpace(originalPath))
                    continue;

                var deletedAt = target.DeletedDate == DateTime.MinValue ? (DateTime?)null : target.DeletedDate;
                if (!await operation(originalPath, deletedAt))
                    continue;

                // 復元後の移動が失敗しても、元の場所への復元は完了している。
                // 同じ表示オブジェクトが別の項目・世代になっていたら、一覧から取り除かない。
                if (item.FullPath == target.FullPath && item.OriginalPath == target.OriginalPath && item.DeletedDate == target.DeletedDate)
                    viewModel.RemoveItemsFromView(new[] { item });
                if (afterSuccess != null)
                    await afterSuccess(originalPath);
            }
        }

        /// <summary>
        /// 空領域のフォルダー右クリックメニューを表示します。
        /// 意図：一覧のアイテム以外（空白部分）を右クリックしたときに、フォルダー用のコンテキストメニュー（貼り付け・新規作成等）を出す。
        /// 必要性：クリック位置が空領域かどうかは呼び出し元で判定済みで、ここでは対象タブの CurrentPath を渡してメニュー表示に必要な情報を揃える。
        /// </summary>
        /// <param name="targetTab">対象タブ</param>
        /// <param name="e">マウスイベント引数</param>
        /// <param name="listView">ListView（DataGrid表示の場合はnull）</param>
        /// <param name="dataGrid">DataGrid（ListView表示の場合はnull）</param>
        private void TryShowEmptyAreaFolderContextMenu(ExplorerTab targetTab, MouseButtonEventArgs e, ListView? listView, DataGrid? dataGrid)
        {
            if (targetTab.ViewModel != null)
                targetTab.ViewModel.SelectedItem = null;

            var path = targetTab.ViewModel?.CurrentPath;
            if (string.IsNullOrEmpty(path))
                path = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
            if (string.IsNullOrEmpty(path))
                return;

            var window = Window.GetWindow(this);
            if (window == null || (listView == null && dataGrid == null))
                return;

            _clickedOnEmptyColumnArea = false;
            var point = e.GetPosition(window);
            var screenPoint = window.PointToScreen(point);
            ShowFolderContextMenu(path, window, screenPoint, targetTab, listView, dataGrid);
        }

        /// <summary>
        /// フォルダーの空領域の右クリックメニューを表示します。
        /// 意図：TryShowEmptyAreaFolderContextMenu から渡されたパス・ウィンドウ・座標を使って、Win11/従来型のコンテキストメニューを実際に表示する。
        /// 必要性：メニュー表示後のフラグリセット（onClosed）や、表示種別の取得（GetContextMenuType）をここでまとめて行う。
        /// </summary>
        private void ShowFolderContextMenu(string folderPath, Window window, Point screenPoint, ExplorerTab targetTab, ListView? listView, DataGrid? dataGrid)
        {
            if (targetTab.ViewModel.IsNetworkContainer)
            {
                ShowNetworkContextMenu(targetTab.ViewModel, null, (FrameworkElement?)listView ?? (FrameworkElement?)dataGrid ?? this);
                return;
            }
            // リフレッシュ用のコールバック（高速化のため、最小限の処理のみ）
            var viewModel = targetTab?.ViewModel;
            Action? onClosed = null;
            Action? onMenuItemClicked = null;
            if (viewModel != null)
            {
                // メニューが閉じたときのコールバック（フラグのリセットのみ）
                onClosed = () =>
                {
                    _isShowingContextMenu = false;
                    _previewMouseRightButtonDownHandled = false;
                    _clickedOnEmptyColumnArea = false;
                };
                // メニュー項目がクリックされたときのコールバック
                // FileSystemWatcherが自動的に更新するため、明示的なRefreshは不要
                onMenuItemClicked = () =>
                {
                    // FileSystemWatcherが自動的に更新するため、何もしない
                };
            }
            else
            {
                // ViewModelがない場合でも、フラグをリセットするコールバックを設定
                onClosed = () =>
                {
                    _isShowingContextMenu = false;
                    _previewMouseRightButtonDownHandled = false;
                    _clickedOnEmptyColumnArea = false;
                };
            }

            // 設定を取得して、どちらのメニューを表示するか判定
            var contextMenuType = GetContextMenuType();
            
            if (contextMenuType == Services.ContextMenuType.Custom)
            {
                // カスタムメニューの場合、ListViewEmptyAreaContextMenuを使用
                try
                {
                    // メニューを表示する直前にフラグを設定
                    _isShowingContextMenu = true;

                    // ListViewEmptyAreaContextMenu は PlacementTarget が ListView のときだけ ListView を保持するため、
                    // Details(DataGrid) から呼ばれても ListView を取得して渡す（リネーム開始のため）
                    ListView? listViewForContextMenu = listView;
                    if (listViewForContextMenu == null)
                    {
                        if (ViewModel.IsSplitPaneEnabled)
                        {
                            var pane = targetTab == ViewModel.SelectedLeftPaneTab ? 0
                                     : targetTab == ViewModel.SelectedRightPaneTab ? 2
                                     : ViewModel.ActivePane;
                            listViewForContextMenu = pane == 0 ? (_cachedLeftListView ?? FindListViewInPane(0))
                                                 : pane == 2 ? (_cachedRightListView ?? FindListViewInPane(2))
                                                 : (_cachedSinglePaneListView ?? FindListViewInSinglePane());
                        }
                        else
                        {
                            listViewForContextMenu = _cachedSinglePaneListView ?? FindListViewInSinglePane();
                        }
                    }
                    
                    var contextMenu = new FastExplorer.ShellContextMenu.ListViewEmptyAreaContextMenu(
                        //refreshCommand: viewModel?.RefreshCommand, // RefreshCommandを渡す
                        addToFavoritesCommand: ViewModel?.AddCurrentPathToFavoritesCommand, // AddCurrentPathToFavoritesCommandを渡す（ExplorerPageViewModelから取得）
                        currentPath: folderPath,
                        explorerViewModel: viewModel, // ExplorerViewModelを渡す（ファイル作成などの操作に使用）
                        sortByColumnAction: (columnName) =>
                        {
                            if (viewModel != null)
                            {
                                viewModel.SortByColumn(columnName);
                            }
                        },
                        setLayoutAction: (layoutName) =>
                        {
                            // レイアウト名をViewModeに変換して設定
                            if (viewModel != null)
                            {
                                var viewMode = layoutName switch
                                {
                                    "Details" => Models.ViewMode.Details,
                                    "List" => Models.ViewMode.List,
                                    "Tiles" => Models.ViewMode.Tiles,
                                    "LargeIcons" => Models.ViewMode.LargeIcons,
                                    "MediumIcons" => Models.ViewMode.MediumIcons,
                                    "SmallIcons" => Models.ViewMode.SmallIcons,
                                    "Content" => Models.ViewMode.Content,
                                    _ => Models.ViewMode.Details
                                };
                                viewModel.ViewMode = viewMode;
                            }
                        },
                        getCurrentViewMode: () => viewModel?.ViewMode ?? Models.ViewMode.Details,
                        startRenameAction: (itemPath, listView) =>
                        {
                            // 新規作成したアイテムの名前変更モードを開始
                            StartRenameForNewItem(itemPath, listView, dataGrid, targetTab);
                        },
                        groupByAction: (groupBy) =>
                        {
                            SetGroupBy(groupBy);
                        },
                        openAction: (path) =>
                        {
                            try
                            {
                                if (System.IO.Directory.Exists(path))
                                {
                                    // フォルダーをエクスプローラーで開く
                                    var processStartInfo = new System.Diagnostics.ProcessStartInfo
                                    {
                                        FileName = path,
                                        UseShellExecute = true,
                                        Verb = "open"
                                    };
                                    System.Diagnostics.Process.Start(processStartInfo);
                                }
                            }
                            catch (Exception)
                            {
                                throw;
                            }
                        },
                        openWithAction: (path) =>
                        {
                            try
                            {
                                if (System.IO.Directory.Exists(path) || System.IO.File.Exists(path))
                                {
                                    // 「アプリを指定して開く」ダイアログを表示
                                    var processStartInfo = new System.Diagnostics.ProcessStartInfo
                                    {
                                        FileName = "rundll32.exe",
                                        Arguments = $"shell32.dll,OpenAs_RunDLL {path}",
                                        UseShellExecute = true
                                    };
                                    System.Diagnostics.Process.Start(processStartInfo);
                                }
                            }
                            catch (Exception)
                            {
                                throw;
                            }
                        },
                        showPropertiesAction: async (path) =>
                        {
                            try
                            {
                                if (await Task.Run(() => System.IO.Directory.Exists(path) || System.IO.File.Exists(path)))
                                {
                                    // プロパティダイアログを表示
                                    var propertiesDialog = await FastExplorer.Views.Windows.PropertiesDialog.CreateAsync(path);
                                    if (!window.IsLoaded) return;
                                    propertiesDialog.Owner = window;
                                    propertiesDialog.ShowDialog();
                                }
                            }
                            catch (Exception)
                            {
                                throw;
                            }
                        });
                    
                    // PlacementTargetはListViewを優先（ListViewEmptyAreaContextMenuがListViewを保持できるように）
                    contextMenu.PlacementTarget = listViewForContextMenu as System.Windows.UIElement ?? listView as System.Windows.UIElement ?? dataGrid as System.Windows.UIElement;
                    contextMenu.Placement = PlacementMode.MousePoint;
                    contextMenu.IsOpen = true;
                    
                    contextMenu.Closed += (s, e) =>
                    {
                        _isShowingContextMenu = false;
                        _previewMouseRightButtonDownHandled = false;
                        _clickedOnEmptyColumnArea = false;
                        onClosed?.Invoke();
                    };
                }
                catch (Exception)
                {
                    // エラーが発生した場合はフラグをリセット
                    _isShowingContextMenu = false;
                    _previewMouseRightButtonDownHandled = false;
                    _clickedOnEmptyColumnArea = false;
                    onClosed?.Invoke();
                    throw;
                }
            }
            else
            {
                // OS標準またはテーマカラー適用のメニューを表示
                // 背景メニューを表示するため、ShowBackgroundContextMenuを使用
                try
                {
                    // メニューを表示する直前にフラグを設定
                    _isShowingContextMenu = true;

                    // OS標準の「新規作成」はシェル側で完結するため、作成されたアイテムを検出してリネーム開始する
                    // - メニュー表示直前のディレクトリ内容をスナップショット
                    // - メニュー項目が実行された場合のみ、閉じた後に差分を見て新規1件を検出
                    var beforeEntries = SnapshotDirectoryEntries(folderPath);
                    var menuInvoked = false;

                    // リネーム対象のビュー（DetailsはDataGrid、その他はListView）を取得
                    ListView? listViewForRename = listView;
                    DataGrid? dataGridForRename = dataGrid;
                    if (dataGridForRename == null && (targetTab?.ViewModel?.ViewMode ?? Models.ViewMode.Details) == Models.ViewMode.Details)
                    {
                        if (ViewModel.IsSplitPaneEnabled)
                        {
                            var pane = targetTab == ViewModel.SelectedLeftPaneTab ? 0
                                     : targetTab == ViewModel.SelectedRightPaneTab ? 2
                                     : ViewModel.ActivePane;
                            dataGridForRename = pane == 0 ? (_cachedLeftDataGrid ?? FindDataGridInPane(0))
                                             : pane == 2 ? (_cachedRightDataGrid ?? FindDataGridInPane(2))
                                             : (_cachedSinglePaneDataGrid ?? FindDataGridInSinglePane());
                        }
                        else
                        {
                            dataGridForRename = _cachedSinglePaneDataGrid ?? FindDataGridInSinglePane();
                        }
                    }
                    if (listViewForRename == null)
                    {
                        if (ViewModel.IsSplitPaneEnabled)
                        {
                            var pane = targetTab == ViewModel.SelectedLeftPaneTab ? 0
                                     : targetTab == ViewModel.SelectedRightPaneTab ? 2
                                     : ViewModel.ActivePane;
                            listViewForRename = pane == 0 ? (_cachedLeftListView ?? FindListViewInPane(0))
                                           : pane == 2 ? (_cachedRightListView ?? FindListViewInPane(2))
                                           : (_cachedSinglePaneListView ?? FindListViewInSinglePane());
                        }
                        else
                        {
                            listViewForRename = _cachedSinglePaneListView ?? FindListViewInSinglePane();
                        }
                    }

                    // 既存のonClosed/onMenuItemClickedをラップ
                    Action? wrappedOnClosed = null;
                    wrappedOnClosed = () =>
                    {
                        // まず既存のクローズ処理を実行（フラグ等）
                        onClosed?.Invoke();

                        if (!menuInvoked)
                            return;

                        TryStartRenameForShellCreatedItem(folderPath, beforeEntries, listViewForRename, dataGridForRename, targetTab);
                    };

                    Action? wrappedOnMenuItemClicked = () =>
                    {
                        menuInvoked = true;
                        onMenuItemClicked?.Invoke();
                    };
                    
                    FastExplorer.ShellContextMenu.FilesContextMenuWrapper.ShowBackgroundContextMenu(
                        folderPath,
                        window,
                        (int)screenPoint.X,
                        (int)screenPoint.Y,
                        wrappedOnClosed,
                        listView,
                        wrappedOnMenuItemClicked);
                }
                catch (Exception)
                {
                    // エラーが発生した場合はフラグをリセット
                    _isShowingContextMenu = false;
                    _previewMouseRightButtonDownHandled = false;
                    _clickedOnEmptyColumnArea = false;
                    onClosed?.Invoke();
                    throw;
                }
            }
        }

        private static HashSet<string> SnapshotDirectoryEntries(string folderPath)
        {
            try
            {
                if (string.IsNullOrEmpty(folderPath) || !System.IO.Directory.Exists(folderPath))
                    return new HashSet<string>(StringComparer.OrdinalIgnoreCase);

                return System.IO.Directory.EnumerateFileSystemEntries(folderPath)
                    .ToHashSet(StringComparer.OrdinalIgnoreCase);
            }
            catch
            {
                return new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            }
        }

        private void TryStartRenameForShellCreatedItem(
            string folderPath,
            HashSet<string> beforeEntries,
            ListView? listView,
            DataGrid? dataGrid,
            ExplorerTab? targetTab)
        {
            if (string.IsNullOrEmpty(folderPath) || targetTab?.ViewModel == null)
                return;

            var dispatcher = Application.Current?.Dispatcher ?? Dispatcher.CurrentDispatcher;
            var timer = new System.Windows.Threading.DispatcherTimer(System.Windows.Threading.DispatcherPriority.Background, dispatcher)
            {
                Interval = TimeSpan.FromMilliseconds(120)
            };

            var remaining = 25; // 約3秒
            timer.Tick += (s, e) =>
            {
                if (remaining-- <= 0)
                {
                    timer.Stop();
                    return;
                }

                List<string> currentEntries;
                try
                {
                    currentEntries = System.IO.Directory.EnumerateFileSystemEntries(folderPath).ToList();
                }
                catch
                {
                    return;
                }

                var added = currentEntries
                    .Where(p => !beforeEntries.Contains(p))
                    .ToList();

                // 新規作成（GenerateUniqueName等）で複数増えた場合は特定できないのでスキップ
                if (added.Count != 1)
                    return;

                var newPath = added[0];
                if (!System.IO.File.Exists(newPath) && !System.IO.Directory.Exists(newPath))
                    return;

                timer.Stop();

                // 既存の新規作成リネーム経路へ（Items反映・コンテナ生成待ち込み）
                StartRenameForNewItem(newPath, listView, dataGrid, targetTab);
            };

            timer.Start();
        }

        private void SubscribeToNameCloseEditing()
        {
            var _hostWindow = Window.GetWindow(this);
            if (_hostWindow == null) return;
            _hostWindow.Deactivated += HostWindow_Deactivated;
            _hostWindow.Activated += HostWindow_Activated;
            // 重要：Handled済みの入力も拾えるように AddHandler を使う
            _hostWindow.AddHandler(UIElement.PreviewMouseDownEvent,
                new MouseButtonEventHandler(HostWindow_PreviewMouseDown), true);
            _hostWindow.AddHandler(UIElement.PreviewKeyDownEvent,
                new KeyEventHandler(HostWindow_PreviewKeyDown), true);
        }

        /// <summary>
        /// “クリックで編集を閉じる” 本体（TextBox以外をクリックしたらCommit）。
        /// 意図：リネーム等の編集中に一覧の別の場所や余白をクリックしたら編集を確定して閉じる。TextBox 内クリックは除外し、フォーカス中の DataGrid の編集を Commit する。
        /// 必要性：Handled 済みの入力も拾うため AddHandler(..., true) で購読している。同じ DataGrid 内の余白クリックでも確定させるため、「外クリック」判定は行わない。
        /// </summary>
        private void HostWindow_PreviewMouseDown(object sender, MouseButtonEventArgs e)
        {
            // クリック元
            var source = e.OriginalSource as DependencyObject;

            // 編集中の TextBox をクリックしたなら閉じない（入力できなくなる）
            if (source is TextBox) return;
            if (VirtualTreeUtil.FindAncestor<TextBox>(source) != null) return;

            // 今フォーカスされてる DataGrid を拾う（SplitPane両対応）
            var focusedGrid = VirtualTreeUtil.FindAncestor<DataGrid>(
                Keyboard.FocusedElement as DependencyObject);

            if (focusedGrid == null) return;

            // ここがポイント：同じ DataGrid の余白クリックでも確定させたいので
            // “外をクリックしたか” 判定はしない。とにかく TextBox以外クリックで確定。
            CommitEditIfOpen(focusedGrid);
        }

        private void HostWindow_PreviewKeyDown(object sender, KeyEventArgs e)
        {
            if (!e.Handled && TryReopenClosedTabShortcut(e.Key, Keyboard.Modifiers))
            {
                e.Handled = true;
                return;
            }
            if (e.Key == Key.Enter && Keyboard.FocusedElement is TextBox tb &&
                string.Equals(tb.Name, "FileNameTextBox", StringComparison.Ordinal))
            {
                var grid = VirtualTreeUtil.FindAncestor<DataGrid>(tb) ?? GetFocusedDataGrid();
                if (grid != null)
                {
                    CommitEditIfOpen(grid);
                    if (grid.CurrentCell.Item is FileSystemItem currentItem)
                    {
                        RestoreRenameItemFocus(grid, currentItem);
                    }
                    else
                    {
                        grid.Focus();
                        Keyboard.Focus(grid);
                    }
                    e.Handled = true;
                    return;
                }
            }

            if (e.Key == Key.Back && Keyboard.Modifiers == ModifierKeys.None)
            {
                // Enterでフォルダー遷移した直後など、フォーカスがWindowにある場合の救済
                if (Keyboard.FocusedElement is Window)
                {
                    ExplorerTab? targetTab;
                    if (ViewModel.IsSplitPaneEnabled)
                    {
                        targetTab = ViewModel.ActivePane == 2
                            ? ViewModel.SelectedRightPaneTab
                            : ViewModel.SelectedLeftPaneTab;
                    }
                    else
                    {
                        targetTab = ViewModel.SelectedTab;
                    }

                    targetTab ??= GetActiveTab() ?? ViewModel.SelectedTab;
                    if (targetTab?.ViewModel != null)
                    {
                        targetTab.ViewModel.NavigateToParentCommand.Execute(null);
                        e.Handled = true;
                        return;
                    }
                }
            }

            if (e.Key != Key.Down && e.Key != Key.Up)
                return;

            if (Keyboard.FocusedElement is not Window)
                return;

            if (TryRecoverDataGridNavigationFromWindow(e.Key))
            {
                e.Handled = true;
            }
        }

        private bool TryReopenClosedTabShortcut(Key key, ModifierKeys modifiers)
        {
            if (key != Key.T || modifiers != (ModifierKeys.Control | ModifierKeys.Shift)) return false;
            if (ViewModel.ReopenClosedTabCommand.CanExecute(null)) ViewModel.ReopenClosedTabCommand.Execute(null);
            // Consume even an empty history so Ctrl+T's tag editor cannot handle this chord.
            return true;
        }

        /// <summary>
        /// “デスクトップ等でアプリが非アクティブになった” を拾ってCommit
        /// </summary>
        private void HostWindow_Deactivated(object? sender, EventArgs e)
        {
            EndBoxSelection();
            var focusedGrid = VirtualTreeUtil.FindAncestor<DataGrid>(
                Keyboard.FocusedElement as DependencyObject);

            if (focusedGrid != null)
                CommitEditIfOpen(focusedGrid);

            if (ViewModel.SelectedTab?.ViewModel?.IsRecycleBinView == true)
            {
                _pendingRecycleBinRefresh = true;
            }
        }

        /// <summary>
        /// ドロップでフォーカスが戻ったタイミングでごみ箱を再読込します。
        /// </summary>
        private void HostWindow_Activated(object? sender, EventArgs e)
        {
            if (!_pendingRecycleBinRefresh)
                return;

            _pendingRecycleBinRefresh = false;
            var refreshTab = ViewModel.SelectedTab ?? GetActiveTab();
            _ = RefreshRecycleBinAfterDragAsync(refreshTab);
        }

        #endregion

        #region ViewModel変更ハンドラー

        /// <summary>
        /// ViewModelのプロパティが変更されたときに呼び出されます
        /// </summary>
        private void ViewModel_PropertyChanged(object? sender, System.ComponentModel.PropertyChangedEventArgs e)
        {
            // プロパティ名をキャッシュ（高速化）
            var propertyName = e.PropertyName;
            if (propertyName == nameof(ExplorerPageViewModel.TabDisplayMode) || propertyName == nameof(ExplorerPageViewModel.IsSplitPaneEnabled))
                PaneTabDrop.ClearAll();
            if (propertyName == nameof(ExplorerPageViewModel.TabDisplayMode))
            {
                ReleaseMouseCapture();
                _draggedTab = null;
                _draggedTabItem = null;
                _isTabDragging = false;
            }
            else if (propertyName == nameof(ExplorerPageViewModel.ActivePane))
            {
                // ActivePaneが変更された場合、ListViewのキャッシュをクリアして、背景色を更新
                // キャッシュをクリアすることで、確実に最新のListViewを取得できるようにする
                _cachedLeftListView = null;
                _cachedRightListView = null;
                _cachedSinglePaneListView = null;

                // UIスレッドで背景色を更新
                // Dispatcher.BeginInvokeを使用して、UI更新後に確実に実行されるようにする
                Dispatcher.BeginInvoke(new System.Action(() =>
                {
                    UpdateListViewBackgroundColors();
                }), DispatcherPriority.Loaded);

                // さらに、Render優先度でも実行（ListViewが表示された後に確実に更新されるようにする）
                Dispatcher.BeginInvoke(new System.Action(() =>
                {
                    UpdateListViewBackgroundColors();
                }), DispatcherPriority.Render);
            }
            else if (propertyName == nameof(ExplorerPageViewModel.IsSplitPaneEnabled))
            {
                // 分割ペインの有効/無効が変更された場合はキャッシュをクリア
                _cachedLeftListView = null;
                _cachedRightListView = null;
                _cachedSinglePaneListView = null;
                _cachedLeftTabControl = null;
                _cachedRightTabControl = null;
                _cachedSingleTabControl = null;
                // ペインキャッシュもクリア（UI構造が変わるため）
                _paneCache.Clear();
                // UI構築完了後に背景色を更新（分割ペイン切り替え時）
                Dispatcher.BeginInvoke(new System.Action(() =>
                {
                    UpdateListViewBackgroundColors();
                }), DispatcherPriority.Loaded);
            }
        }

        #endregion

        #region 背景色管理

        /// <summary>
        /// ListViewの背景色を遅延更新します（複数の優先度で実行して確実に更新）
        /// </summary>
        private void UpdateListViewBackgroundColorsDelayed()
        {
            // Loaded優先度で実行
            Dispatcher.BeginInvoke(new System.Action(() =>
            {
                _cachedLeftListView = null;
                _cachedRightListView = null;
                _cachedSinglePaneListView = null;
                _cachedLeftDataGrid = null;
                _cachedRightDataGrid = null;
                _cachedSinglePaneDataGrid = null;
                UpdateListViewBackgroundColors();
            }), DispatcherPriority.Loaded);

            // Render優先度でも実行（ListViewが表示された後に確実に更新されるようにする）
            Dispatcher.BeginInvoke(new System.Action(() =>
            {
                UpdateListViewBackgroundColors();
            }), DispatcherPriority.Render);
        }

        /// <summary>
        /// 左右のペインのListViewの背景色を更新します
        /// </summary>
        private void UpdateListViewBackgroundColors()
        {
            // 現在のテーマを確認（ダークモードかどうか）
            var isDark = ApplicationThemeManager.GetAppTheme() == ApplicationTheme.Dark;

            // WindowSettingsServiceをキャッシュ（パフォーマンス向上）
            if (_cachedWindowSettingsService == null)
            {
                _cachedWindowSettingsService = App.Services.GetService(typeof(WindowSettingsService)) as WindowSettingsService;
            }

            // 現在のテーマカラーを取得
            string? currentThemeColorCode = null;
            string? currentSecondaryColorCode = null;
            string? currentThirdColorCode = null;
            if (_cachedWindowSettingsService != null)
            {
                var settings = _cachedWindowSettingsService.GetSettings();
                currentThemeColorCode = settings.ThemeColorCode;
                currentSecondaryColorCode = settings.ThemeSecondaryColorCode;
                currentThirdColorCode = settings.ThemeThirdColorCode;
            }

            // テーマまたはテーマカラーが変更された場合、または初期表示時のみ背景色のキャッシュをクリア
            // 左右のリストビューをクリックしてフォーカスが移動しただけではキャッシュをクリアしない
            // これにより、テーマカラーが消える問題を防ぐ
            bool themeChanged = _lastCachedIsDark == null || _lastCachedIsDark.Value != isDark;
            bool themeColorChanged = _lastCachedThemeColorCode != currentThemeColorCode ||
                                     _lastCachedSecondaryColorCode != currentSecondaryColorCode ||
                                     _lastCachedThirdColorCode != currentThirdColorCode;

            if (themeChanged || themeColorChanged)
            {
                _lastCachedIsDark = isDark;
                _lastCachedThemeColorCode = currentThemeColorCode;
                _lastCachedSecondaryColorCode = currentSecondaryColorCode;
                _lastCachedThirdColorCode = currentThirdColorCode;
                _cachedFocusedBackground = null;
                _cachedUnfocusedBackground = null;
                _cachedControlFillColorDefaultBrush = null;
                _cachedUnfocusedPaneBackgroundBrush = null;
            }

            // フォーカスがないペインの背景色を取得（最適化：キャッシュを活用）
            // キャッシュが既に存在する場合は再計算をスキップ（パフォーマンス向上＆テーマカラー消失防止）
            if (_cachedUnfocusedBackground == null)
            {
                try
                {
                    if (isDark)
                    {
                        // ダークモードの場合は、ダークモード用の標準カラーを優先
                        var unfocusedPaneColor = Color.FromRgb(0x2D, 0x2D, 0x30); // #2D2D30
                        var unfocusedPaneBrush = new SolidColorBrush(unfocusedPaneColor);
                        unfocusedPaneBrush.Freeze();
                        _cachedUnfocusedBackground = unfocusedPaneBrush;
                    }
                    else
                    {
                        // ライトモードの場合は、ThirdColorCodeから取得
                        if (_cachedWindowSettingsService != null)
                        {
                            var settings = _cachedWindowSettingsService.GetSettings();
                            var thirdColorCode = settings.ThemeThirdColorCode;
                            if (!string.IsNullOrEmpty(thirdColorCode))
                            {
                                // ThirdColorCodeが設定されている場合はそれを使用
                                var thirdColor = FastColorConverter.ParseHexColor(thirdColorCode);
                                var thirdColorBrush = new SolidColorBrush(thirdColor);
                                thirdColorBrush.Freeze();
                                _cachedUnfocusedBackground = thirdColorBrush;
                            }
                            else
                            {
                                // ThirdColorCodeが設定されていない場合はUnfocusedPaneBackgroundBrushリソースを使用（キャッシュを活用）
                                if (_cachedUnfocusedPaneBackgroundBrush == null)
                                {
                                    _cachedUnfocusedPaneBackgroundBrush = FindResource("UnfocusedPaneBackgroundBrush") as Brush;
                                }
                                _cachedUnfocusedBackground = _cachedUnfocusedPaneBackgroundBrush ??
                                    CreateDefaultUnfocusedBrush();
                            }
                        }
                        else
                        {
                            // WindowSettingsServiceが取得できない場合はUnfocusedPaneBackgroundBrushリソースを使用（キャッシュを活用）
                            if (_cachedUnfocusedPaneBackgroundBrush == null)
                            {
                                _cachedUnfocusedPaneBackgroundBrush = FindResource("UnfocusedPaneBackgroundBrush") as Brush;
                            }
                            _cachedUnfocusedBackground = _cachedUnfocusedPaneBackgroundBrush ??
                                CreateDefaultUnfocusedBrush();
                        }
                    }
                }
                catch
                {
                    // エラーが発生した場合はデフォルト値を使用
                    _cachedUnfocusedBackground = CreateDefaultUnfocusedBrush();
                }
            }

            // フォーカスがあるペインの背景色を取得（最適化：キャッシュを活用）
            // キャッシュが既に存在する場合は再計算をスキップ（パフォーマンス向上＆テーマカラー消失防止）
            if (_cachedFocusedBackground == null)
            {
                try
                {
                    if (isDark)
                    {
                        // ダークモードの場合は、ダークモード用の標準カラーを優先
                        var focusedPaneColor = Color.FromRgb(0x25, 0x25, 0x26); // #252526
                        var focusedPaneBrush = new SolidColorBrush(focusedPaneColor);
                        focusedPaneBrush.Freeze();
                        _cachedFocusedBackground = focusedPaneBrush;
                    }
                    else
                    {
                        // ライトモードの場合は、SecondaryColorCodeから取得
                        if (_cachedWindowSettingsService != null)
                        {
                            var settings = _cachedWindowSettingsService.GetSettings();
                            var secondaryColorCode = settings.ThemeSecondaryColorCode;
                            if (!string.IsNullOrEmpty(secondaryColorCode))
                            {
                                // SecondaryColorCodeが設定されている場合はそれを使用
                                var secondaryColor = FastColorConverter.ParseHexColor(secondaryColorCode);
                                var secondaryColorBrush = new SolidColorBrush(secondaryColor);
                                secondaryColorBrush.Freeze();
                                _cachedFocusedBackground = secondaryColorBrush;
                            }
                            else
                            {
                                // SecondaryColorCodeが設定されていない場合はControlFillColorDefaultBrushリソースを使用（キャッシュを活用）
                                if (_cachedControlFillColorDefaultBrush == null)
                                {
                                    _cachedControlFillColorDefaultBrush = FindResource("ControlFillColorDefaultBrush") as Brush;
                                }
                                _cachedFocusedBackground = _cachedControlFillColorDefaultBrush ??
                                    CreateDefaultFocusedBrush();
                            }
                        }
                        else
                        {
                            // WindowSettingsServiceが取得できない場合はControlFillColorDefaultBrushリソースを使用（キャッシュを活用）
                            if (_cachedControlFillColorDefaultBrush == null)
                            {
                                _cachedControlFillColorDefaultBrush = FindResource("ControlFillColorDefaultBrush") as Brush;
                            }
                            _cachedFocusedBackground = _cachedControlFillColorDefaultBrush ??
                                CreateDefaultFocusedBrush();
                        }
                    }
                }
                catch
                {
                    // エラーが発生した場合はデフォルト値を使用
                    _cachedFocusedBackground = CreateDefaultFocusedBrush();
                }
            }

            // ViewModelプロパティをキャッシュ（パフォーマンス向上）
            var viewModel = ViewModel;
            var isSplitPaneEnabled = viewModel.IsSplitPaneEnabled;

            if (isSplitPaneEnabled)
            {
                // 分割ペインモードの場合
                // ListViewの参照を取得またはキャッシュから取得（最適化：一度だけ検索）
                // キャッシュがnullの場合は再検索（IsHomePageが変更された後など）
                if (_cachedLeftListView == null)
                {
                    _cachedLeftListView = FindListViewInPane(0);
                }
                if (_cachedRightListView == null)
                {
                    _cachedRightListView = FindListViewInPane(2);
                }

                // 背景色を更新
                // ActivePaneが-1（未設定）の場合は、左ペインをフォーカスあり（SecondaryColorCode）、右ペインをフォーカスなし（ThirdColorCode）にする
                var activePane = viewModel.ActivePane;
                if (activePane == -1)
                {
                    // 起動時や分割直後など、ActivePaneが未設定の場合は左ペインをフォーカスありにする
                    activePane = 0;
                }

                // 背景色を事前に決定（条件分岐を削減、nullチェックも含める）
                // アクティブなペインには薄い色（_cachedFocusedBackground）、非アクティブなペインには濃い色（_cachedUnfocusedBackground）を設定
                var leftBackground = activePane == 0 ? _cachedFocusedBackground : _cachedUnfocusedBackground;
                var rightBackground = activePane == 2 ? _cachedFocusedBackground : _cachedUnfocusedBackground;

                // 左ペインの背景色を更新
                if (_cachedLeftListView == null)
                {
                    _cachedLeftListView = FindListViewInPane(0);
                }
                if (_cachedLeftListView != null && leftBackground != null)
                {
                    _cachedLeftListView.Background = leftBackground;
                }

                // 左ペインのDataGridの背景色を更新
                if (_cachedLeftDataGrid == null)
                {
                    _cachedLeftDataGrid = FindDataGridInPane(0);
                }
                if (_cachedLeftDataGrid != null && leftBackground != null)
                {
                    _cachedLeftDataGrid.Background = leftBackground;
                }

                // 右ペインの背景色を更新
                if (_cachedRightListView == null)
                {
                    _cachedRightListView = FindListViewInPane(2);
                }
                if (_cachedRightListView != null && rightBackground != null)
                {
                    _cachedRightListView.Background = rightBackground;
                }

                // 右ペインのDataGridの背景色を更新
                if (_cachedRightDataGrid == null)
                {
                    _cachedRightDataGrid = FindDataGridInPane(2);
                }
                if (_cachedRightDataGrid != null && rightBackground != null)
                {
                    _cachedRightDataGrid.Background = rightBackground;
                }

                // 分割ペインモードの場合、ホームページScrollViewerの背景色も更新
                // 左ペインと右ペインのそれぞれでホームページScrollViewerを検索
                UpdateHomePageScrollViewerBackground(0, leftBackground);
                UpdateHomePageScrollViewerBackground(2, rightBackground);
            }
            else
            {
                // 単一ペインモードの場合、ListViewの背景色をSecondaryColorCodeに設定
                // キャッシュから取得（高速化）
                if (_cachedSinglePaneListView == null)
                {
                    _cachedSinglePaneListView = FindListViewInSinglePane();
                }

                // 背景色がnullでない場合、強制的に設定（キャッシュが古い可能性があるため）
                if (_cachedSinglePaneListView != null && _cachedFocusedBackground != null)
                {
                    _cachedSinglePaneListView.Background = _cachedFocusedBackground;
                }
                else if (_cachedSinglePaneListView == null && _cachedFocusedBackground != null)
                {
                    // ListViewが見つからない場合は、再検索を試みる
                    _cachedSinglePaneListView = FindListViewInSinglePane();
                    if (_cachedSinglePaneListView != null)
                    {
                        _cachedSinglePaneListView.Background = _cachedFocusedBackground;
                    }
                }

                // 単一ペインモードの場合、DataGridの背景色も更新
                if (_cachedSinglePaneDataGrid == null)
                {
                    _cachedSinglePaneDataGrid = FindDataGridInSinglePane();
                }
                if (_cachedSinglePaneDataGrid != null && _cachedFocusedBackground != null)
                {
                    _cachedSinglePaneDataGrid.Background = _cachedFocusedBackground;
                }
                else if (_cachedSinglePaneDataGrid == null && _cachedFocusedBackground != null)
                {
                    // DataGridが見つからない場合は、再検索を試みる
                    _cachedSinglePaneDataGrid = FindDataGridInSinglePane();
                    if (_cachedSinglePaneDataGrid != null)
                    {
                        _cachedSinglePaneDataGrid.Background = _cachedFocusedBackground;
                    }
                }

                // 単一ペインモードの場合、ホームページScrollViewerの背景色も更新
                // SinglePaneHomePageScrollViewerはDataTemplate内にあるため、ビジュアルツリーを走査して検索
                var singlePaneTabControl = _cachedSingleTabControl ?? FindChild<TabControl>(this, null);
                if (singlePaneTabControl != null && _cachedSingleTabControl == null)
                {
                    _cachedSingleTabControl = singlePaneTabControl;
                }
                if (singlePaneTabControl != null)
                {
                    var singlePaneHomePageScrollViewer = FindHomePageScrollViewerInTabControl(singlePaneTabControl);
                    if (singlePaneHomePageScrollViewer != null && _cachedFocusedBackground != null && singlePaneHomePageScrollViewer.Background != _cachedFocusedBackground)
                    {
                        singlePaneHomePageScrollViewer.Background = _cachedFocusedBackground;
                    }
                }
            }
        }

        /// <summary>
        /// 指定されたペインのホームページScrollViewerの背景色を更新します。
        /// 意図：アクティブタブの背景色（_cachedFocusedBackground）を、ホームタブ表示時の ScrollViewer にも反映し、見た目を統一する。
        /// 必要性：ホームページは DataTemplate 内にあるためビジュアルツリーで ScrollViewer を検索し、見つかれば背景を設定する。
        /// </summary>
        /// <param name="paneIndex">ペインのインデックス（0=左ペイン、2=右ペイン）</param>
        /// <param name="background">設定する背景色</param>
        private void UpdateHomePageScrollViewerBackground(int paneIndex, Brush? background)
        {
            if (background == null)
                return;

            try
            {
                // 指定されたペインのTabControlを取得
                TabControl? tabControl = null;
                if (paneIndex == 0)
                {
                    tabControl = _cachedLeftTabControl ?? FindTabControlInPane(0);
                    if (tabControl != null && _cachedLeftTabControl == null)
                    {
                        _cachedLeftTabControl = tabControl;
                    }
                }
                else if (paneIndex == 2)
                {
                    tabControl = _cachedRightTabControl ?? FindTabControlInPane(2);
                    if (tabControl != null && _cachedRightTabControl == null)
                    {
                        _cachedRightTabControl = tabControl;
                    }
                }

                if (tabControl == null)
                    return;

                // TabControl内のホームページScrollViewerを検索
                var scrollViewer = FindHomePageScrollViewerInTabControl(tabControl);
                if (scrollViewer != null && scrollViewer.Background != background)
                {
                    scrollViewer.Background = background;
                }
            }
            catch
            {
                // エラーが発生した場合は無視
            }
        }

        #endregion

        #region ホームページ関連

        /// <summary>
        /// TabControl内のホームページScrollViewerを検索します。
        /// 意図：ホームタブのコンテンツは DataTemplate で生成されるため、実行時にビジュアルツリーを走査して ScrollViewer を探す。
        /// 必要性：背景色の更新等で ScrollViewer を指定する必要があるが、名前で FindName できないため再帰検索で取得する。
        /// </summary>
        /// <param name="tabControl">検索対象のTabControl</param>
        /// <returns>ホームページScrollViewer、見つからない場合はnull</returns>
        private System.Windows.Controls.ScrollViewer? FindHomePageScrollViewerInTabControl(TabControl tabControl)
        {
            // ビジュアルツリーを走査してScrollViewerを検索
            for (int i = 0; i < VisualTreeHelper.GetChildrenCount(tabControl); i++)
            {
                var child = VisualTreeHelper.GetChild(tabControl, i);
                var scrollViewer = FindHomePageScrollViewerRecursive(child as DependencyObject);
                if (scrollViewer != null)
                    return scrollViewer;
            }
            return null;
        }

        /// <summary>
        /// 再帰的にホームページScrollViewerを検索します
        /// </summary>
        /// <param name="element">検索開始要素</param>
        /// <returns>ホームページScrollViewer、見つからない場合はnull</returns>
        private System.Windows.Controls.ScrollViewer? FindHomePageScrollViewerRecursive(DependencyObject? element)
        {
            if (element == null)
                return null;

            // ScrollViewerを確認
            if (element is System.Windows.Controls.ScrollViewer scrollViewer)
            {
                // VisibilityがIsHomePageにバインドされているScrollViewerを探す
                // または、名前がSinglePaneHomePageScrollViewerまたはSplitPaneHomePageScrollViewerのScrollViewerを探す
                if (scrollViewer.Name == "SinglePaneHomePageScrollViewer" ||
                    scrollViewer.Name == "SplitPaneHomePageScrollViewer" ||
                    (scrollViewer.Visibility == System.Windows.Visibility.Visible &&
                     BindingOperations.GetBinding(scrollViewer, System.Windows.UIElement.VisibilityProperty) != null))
                {
                    return scrollViewer;
                }
            }

            // 子要素を再帰的に検索
            for (int i = 0; i < VisualTreeHelper.GetChildrenCount(element); i++)
            {
                var child = VisualTreeHelper.GetChild(element, i);
                var result = FindHomePageScrollViewerRecursive(child);
                if (result != null)
                    return result;
            }

            return null;
        }

        /// <summary>
        /// 指定されたペインのTabControlを検索します（キャッシュ付き）
        /// </summary>
        /// <param name="pane">ペイン番号（0=左、2=右）</param>
        /// <returns>TabControl、見つからない場合はnull</returns>
        private TabControl? FindTabControlInPane(int pane)
        {
            // キャッシュを確認
            if (pane == 0)
            {
                if (_cachedLeftTabControl != null)
                {
                    return _cachedLeftTabControl;
                }
            }
            else if (pane == 2)
            {
                if (_cachedRightTabControl != null)
                {
                    return _cachedRightTabControl;
                }
            }

            // キャッシュにない場合は検索
            // 分割ペインのTabControlを検索（Grid.Columnで判定）
            var tabControl = FindChild<TabControl>(this, tc =>
            {
                var column = Grid.GetColumn(tc);
                return column == pane;
            });

            // キャッシュに保存
            if (pane == 0)
            {
                _cachedLeftTabControl = tabControl;
            }
            else if (pane == 2)
            {
                _cachedRightTabControl = tabControl;
            }

            return tabControl;
        }

        /// <summary>
        /// 単一ペインモードのListViewを検索します（キャッシュ付き）。
        /// 意図：フォーカス設定・リネーム開始・コンテキストメニュー等で「現在のタブの ListView」を取得するため。ビジュアルツリーを名前や型で走査する。
        /// 必要性：DataTemplate や TabControl 内にあるため FindName で取れない。初回は走査し、見つかったら _cachedSinglePaneListView にキャッシュして再検索を避ける。
        /// </summary>
        /// <returns>ListView、見つからない場合はnull</returns>
        private ListView? FindListViewInSinglePane()
        {
            // キャッシュを確認
            if (_cachedSinglePaneListView != null)
            {
                return _cachedSinglePaneListView;
            }

            // TabControlのキャッシュを確認
            TabControl? tabControl = _cachedSingleTabControl;
            if (tabControl == null)
            {
                // 通常モードのTabControlを検索
                tabControl = FindChild<TabControl>(this, tc =>
                {
                    // 分割ペインのTabControlではないことを確認（Grid.Columnが設定されていない）
                    var column = Grid.GetColumn(tc);
                    return column == 0 && !ViewModel.IsSplitPaneEnabled; // 通常モードのTabControl
                });

                if (tabControl == null)
                {
                    // より広範囲に検索（Grid.Columnが設定されていないTabControlを探す）
                    tabControl = FindChild<TabControl>(this, null);
                    if (tabControl != null)
                    {
                        // 分割ペインのTabControlでないことを確認
                        var column = Grid.GetColumn(tabControl);
                        if (column != 0 && column != 2)
                        {
                            _cachedSingleTabControl = tabControl;
                        }
                        else
                        {
                            tabControl = null;
                        }
                    }
                }
                else
                {
                    _cachedSingleTabControl = tabControl;
                }
            }

            if (tabControl == null)
                return null;

            // TabControl内のListViewを検索
            var listView = FindChild<ListView>(tabControl, null);
            _cachedSinglePaneListView = listView;
            return listView;
        }

        /// <summary>
        /// 指定されたペイン内のListViewを検索します（キャッシュ付き）。
        /// 意図：分割ペイン時、左(0)または右(2)ペインの ListView を取得する。用途は FindListViewInSinglePane と同様で、フォーカス・リネーム・メニュー表示など。
        /// 必要性：ペインごとに _cachedLeftListView / _cachedRightListView を持ち、初回のみビジュアルツリーを走査してキャッシュする。
        /// </summary>
        /// <param name="pane">ペイン番号（0=左、2=右）</param>
        /// <returns>ListView、見つからない場合はnull</returns>
        private ListView? FindListViewInPane(int pane)
        {
            // キャッシュを確認
            TabControl? tabControl = null;
            if (pane == 0)
            {
                if (_cachedLeftTabControl != null)
                {
                    tabControl = _cachedLeftTabControl;
                }
                else if (_cachedLeftListView != null)
                {
                    // ListViewから親のTabControlを取得（キャッシュ）
                    var parent = VisualTreeHelper.GetParent(_cachedLeftListView);
                    while (parent != null && !(parent is TabControl))
                    {
                        parent = VisualTreeHelper.GetParent(parent);
                    }
                    if (parent is TabControl tc)
                    {
                        _cachedLeftTabControl = tc;
                        tabControl = tc;
                    }
                }
            }
            else if (pane == 2)
            {
                if (_cachedRightTabControl != null)
                {
                    tabControl = _cachedRightTabControl;
                }
                else if (_cachedRightListView != null)
                {
                    // ListViewから親のTabControlを取得（キャッシュ）
                    var parent = VisualTreeHelper.GetParent(_cachedRightListView);
                    while (parent != null && !(parent is TabControl))
                    {
                        parent = VisualTreeHelper.GetParent(parent);
                    }
                    if (parent is TabControl tc)
                    {
                        _cachedRightTabControl = tc;
                        tabControl = tc;
                    }
                }
            }

            // キャッシュにない場合は検索
            if (tabControl == null)
            {
                // 分割ペインのTabControlを検索（Grid.Columnで判定）
                tabControl = FindChild<TabControl>(this, tc =>
                {
                    var column = Grid.GetColumn(tc);
                    return column == pane;
                });

                // キャッシュに保存
                if (pane == 0)
                {
                    _cachedLeftTabControl = tabControl;
                }
                else if (pane == 2)
                {
                    _cachedRightTabControl = tabControl;
                }
            }

            if (tabControl == null)
                return null;

            // TabControl内のListViewを検索（キャッシュを確認）
            if (pane == 0 && _cachedLeftListView != null)
            {
                return _cachedLeftListView;
            }
            if (pane == 2 && _cachedRightListView != null)
            {
                return _cachedRightListView;
            }

            var listView = FindChild<ListView>(tabControl, null);

            // キャッシュに保存
            if (pane == 0)
            {
                _cachedLeftListView = listView;
            }
            else if (pane == 2)
            {
                _cachedRightListView = listView;
            }

            return listView;
        }

        /// <summary>
        /// 単一ペインモードでDataGridを検索します（キャッシュ付き）。
        /// 意図：Details 表示時の一覧は DataGrid で、リネーム・選択・列幅調整・ドラッグ等で参照する。ListView と同様にテンプレート内のため実行時に検索する。
        /// 必要性：見つかったら _cachedSinglePaneDataGrid にキャッシュし、同じフレーム内の複数参照でツリー走査を繰り返さないようにする。
        /// </summary>
        /// <returns>DataGrid、見つからない場合はnull</returns>
        private DataGrid? FindDataGridInSinglePane()
        {
            // キャッシュを確認
            if (_cachedSinglePaneDataGrid != null)
            {
                return _cachedSinglePaneDataGrid;
            }

            // TabControlのキャッシュを確認
            TabControl? tabControl = _cachedSingleTabControl;
            if (tabControl == null)
            {
                // 通常モードのTabControlを検索
                tabControl = FindChild<TabControl>(this, tc =>
                {
                    // 分割ペインのTabControlではないことを確認（Grid.Columnが設定されていない）
                    var column = Grid.GetColumn(tc);
                    return column == 0 && !ViewModel.IsSplitPaneEnabled; // 通常モードのTabControl
                });

                if (tabControl == null)
                {
                    // より広範囲に検索（Grid.Columnが設定されていないTabControlを探す）
                    tabControl = FindChild<TabControl>(this, null);
                    if (tabControl != null)
                    {
                        // 分割ペインのTabControlでないことを確認
                        var column = Grid.GetColumn(tabControl);
                        if (column != 0 && column != 2)
                        {
                            _cachedSingleTabControl = tabControl;
                        }
                        else
                        {
                            tabControl = null;
                        }
                    }
                }
                else
                {
                    _cachedSingleTabControl = tabControl;
                }
            }

            if (tabControl == null)
                return null;

            // TabControl内のDataGridを検索
            var dataGrid = FindChild<DataGrid>(tabControl, null);
            _cachedSinglePaneDataGrid = dataGrid;
            return dataGrid;
        }

        /// <summary>
        /// 指定されたペイン内のDataGridを検索します（キャッシュ付き）。
        /// 意図：分割ペイン時の Details 表示で、左(0)または右(2)ペインの DataGrid を取得する。FindDataGridInSinglePane の分割版。
        /// 必要性：_cachedLeftDataGrid / _cachedRightDataGrid でキャッシュし、ペイン切り替えやタブ切り替え後に再検索する必要がある場合はキャッシュをクリアする。
        /// </summary>
        /// <param name="pane">ペイン番号（0=左、2=右）</param>
        /// <returns>DataGrid、見つからない場合はnull</returns>
        private DataGrid? FindDataGridInPane(int pane)
        {
            // キャッシュを確認
            TabControl? tabControl = null;
            if (pane == 0)
            {
                if (_cachedLeftTabControl != null)
                {
                    tabControl = _cachedLeftTabControl;
                }
                else if (_cachedLeftDataGrid != null)
                {
                    // DataGridから親のTabControlを取得（キャッシュ）
                    var parent = VisualTreeHelper.GetParent(_cachedLeftDataGrid);
                    while (parent != null && !(parent is TabControl))
                    {
                        parent = VisualTreeHelper.GetParent(parent);
                    }
                    if (parent is TabControl tc)
                    {
                        _cachedLeftTabControl = tc;
                        tabControl = tc;
                    }
                }
            }
            else if (pane == 2)
            {
                if (_cachedRightTabControl != null)
                {
                    tabControl = _cachedRightTabControl;
                }
                else if (_cachedRightDataGrid != null)
                {
                    // DataGridから親のTabControlを取得（キャッシュ）
                    var parent = VisualTreeHelper.GetParent(_cachedRightDataGrid);
                    while (parent != null && !(parent is TabControl))
                    {
                        parent = VisualTreeHelper.GetParent(parent);
                    }
                    if (parent is TabControl tc)
                    {
                        _cachedRightTabControl = tc;
                        tabControl = tc;
                    }
                }
            }

            // キャッシュにない場合は検索
            if (tabControl == null)
            {
                // 分割ペインのTabControlを検索（Grid.Columnで判定）
                tabControl = FindChild<TabControl>(this, tc =>
                {
                    var column = Grid.GetColumn(tc);
                    return column == pane;
                });

                // キャッシュに保存
                if (pane == 0)
                {
                    _cachedLeftTabControl = tabControl;
                }
                else if (pane == 2)
                {
                    _cachedRightTabControl = tabControl;
                }
            }

            if (tabControl == null)
                return null;

            // TabControl内のDataGridを検索（キャッシュを確認）
            if (pane == 0 && _cachedLeftDataGrid != null)
            {
                return _cachedLeftDataGrid;
            }
            if (pane == 2 && _cachedRightDataGrid != null)
            {
                return _cachedRightDataGrid;
            }

            var dataGrid = FindChild<DataGrid>(tabControl, null);

            // キャッシュに保存
            if (pane == 0)
            {
                _cachedLeftDataGrid = dataGrid;
            }
            else if (pane == 2)
            {
                _cachedRightDataGrid = dataGrid;
            }

            return dataGrid;
        }

        #endregion

        #region ビジュアルツリー検索

        /// <summary>
        /// 指定された型の子要素を検索します（最適化版：最大深度制限付き）
        /// </summary>
        private T? FindChild<T>(DependencyObject parent, Func<T, bool>? predicate) where T : DependencyObject
        {
            if (parent == null)
                return null;

            return FindChildInternal<T>(parent, predicate, 0, 20); // 最大20階層まで
        }

        /// <summary>
        /// 指定された型の子要素を検索します（内部実装、最大深度制限付き）
        /// </summary>
        private T? FindChildInternal<T>(DependencyObject parent, Func<T, bool>? predicate, int depth, int maxDepth) where T : DependencyObject
        {
            if (parent == null || depth >= maxDepth)
                return null;

            // 子要素の数を一度だけ取得してキャッシュ（パフォーマンス向上）
            var childrenCount = VisualTreeHelper.GetChildrenCount(parent);
            for (int i = 0; i < childrenCount; i++)
            {
                var child = VisualTreeHelper.GetChild(parent, i);

                if (child is T t && (predicate == null || predicate(t)))
                {
                    return t;
                }

                var result = FindChildInternal<T>(child, predicate, depth + 1, maxDepth);
                if (result != null)
                    return result;
            }

            return null;
        }

        /// <summary>
        /// デフォルトのフォーカスなし背景ブラシを作成します
        /// </summary>
        private static Brush CreateDefaultUnfocusedBrush()
        {
            var brush = new SolidColorBrush(Color.FromRgb(0xFE, 0xEB, 0xEB));
            brush.Freeze();
            return brush;
        }

        /// <summary>
        /// デフォルトのフォーカスあり背景ブラシを作成します
        /// </summary>
        private static Brush CreateDefaultFocusedBrush()
        {
            var brush = new SolidColorBrush(Color.FromArgb(30, 128, 128, 128)); // 薄いグレー
            brush.Freeze();
            return brush;
        }

        /// <summary>
        /// アドレスバーでキーが押されたときに呼び出されます
        /// </summary>
        /// <param name="sender">イベントの送信元</param>
        /// <param name="e">キーイベント引数</param>
        private void AddressBar_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.Enter)
            {
                var textBox = sender as TextBox;
                if (textBox != null && ViewModel.SelectedTab != null)
                {
                    ViewModel.SelectedTab.ViewModel.NavigateToPathCommand.Execute(textBox.Text);
                }
            }
        }

        /// <summary>
        /// パス編集ボタンがクリックされたときに呼び出されます
        /// </summary>
        /// <param name="sender">イベントの送信元</param>
        /// <param name="e">ルーティングイベント引数</param>
        private void EditPathButton_Click(object sender, RoutedEventArgs e)
        {
            if (sender is FrameworkElement element && element.Parent is Grid grid)
                BeginPathEditing(grid);
        }

        private void Breadcrumb_EditPathRequested(object sender, RoutedEventArgs e)
        {
            var current = sender as DependencyObject;
            while (current != null)
            {
                if (current is Grid grid && grid.Children.OfType<TextBox>().Any(t => IsPathTextBox(t)))
                {
                    BeginPathEditing(grid);
                    return;
                }
                current = GetParentDependencyObject(current);
            }
        }

        private sealed class PathEditState
        {
            public bool Composing;
            public bool Committing;
            public int Version;
        }
        private readonly System.Runtime.CompilerServices.ConditionalWeakTable<TextBox, PathEditState> _pathEditStates = new();

        private PathEditState GetPathEditState(TextBox text) => _pathEditStates.GetValue(text, editor =>
        {
            var state = new PathEditState();
            TextCompositionManager.AddPreviewTextInputStartHandler(editor, (_, _) => state.Composing = true);
            TextCompositionManager.AddPreviewTextInputHandler(editor, (_, _) => state.Composing = false);
            return state;
        });

        private static bool CanEditBreadcrumbPath(ExplorerTab tab) =>
            !tab.ViewModel.IsTagView && !tab.ViewModel.CurrentPath.StartsWith("tag:", StringComparison.OrdinalIgnoreCase);

        private void BeginPathEditing(Grid grid)
        {
            var text = grid.Children.OfType<TextBox>().FirstOrDefault(IsPathTextBox);
            var viewer = grid.Children.OfType<ScrollViewer>().FirstOrDefault();
            var tab = grid.DataContext as ExplorerTab;
            if (text == null || viewer == null || tab == null || !CanEditBreadcrumbPath(tab)) return;
            var state = GetPathEditState(text);
            if (state.Committing) return;
            if (text.Visibility != Visibility.Visible)
            {
                ++state.Version;
                state.Composing = false;
                text.Tag = tab;
                text.SetCurrentValue(TextBox.TextProperty, tab.ViewModel.CurrentPath);
            }
            viewer.Visibility = Visibility.Collapsed;
            text.Visibility = Visibility.Visible;
            text.Focus();
            text.SelectAll();
        }

        private bool TryBeginPathEditingShortcut(Key key, ModifierKeys modifiers)
        {
            if (!(key == Key.L && modifiers == ModifierKeys.Control || key == Key.D && modifiers == ModifierKeys.Alt)) return false;
            var focusedEditor = FindPathTextBoxes(this).FirstOrDefault(t => t.IsKeyboardFocusWithin);
            if (focusedEditor?.Parent is Grid editing) { BeginPathEditing(editing); return true; }
            int pane = GetPaneForElement(Keyboard.FocusedElement as FrameworkElement);
            if (pane != 0 && pane != 2) pane = ViewModel.ActivePane;
            var tab = !ViewModel.IsSplitPaneEnabled ? ViewModel.SelectedTab : pane == 2 ? ViewModel.SelectedRightPaneTab : ViewModel.SelectedLeftPaneTab;
            var text = FindPathTextBoxes(this).FirstOrDefault(t => t.IsLoaded && (t.Parent as Grid)?.DataContext == tab);
            if (text?.Parent is not Grid grid) return false;
            BeginPathEditing(grid);
            return true;
        }

        private async void PathTextBox_KeyDown(object sender, KeyEventArgs e)
        {
            if (sender is not TextBox textBox || e.Handled) return;
            var state = GetPathEditState(textBox);
            // IME's conversion Enter belongs to text composition, not path navigation.
            if (e.Key == Key.ImeProcessed || state.Composing)
            {
                if (e.Key == Key.Escape) state.Composing = false;
                return;
            }
            if (e.Key == Key.Escape)
            {
                e.Handled = true;
                HidePathTextBox(textBox);
                return;
            }
            if (e.Key != Key.Enter) return;
            e.Handled = true;
            if (state.Committing) return;
            var targetTab = textBox.Tag as ExplorerTab ?? (textBox.Parent as Grid)?.DataContext as ExplorerTab;
            if (targetTab == null || !ViewModel.Tabs.Concat(ViewModel.LeftPaneTabs).Concat(ViewModel.RightPaneTabs).Contains(targetTab)) return;
            if (!CanEditBreadcrumbPath(targetTab)) { HidePathTextBox(textBox); return; }
            // OneWay is intentional: typing must not change CurrentPath before successful navigation.
            var pathToNavigate = textBox.Text;
            int version = state.Version;
            state.Committing = true;
            try
            {
                bool success = await targetTab.ViewModel.TryNavigateToPathAsync(pathToNavigate);
                if (version != state.Version || !textBox.IsLoaded) return;
                if (success)
                {
                    HidePathTextBox(textBox);
                    var actual = ViewModel.Tabs.Concat(ViewModel.LeftPaneTabs).Concat(ViewModel.RightPaneTabs)
                        .FirstOrDefault(t => t.ViewModel == targetTab.ViewModel.LastNavigationDestination) ?? targetTab;
                    actual.IsItemsLoaded = true;
                    await Dispatcher.InvokeAsync(() => FocusFileListFirstItem(actual), DispatcherPriority.Loaded);
                }
                else
                {
                    if (!targetTab.ViewModel.NavigationErrorReported)
                    {
                        var dialog = new MessageBox
                        {
                            Title = LocalizationHelper.GetString("Error") ?? "Error",
                            Content = string.Format(LocalizationHelper.GetString("PathNotFoundError") ?? "The specified path was not found.\n{0}", pathToNavigate),
                            PrimaryButtonText = "OK"
                        };
                        await dialog.ShowCenteredAsync();
                    }
                    if (version == state.Version && textBox.IsLoaded)
                    {
                        textBox.SetCurrentValue(TextBox.TextProperty, pathToNavigate);
                        textBox.Focus();
                        textBox.SelectAll();
                    }
                }
            }
            finally { state.Committing = false; }
        }
        /// <summary>
        /// パステキストボックスがフォーカスを失ったときに呼び出されます
        /// </summary>
        /// <param name="sender">イベントの送信元</param>
        /// <param name="e">ルーティングイベント引数</param>
        private void PathTextBox_LostFocus(object sender, RoutedEventArgs e)
        {
            var textBox = sender as TextBox;
            if (textBox != null && !GetPathEditState(textBox).Committing && !GetPathEditState(textBox).Composing)
            {
                HidePathTextBox(textBox);
            }
        }

        /// <summary>
        /// パステキストボックスを非表示にして、パンくずリストを表示します
        /// </summary>
        /// <param name="textBox">テキストボックス</param>
        private void HidePathTextBox(TextBox textBox)
        {
            var parentGrid = textBox.Parent as System.Windows.Controls.Grid;
            if (parentGrid == null)
                return;

            // ScrollViewerを探す
            System.Windows.Controls.ScrollViewer? scrollViewer = null;

            foreach (System.Windows.UIElement child in parentGrid.Children)
            {
                if (child is System.Windows.Controls.ScrollViewer viewer)
                {
                    scrollViewer = viewer;
                    break;
                }
            }

            if (scrollViewer != null)
            {
                ++GetPathEditState(textBox).Version;
                GetPathEditState(textBox).Composing = false;
                if (textBox.Tag is ExplorerTab tab) textBox.SetCurrentValue(TextBox.TextProperty, tab.CurrentPath);
                textBox.Tag = null;
                textBox.Visibility = System.Windows.Visibility.Collapsed;
                scrollViewer.Visibility = System.Windows.Visibility.Visible;
            }
        }

        /// <summary>
        /// 指定の要素がPathTextBoxまたはPathTextBoxNormalかどうかを判定します
        /// </summary>
        private static bool IsPathTextBox(DependencyObject? element)
        {
            return element is TextBox tb && (tb.Name == "PathTextBox" || tb.Name == "PathTextBoxNormal");
        }

        /// <summary>
        /// Visual/ContentElementの違いを吸収して親要素を取得します
        /// </summary>
        private static DependencyObject? GetParentDependencyObject(DependencyObject child)
        {
            if (child is Visual || child is System.Windows.Media.Media3D.Visual3D)
            {
                return VisualTreeHelper.GetParent(child);
            }

            if (child is FrameworkContentElement frameworkContentElement)
            {
                return frameworkContentElement.Parent ?? frameworkContentElement.TemplatedParent;
            }

            return LogicalTreeHelper.GetParent(child);
        }

        /// <summary>
        /// ページ内でPathTextBox外をクリックしたときに呼び出されます。
        /// フォーカスアウト時に確実にパンくずリストに戻すためのフォールバックです。
        /// </summary>
        private void ExplorerPage_PreviewMouseDown(object sender, MouseButtonEventArgs e)
        {
            // クリックがPathTextBoxまたはその子要素の上かどうかを確認
            var source = e.OriginalSource as DependencyObject;
            while (source != null)
            {
                if (IsPathTextBox(source))
                    return; // PathTextBox上をクリックした場合は何もしない
                source = GetParentDependencyObject(source);
            }

            // PathTextBox外をクリックした場合、表示中のすべてのPathTextBoxを隠す
            HideAllVisiblePathTextBoxes();
        }

        /// <summary>
        /// 表示中のすべてのPathTextBoxを隠してパンくずリストに戻します
        /// </summary>
        private void HideAllVisiblePathTextBoxes()
        {
            foreach (var textBox in FindPathTextBoxes(this))
            {
                if (textBox.Visibility == System.Windows.Visibility.Visible && !GetPathEditState(textBox).Committing)
                {
                    HidePathTextBox(textBox);
                }
            }
        }

        /// <summary>
        /// ビジュアルツリーからPathTextBox/PathTextBoxNormalをすべて検索します
        /// </summary>
        private static IEnumerable<TextBox> FindPathTextBoxes(DependencyObject parent)
        {
            var childrenCount = VisualTreeHelper.GetChildrenCount(parent);
            for (int i = 0; i < childrenCount; i++)
            {
                var child = VisualTreeHelper.GetChild(parent, i);
                if (IsPathTextBox(child))
                {
                    yield return (TextBox)child;
                }
                foreach (var nested in FindPathTextBoxes(child))
                {
                    yield return nested;
                }
            }
        }

        #endregion

        #region ListViewイベントハンドラー

        /// <summary>
        /// DataGrid で 2 列目以降をダブルクリックしたときに親フォルダーへ移動する（トンネリングで先に処理）
        /// </summary>
        private void ListView_PreviewMouseDoubleClick(object sender, MouseButtonEventArgs e)
        {
            if (e.ChangedButton != MouseButton.Left || e.Handled) return;
            // Handle background double clicks before focus, selection and capture handlers.
            if (sender is ItemsControl view && BoxSelectionHitTest.IsEmptyArea(view,
                e.OriginalSource as DependencyObject, e.GetPosition(view)))
            {
                ListView_MouseDoubleClick(sender, e);
                return;
            }
            var dataGrid = sender as DataGrid;
            if (dataGrid == null)
                return;

            // クリックされたセルを取得（OriginalSource から親方向に DataGridCell を探す）
            DataGridCell? cell = null;
            if (e.OriginalSource is DependencyObject source)
            {
                var current = source;
                while (current != null && current != dataGrid)
                {
                    if (current is DataGridCell c)
                    {
                        cell = c;
                        break;
                    }
                    current = VisualTreeHelper.GetParent(current);
                }
            }
            if (cell?.Column == null)
                return;
            // 表示順で 2 列目以降（DisplayIndex >= 1）なら親へ移動
            if (cell.Column.DisplayIndex < 1)
                return;

            var targetTab = GetTabForDataGrid(dataGrid);
            if (targetTab == null)
                return;

            targetTab.ViewModel.NavigateToParentDirectoryCommand.Execute(null);
            e.Handled = true;
        }

        /// <summary>
        /// リストビューでマウスがダブルクリックされたときに呼び出されます
        /// </summary>
        /// <param name="sender">イベントの送信元</param>
        /// <param name="e">マウスボタンイベント引数</param>
        private void ListView_MouseDoubleClick(object sender, MouseButtonEventArgs e)
        {
            // Preview で既に処理済み（2 列目以降で親へ移動した）場合は何もしない
            if (e.Handled)
                return;

            // リネームをキャンセル
            if (_isRenaming)
            {
                CancelRename();
            }

            // リネーム直後（600ms以内）のダブルクリックは無視
            if ((DateTime.Now - _renameCompletedTime).TotalMilliseconds < 600)
            {
                e.Handled = true;
                return;
            }

            var listView = sender as ListView;
            var dataGrid = sender as DataGrid;
            if (listView == null && dataGrid == null)
                return;

            var control = listView as DependencyObject ?? dataGrid as DependencyObject;
            if (control == null)
                return;

            ExplorerTab? targetTab = null;

            if (ViewModel.IsSplitPaneEnabled)
            {
                // 分割ペインモードの場合、クリックされたコントロールがどのペインに属しているかを判定
                var pane = GetPaneForElement(control as FrameworkElement);
                if (pane == 0)
                {
                    // 左ペイン
                    targetTab = ViewModel.SelectedLeftPaneTab;
                    // ActivePaneを更新
                    ViewModel.ActivePane = 0;
                }
                else if (pane == 2)
                {
                    // 右ペイン
                    targetTab = ViewModel.SelectedRightPaneTab;
                    // ActivePaneを更新
                    ViewModel.ActivePane = 2;
                }
                else
                {
                    // 判定できない場合は、GetActiveTab()を使用
                    targetTab = GetActiveTab();
                }
            }
            else
            {
                // 通常モード
                targetTab = ViewModel.SelectedTab;
            }

            if (targetTab == null)
                return;

            // クリックされた位置がListViewItemまたはDataGridRow上かどうかを確認（ビジュアルツリー走査を最適化）
            ListViewItem? clickedItem = null;
            DataGridRow? clickedRow = null;
            if (e.OriginalSource is DependencyObject source)
            {
                DependencyObject? current = source;
                while (current != null && current != listView && current != dataGrid)
                {
                    // 型チェックを一度に実行（パフォーマンス向上）
                    if (current is System.Windows.Controls.GridViewColumnHeader || current is System.Windows.Controls.Primitives.DataGridColumnHeader)
                    {
                        // ヘッダー上でクリックされた場合は処理しない
                        e.Handled = true;
                        return;
                    }
                    if (current is ListViewItem item)
                    {
                        // ListViewItem上でクリックされた場合は処理を続行
                        clickedItem = item;
                        break;
                    }
                    if (current is DataGridRow row)
                    {
                        // DataGridRow上でクリックされた場合は処理を続行
                        clickedRow = row;
                        break;
                    }
                    current = VisualTreeHelper.GetParent(current);
                }
            }

            // DataGrid の「右端余白（列の合計幅より右）」をダブルクリックした場合は、
            // 行上であってもアイテムを開かずに親フォルダーへ移動する（Explorer 互換）
            if (dataGrid != null && IsRightEmptyArea(dataGrid, e))
            {
                targetTab.ViewModel.NavigateToParentDirectoryCommand.Execute(null);
                e.Handled = true;
                return;
            }

            // クリックされたアイテムを取得
            var clickedDataItem = clickedItem?.DataContext as Models.FileSystemItem ?? clickedRow?.DataContext as Models.FileSystemItem;
            
            // Navigate from the hit target, not a selection retained after command focus restoration.
            // Empty space always goes to the parent, even when a file or folder is selected.
            if (clickedDataItem == null)
            {
                targetTab.ViewModel.NavigateToParentDirectoryCommand.Execute(null);
                e.Handled = true;
                return;
            }

            // ディレクトリの場合は、新しいディレクトリに移動した後にスクロール位置を0に戻す
            if (clickedDataItem.IsDirectory)
            {
                targetTab.ViewModel.NavigateToItemCommand.Execute(clickedDataItem);

                // 少し遅延してからスクロール位置を0に戻す（ItemsSourceが更新されるのを待つ）
                Dispatcher.BeginInvoke(new System.Action(() =>
                {
                    if (listView != null)
                    {
                        var scrollViewer = GetScrollViewer(listView);
                        if (scrollViewer != null)
                        {
                            scrollViewer.ScrollToTop();
                        }
                    }
                }), DispatcherPriority.Loaded);
            }
            else
            {
                // ファイルの場合は、ファイルを開く
                targetTab.ViewModel.NavigateToItemCommand.Execute(clickedDataItem);
            }

            // DataGrid / ListView の既定のダブルクリック挙動へ渡さない
            e.Handled = true;
        }

        /// <summary>
        /// DependencyObjectからScrollViewerを取得します（キャッシュ付き）
        /// </summary>
        /// <param name="element">要素</param>
        /// <returns>ScrollViewer、見つからない場合はnull</returns>
        private System.Windows.Controls.ScrollViewer? GetScrollViewer(DependencyObject element)
        {
            if (element == null)
                return null;

            // ListViewの場合はキャッシュを確認
            ListView? listView = null;
            if (element is ListView lv)
            {
                listView = lv;
                if (_scrollViewerCache.TryGetValue(listView, out var cached))
                {
                    return cached;
                }
            }

            if (element is System.Windows.Controls.ScrollViewer scrollViewer)
            {
                // ListViewの場合はキャッシュに保存
                if (listView != null)
                {
                    _scrollViewerCache[listView] = scrollViewer;
                }
                return scrollViewer;
            }

            // 子要素の数を一度だけ取得してキャッシュ（パフォーマンス向上）
            var childrenCount = VisualTreeHelper.GetChildrenCount(element);
            for (int i = 0; i < childrenCount; i++)
            {
                var child = VisualTreeHelper.GetChild(element, i);
                var result = GetScrollViewer(child);
                if (result != null)
                {
                    // ListViewの場合はキャッシュに保存
                    if (listView != null)
                    {
                        _scrollViewerCache[listView] = result;
                    }
                    return result;
                }
            }

            // ListViewの場合はnullをキャッシュに保存（再走査を避ける）
            if (listView != null)
            {
                _scrollViewerCache[listView] = null;
            }

            return null;
        }

        /// <summary>
        /// リストビューでフォーカスが取得されたときに呼び出されます
        /// </summary>
        /// <param name="sender">イベントの送信元</param>
        /// <param name="e">ルーティングイベント引数</param>
        private void ListView_GotFocus(object sender, RoutedEventArgs e)
        {
            if (!ViewModel.IsSplitPaneEnabled)
                return;

            var dataGrid = sender as DataGrid;
            if (dataGrid != null)
            {
                // フォーカスが取得されたListViewがどのペインに属しているかを判定
                var pane = GetPaneForElement(dataGrid);
                if (pane == 0 || pane == 2)
                {
                    // ViewModelのActivePaneプロパティを更新（これによりPropertyChangedが発火し、背景色が更新される）
                    var previousActivePane = ViewModel.ActivePane;
                    ViewModel.ActivePane = pane;

                    // ActivePaneが変更されなかった場合（既に同じ値の場合）、手動で背景色を更新
                    if (previousActivePane == pane)
                    {
                        _cachedLeftListView = null;
                        _cachedRightListView = null;
                        _cachedSinglePaneListView = null;
                        _cachedLeftDataGrid = null;
                        _cachedRightDataGrid = null;
                        _cachedSinglePaneDataGrid = null;
                        UpdateListViewBackgroundColorsDelayed();
                    }
                }
            }

            var listView = sender as ListView;
            if (listView != null)
            {
                // フォーカスが取得されたListViewがどのペインに属しているかを判定
                var pane = GetPaneForElement(listView);
                if (pane == 0 || pane == 2)
                {
                    // ViewModelのActivePaneプロパティを更新（これによりPropertyChangedが発火し、背景色が更新される）
                    var previousActivePane = ViewModel.ActivePane;
                    ViewModel.ActivePane = pane;

                    // ActivePaneが変更されなかった場合（既に同じ値の場合）、手動で背景色を更新
                    if (previousActivePane == pane)
                    {
                        _cachedLeftListView = null;
                        _cachedRightListView = null;
                        _cachedSinglePaneListView = null;
                        _cachedLeftDataGrid = null;
                        _cachedRightDataGrid = null;
                        _cachedSinglePaneDataGrid = null;
                        UpdateListViewBackgroundColorsDelayed();
                    }
                }
            }
        }

        /// <summary>
        /// リストビューでマウスボタンが押される前に呼び出されます（Previewイベント）
        /// </summary>
        /// <param name="sender">イベントの送信元</param>
        /// <param name="e">マウスボタンイベント引数</param>
        private void ListView_PreviewMouseDown(object sender, MouseButtonEventArgs e)
        {
            // コンテキストメニューが表示中の場合は処理しない（メニューが閉じるのを防ぐため）
            if (_isShowingContextMenu)
            {
                return;
            }

            if (!ViewModel.IsSplitPaneEnabled)
                return;

            var dataGrid = sender as DataGrid;
            if (dataGrid != null)
            {
                // クリックされたListViewがどのペインに属しているかを判定
                var pane = GetPaneForElement(dataGrid);
                if (pane == 0 || pane == 2)
                {
                    // ViewModelのActivePaneプロパティを更新（これによりPropertyChangedが発火し、背景色が更新される）
                    var previousActivePane = ViewModel.ActivePane;
                    ViewModel.ActivePane = pane;

                    // ActivePaneが変更されなかった場合（既に同じ値の場合）、手動で背景色を更新
                    if (previousActivePane == pane)
                    {
                        _cachedLeftListView = null;
                        _cachedRightListView = null;
                        _cachedSinglePaneListView = null;
                        _cachedLeftDataGrid = null;
                        _cachedRightDataGrid = null;
                        _cachedSinglePaneDataGrid = null;
                        UpdateListViewBackgroundColorsDelayed();
                    }
                }
            }

            var listView = sender as ListView;
            if (listView != null)
            {
                // クリックされたListViewがどのペインに属しているかを判定
                var pane = GetPaneForElement(listView);
                if (pane == 0 || pane == 2)
                {
                    // ViewModelのActivePaneプロパティを更新（これによりPropertyChangedが発火し、背景色が更新される）
                    var previousActivePane = ViewModel.ActivePane;
                    ViewModel.ActivePane = pane;

                    // ActivePaneが変更されなかった場合（既に同じ値の場合）、手動で背景色を更新
                    if (previousActivePane == pane)
                    {
                        _cachedLeftListView = null;
                        _cachedRightListView = null;
                        _cachedSinglePaneListView = null;
                        _cachedLeftDataGrid = null;
                        _cachedRightDataGrid = null;
                        _cachedSinglePaneDataGrid = null;
                        UpdateListViewBackgroundColorsDelayed();
                    }
                }
            }
        }

        /// <summary>
        /// ホームページ（ScrollViewer）の余白がクリックされたときに、該当ペインをアクティブにします。
        /// </summary>
        private void HomePageScrollViewer_PreviewMouseDown(object sender, MouseButtonEventArgs e)
        {
            // コンテキストメニューが表示中の場合は処理しない（メニューが閉じるのを防ぐため）
            if (_isShowingContextMenu)
                return;

            // 単一ペインでは ActivePane の概念がないため、分割ペイン時のみ処理
            if (!ViewModel.IsSplitPaneEnabled)
                return;

            if (sender is not FrameworkElement element)
                return;

            var pane = GetPaneForElement(element);
            if (pane != 0 && pane != 2)
                return;

            // ViewModelのActivePaneプロパティを更新（これによりPropertyChangedが発火し、背景色が更新される）
            var previousActivePane = ViewModel.ActivePane;
            ViewModel.ActivePane = pane;

            // ActivePaneが変更されなかった場合（既に同じ値の場合）、手動で背景色を更新
            if (previousActivePane == pane)
            {
                _cachedLeftListView = null;
                _cachedRightListView = null;
                _cachedSinglePaneListView = null;
                _cachedLeftDataGrid = null;
                _cachedRightDataGrid = null;
                _cachedSinglePaneDataGrid = null;
                UpdateListViewBackgroundColorsDelayed();
            }
        }

        /// <summary>
        /// UserControlレベルでキーが押されたときに呼び出されます（キー処理はすべてここ）
        /// 
        /// WPF のキーイベントは この順番で流れます
        /// ① PreviewKeyDown（トンネル）
        ///    Window
        ///      ↓
        ///    Page  ← ★ここ（ExplorerPage_PreviewKeyDown）
        ///      ↓
        ///    DataGrid
        ///      ↓
        ///    DataGridRow / Cell / TextBox
        /// 
        /// ② KeyDown（バブル）
        ///    TextBox
        ///      ↑
        ///    DataGrid
        ///      ↑
        ///    Page
        ///      ↑
        ///    Window
        /// </summary>
        /// <param name="sender">イベントの送信元</param>
        /// <param name="e">キーイベント引数</param>
        private void ExplorerPage_PreviewKeyDown(object sender, KeyEventArgs e)
        {
            UpdateDebugGridLinesState();
            var shortcutKey = e.Key == Key.System ? e.SystemKey : e.Key;
            if (!e.Handled && TryBeginPathEditingShortcut(shortcutKey, Keyboard.Modifiers)) { e.Handled = true; return; }

            // Handle boundary navigation before the containing pane tabs can move focus.
            // After a background click the list itself, rather than an item, owns focus.
            if (!e.Handled && !_isRenaming &&
                FileListBoundaryNavigation.HandleFocusedList(this, shortcutKey, Keyboard.Modifiers))
            {
                e.Handled = true;
                return;
            }

            if (e.Key == Key.W && Keyboard.Modifiers == ModifierKeys.Control)
            {
                ViewModel.CloseSelectedTabCommand.Execute(null);
                e.Handled = true;
                return;
            }

            if (e.Key == Key.F2)
            {
                // フォーカスされている DataGrid を取得
                if (e.Key == Key.F2)
                {
                    var dg = GetFocusedDataGrid();
                    if (dg != null)
                    {
                        // リネーム開始前に、選択中のアイテムの元の名前とフルパスを保存
                        // DataGridEditGuardBehaviorはExplorerPageの状態を知らないため、
                        // ここで保存しておく必要がある
                        var selectedItem = dg.SelectedItem as FileSystemItem;
                        if (selectedItem != null)
                        {
                            _originalItemName = selectedItem.Name;
                            _originalFullPath = selectedItem.FullPath;
                            _renamingItem = selectedItem;
                            _renamingTab = GetActiveTab();
                            
                            // DataGridのCellEditEndingイベントを登録（まだ登録されていない場合）
                            RegisterDataGridCellEditEndingHandler(dg);
                        }
                        
                        // DataGrid のリネーム処理は Chappy.Wpf.Controls 側に委譲する
                        DataGridEditGuardBehavior.RequestRename(dg);
                        e.Handled = true;
                        return;
                    }
                }
            }

            // 「/」キーでコマンドバーにフォーカス
            if (e.Key == Key.Oem2 || (e.Key == Key.OemQuestion && (Keyboard.Modifiers & ModifierKeys.Shift) == ModifierKeys.None))
            {
                // テキストボックスにフォーカスがある場合は処理しない
                var focusedElement = Keyboard.FocusedElement;
                if (focusedElement is TextBox or System.Windows.Controls.RichTextBox)
                {
                    return;
                }

                // コマンドバーが表示されている場合のみフォーカスを移動
                if (ViewModel.IsCommandBarVisible && CommandBarControl != null)
                {
                    CommandBarControl.FocusInput();
                    e.Handled = true;
                    return;
                }
            }

            if (e.Key == Key.Escape)
            {
                // リネーム中の場合は処理しない（RenameTextBox_PreviewKeyDownで処理される）
                if (_isRenaming)
                {
                    // e.Handledは設定しない（RenameTextBox_PreviewKeyDownで処理されるため）
                    return;
                }

                // テキストボックスにフォーカスがある場合は処理しない
                var source = e.OriginalSource;
                if (source is TextBox or System.Windows.Controls.RichTextBox)
                {
                    return;
                }

                // Keyboard.FocusedElementがTextBoxの場合も処理しない
                var focusedElement = Keyboard.FocusedElement;
                if (focusedElement is TextBox or System.Windows.Controls.RichTextBox)
                {
                    return;
                }

                // フォーカス中の DataGrid を探す
                var dg = VirtualTreeUtil.FindAncestor<DataGrid>(focusedElement as DependencyObject);
                if (dg != null)
                {
                    // 編集中ならキャンセル
                    dg.CancelEdit(DataGridEditingUnit.Cell);
                    dg.CancelEdit(DataGridEditingUnit.Row);
                    // 選択状態を解除（単一・複数選択どちらも）。矩形選択の準備として_draggedItemsもクリア
                    if (dg.SelectedItems.Count > 0)
                    {
                        _draggedItem = null;
                        _draggedItems = new List<FileSystemItem>();
                        dg.SelectedItems.Clear();
                    }
                    e.Handled = true;
                    return;
                }

                // フォーカス中の ListView を探す（詳細以外の表示モード）
                var listView = VirtualTreeUtil.FindAncestor<ListView>(focusedElement as DependencyObject);
                if (listView != null && listView.SelectedIndex >= 0)
                {
                    _draggedItem = null;
                    _draggedItems = new List<FileSystemItem>();
                    listView.SelectedIndex = -1;
                    e.Handled = true;
                }
            }

            if (e.Key == Key.Back)
            {
                // リネーム中はTextBox側のBackspaceを優先
                if (_isRenaming)
                {
                    return;
                }

                // 修飾キー付きは対象外（Ctrl+Backspace等を奪わない）
                if (Keyboard.Modifiers != ModifierKeys.None)
                {
                    return;
                }

                // テキスト入力コントロールにフォーカスがある場合は処理しない
                var source = e.OriginalSource;
                if (source is TextBox or System.Windows.Controls.RichTextBox)
                {
                    return;
                }

                var focusedElement = Keyboard.FocusedElement;
                if (focusedElement is TextBox or System.Windows.Controls.RichTextBox)
                {
                    return;
                }

                ExplorerTab? targetTab = focusedElement is DependencyObject depObj
                    ? GetTargetTabByElement(depObj)
                    : (GetActiveTab() ?? ViewModel.SelectedTab);

                if (targetTab?.ViewModel != null)
                {
                    targetTab.ViewModel.NavigateToParentCommand.Execute(null);
                    e.Handled = true;
                    return;
                }
            }

            // Ctrl+Cが押された場合、コピー操作を実行
            if (e.Key == Key.C && (Keyboard.Modifiers & ModifierKeys.Control) == ModifierKeys.Control)
            {

                // テキストボックスにフォーカスがある場合は処理しない
                var source = e.OriginalSource;
                if (source is TextBox or
                    System.Windows.Controls.RichTextBox)
                {
                    return;
                }

                // アクティブなタブのViewModelを取得
                ExplorerTab? targetTab = null;
                if (ViewModel.IsSplitPaneEnabled)
                {
                    // ActivePaneを使用して正しいタブを取得
                    if (ViewModel.ActivePane == 0)
                    {
                        targetTab = ViewModel.SelectedLeftPaneTab;
                    }
                    else if (ViewModel.ActivePane == 2)
                    {
                        targetTab = ViewModel.SelectedRightPaneTab;
                    }
                    else
                    {
                        targetTab = GetActiveTab();
                    }
                }
                else
                {
                    targetTab = ViewModel.SelectedTab;
                }


                if (targetTab?.ViewModel != null)
                {
                    var selectedItem = targetTab.ViewModel.SelectedItem;

                    if (selectedItem != null)
                    {
                        targetTab.ViewModel.CopyItemsCommand.Execute(null);
                        e.Handled = true;
                    }
                    else
                    {
                        // SelectedItemがnullでも、e.Handledを設定して標準のクリップボード操作を防ぐ
                        e.Handled = true;
                    }
                }
                else
                {
                }
                return;
            }

            // Ctrl+Xが押された場合、カット操作を実行
            if (e.Key == Key.X && (Keyboard.Modifiers & ModifierKeys.Control) == ModifierKeys.Control)
            {
                // テキストボックスにフォーカスがある場合は処理しない
                var source = e.OriginalSource;
                if (source is TextBox or
                    System.Windows.Controls.RichTextBox)
                {
                    return;
                }

                // アクティブなタブのViewModelを取得
                ExplorerTab? targetTab = null;
                if (ViewModel.IsSplitPaneEnabled)
                {
                    // ActivePaneを使用して正しいタブを取得
                    if (ViewModel.ActivePane == 0)
                    {
                        targetTab = ViewModel.SelectedLeftPaneTab;
                    }
                    else if (ViewModel.ActivePane == 2)
                    {
                        targetTab = ViewModel.SelectedRightPaneTab;
                    }
                    else
                    {
                        targetTab = GetActiveTab();
                    }
                }
                else
                {
                    targetTab = ViewModel.SelectedTab;
                }

                if (targetTab?.ViewModel != null)
                {
                    if (targetTab.ViewModel.SelectedItem != null)
                    {
                        targetTab.ViewModel.CutItemsCommand.Execute(null);
                        e.Handled = true;
                    }
                }
                return;
            }

            // Ctrl+Vが押された場合、ペースト操作を実行
            if (e.Key == Key.V && (Keyboard.Modifiers & ModifierKeys.Control) == ModifierKeys.Control)
            {

                // テキストボックスにフォーカスがある場合は処理しない
                var source = e.OriginalSource;
                if (source is TextBox or
                    System.Windows.Controls.RichTextBox)
                {
                    return;
                }

                // アクティブなタブのViewModelを取得
                ExplorerTab? targetTab = null;
                if (ViewModel.IsSplitPaneEnabled)
                {
                    // ActivePaneを使用して正しいタブを取得
                    if (ViewModel.ActivePane == 0)
                    {
                        targetTab = ViewModel.SelectedLeftPaneTab;
                    }
                    else if (ViewModel.ActivePane == 2)
                    {
                        targetTab = ViewModel.SelectedRightPaneTab;
                    }
                    else
                    {
                        targetTab = GetActiveTab();
                    }
                }
                else
                {
                    targetTab = ViewModel.SelectedTab;
                }


                if (targetTab?.ViewModel != null)
                {
                    var canPaste = targetTab.ViewModel.CanPaste();
                    if (canPaste)
                    {
                        _ = targetTab.ViewModel.PasteItemsCommand.ExecuteAsync(null);
                        e.Handled = true;
                    }
                }
                else
                {
                }
                return;
            }

            // Enterキーで選択されているアイテムを開く（DataGridの標準動作をキャンセル）
            if (e.Key == Key.Enter)
            {
                // リネーム中の場合は、リネームを確定
                if (_isRenaming && _renameTextBox != null)
                {
                    var focusedElement = Keyboard.FocusedElement;
                    var source = e.OriginalSource;
                    
                    // TextBoxにフォーカスがある場合、またはOriginalSourceがTextBoxの場合
                    if (focusedElement is TextBox || source is TextBox)
                    {
                        CommitRename();
                        e.Handled = true;
                        return;
                    }
                }

                // テキストボックスにフォーカスがある場合は処理しない
                var textBoxSource = e.OriginalSource;
                if (textBoxSource is TextBox or
                    System.Windows.Controls.RichTextBox)
                {
                    return;
                }

                // DataGridCellにフォーカスがある場合は、DataGridの標準動作（下のセルに移動）をキャンセル
                if (Keyboard.FocusedElement is DataGridCell)
                {
                    // アクティブなタブのViewModelを取得
                    ExplorerTab? targetTab = null;
                    if (ViewModel.IsSplitPaneEnabled)
                    {
                        // ActivePaneを使用して正しいタブを取得
                        if (ViewModel.ActivePane == 0)
                        {
                            targetTab = ViewModel.SelectedLeftPaneTab;
                        }
                        else if (ViewModel.ActivePane == 2)
                        {
                            targetTab = ViewModel.SelectedRightPaneTab;
                        }
                        else
                        {
                            targetTab = GetActiveTab();
                        }
                    }
                    else
                    {
                        targetTab = ViewModel.SelectedTab;
                    }

                    if (targetTab?.ViewModel != null)
                    {
                        var selectedItem = targetTab.ViewModel.SelectedItem;
                        if (selectedItem != null)
                        {
                            // ディレクトリの場合は、新しいディレクトリに移動した後にスクロール位置を0に戻す
                            if (selectedItem.IsDirectory)
                            {
                                targetTab.ViewModel.NavigateToItemCommand.Execute(selectedItem);
                                Dispatcher.BeginInvoke(new Action(() =>
                                {
                                    FocusFileListFirstItem(targetTab);
                                }), DispatcherPriority.Loaded);
                            }
                            else
                            {
                                // ファイルの場合は、ファイルを開く
                                targetTab.ViewModel.NavigateToItemCommand.Execute(selectedItem);
                            }
                            e.Handled = true;
                        }
                    }
                }
                return;
            }

            // Deleteキーで削除確認ダイアログを表示
            if (e.Key == Key.Delete)
            {
                // テキストボックスにフォーカスがある場合は処理しない
                var source = e.OriginalSource;
                if (source is TextBox or System.Windows.Controls.RichTextBox)
                    return;

                // リネーム中の場合は処理しない
                if (_isRenaming)
                    return;

                // フォーカス周辺から DataGrid / ListView を拾う
                var focused = Keyboard.FocusedElement as DependencyObject;

                // DataGrid優先
                var dataGridCell = focused as DataGridCell
                                   ?? VirtualTreeUtil.FindAncestor<DataGridCell>(focused);
                var dataGrid = dataGridCell != null
                    ? VirtualTreeUtil.FindAncestor<DataGrid>(dataGridCell)
                    : (focused as DataGrid ?? VirtualTreeUtil.FindAncestor<DataGrid>(focused));

                if (dataGrid != null)
                {
                    HandleDeleteKey(dataGrid);
                    e.Handled = true;
                    return;
                }

                // DataGridが無いなら ListView を拾う
                var listView = focused as ListView
                               ?? VirtualTreeUtil.FindAncestor<ListView>(focused);

                if (listView != null)
                {
                    HandleDeleteKey(listView);
                    e.Handled = true;
                    return;
                }
            }

            // F2キーでリネームを開始
            if (e.Key == Key.F2)
            {
                // テキストボックスにフォーカスがある場合は処理しない
                var source = e.OriginalSource;
                if (source is TextBox or System.Windows.Controls.RichTextBox)
                    return;

                // リネーム中の場合は処理しない
                if (_isRenaming)
                    return;

                // まず「フォーカス周辺から DataGrid / ListView を拾う」
                var focused = Keyboard.FocusedElement as DependencyObject;

                // DataGrid優先（DataGridCell -> Row -> Grid の順で拾う）
                var dataGridCell = focused as DataGridCell
                                   ?? VirtualTreeUtil.FindAncestor<DataGridCell>(focused);
                var dataGrid = dataGridCell != null
                    ? VirtualTreeUtil.FindAncestor<DataGrid>(dataGridCell)
                    : (focused as DataGrid ?? VirtualTreeUtil.FindAncestor<DataGrid>(focused));

                if (dataGrid != null)
                {
                    // リネーム対象 item を決める（SelectedItem を最優先）
                    if (dataGrid.SelectedItem is FileSystemItem dgItem)
                    {
                        StartRename(dataGrid, dgItem);   // ★クリックと同じ経路（overload）
                        e.Handled = true;
                        return;
                    }

                    // SelectedItem が取れない場合はタブの SelectedItem を試す（SplitPane含む）
                    var tab = GetTargetTabByElement(dataGrid);
                    if (tab?.ViewModel?.SelectedItem is FileSystemItem tabItem)
                    {
                        StartRename(dataGrid, tabItem);  // ★クリックと同じ経路
                        e.Handled = true;
                        return;
                    }

                    return;
                }

                // DataGridが無いなら ListView を拾う（System ListView）
                var listView = focused as ListView
                               ?? VirtualTreeUtil.FindAncestor<ListView>(focused);

                if (listView != null)
                {
                    // 既存の StartRename(listView) が「選択中をリネーム」ならそれでOK
                    StartRename(listView);
                    e.Handled = true;
                    return;
                }

                // （Wpf.Ui.Controls.ListView も別型なら必要に応じてここに追加）
            }

            // Ctrl+Tが押された場合、タグ編集ダイアログを開く
            if (e.Key == Key.T && (Keyboard.Modifiers & ModifierKeys.Control) == ModifierKeys.Control)
            {
                // テキストボックスにフォーカスがある場合は処理しない
                var source = e.OriginalSource;
                if (source is TextBox or
                    System.Windows.Controls.RichTextBox)
                {
                    return;
                }

                // アクティブなタブのViewModelを取得
                ExplorerTab? targetTab = null;
                if (ViewModel.IsSplitPaneEnabled)
                {
                    // ActivePaneを使用して正しいタブを取得
                    if (ViewModel.ActivePane == 0)
                    {
                        targetTab = ViewModel.SelectedLeftPaneTab;
                    }
                    else if (ViewModel.ActivePane == 2)
                    {
                        targetTab = ViewModel.SelectedRightPaneTab;
                    }
                    else
                    {
                        targetTab = GetActiveTab();
                    }
                }
                else
                {
                    targetTab = ViewModel.SelectedTab;
                }

                if (targetTab?.ViewModel != null)
                {
                    var selectedItem = targetTab.ViewModel.SelectedItem;
                    if (selectedItem != null)
                    {
                        // タグ編集ダイアログを開く
                        var dialog = new Views.Windows.TagEditDialog(selectedItem.FullPath);
                        var parentWindow = Window.GetWindow(this);
                        if (parentWindow != null)
                        {
                            dialog.Owner = parentWindow;
                        }
                        var result = dialog.ShowDialog();
                        
                        // ダイアログがOKで閉じられた場合、タグ情報を更新
                        if (result == true)
                        {
                            _ = targetTab.ViewModel.RefreshTagsAsync();
                        }
                        else
                        {
                        }
                        
                        e.Handled = true;
                    }
                }
                return;
            }

            // Ctrl+Nが押された場合、新しいフォルダーを作成
            if (e.Key == Key.N && (Keyboard.Modifiers & ModifierKeys.Control) == ModifierKeys.Control)
            {
                // テキストボックスにフォーカスがある場合は処理しない
                var source = e.OriginalSource;
                if (source is TextBox or
                    System.Windows.Controls.RichTextBox)
                {
                    return;
                }

                // アクティブなタブのViewModelを取得
                ExplorerTab? targetTab = null;
                if (ViewModel.IsSplitPaneEnabled)
                {
                    // ActivePaneを使用して正しいタブを取得
                    if (ViewModel.ActivePane == 0)
                    {
                        targetTab = ViewModel.SelectedLeftPaneTab;
                    }
                    else if (ViewModel.ActivePane == 2)
                    {
                        targetTab = ViewModel.SelectedRightPaneTab;
                    }
                    else
                    {
                        targetTab = GetActiveTab();
                    }
                }
                else
                {
                    targetTab = ViewModel.SelectedTab;
                }

                if (targetTab?.ViewModel != null)
                {
                    // Shiftキーが押されている場合は新しいファイルを作成、そうでなければ新しいフォルダーを作成
                    if ((Keyboard.Modifiers & ModifierKeys.Shift) == ModifierKeys.Shift)
                    {
                        _ = targetTab.ViewModel.CreateNewFileCommand.ExecuteAsync(null);
                    }
                    else
                    {
                        _ = targetTab.ViewModel.CreateNewFolderCommand.ExecuteAsync(null);
                    }
                    e.Handled = true;
                }
                return;
            }

            // Ctrl+Aが押された場合、すべてのアイテムを選択
            if (e.Key == Key.A && (Keyboard.Modifiers & ModifierKeys.Control) == ModifierKeys.Control)
            {
                // テキストボックスにフォーカスがある場合は処理しない
                var source = e.OriginalSource;
                if (source is TextBox or
                    System.Windows.Controls.RichTextBox)
                {
                    return;
                }

                // アクティブなタブのViewModelを取得
                ExplorerTab? targetTab = null;
                ListView? targetListView = null;

                if (ViewModel.IsSplitPaneEnabled)
                {
                    // ActivePaneを使用して正しいタブを取得
                    if (ViewModel.ActivePane == 0)
                    {
                        targetTab = ViewModel.SelectedLeftPaneTab;
                        targetListView = _cachedLeftListView ?? FindListViewInPane(0);
                    }
                    else if (ViewModel.ActivePane == 2)
                    {
                        targetTab = ViewModel.SelectedRightPaneTab;
                        targetListView = _cachedRightListView ?? FindListViewInPane(2);
                    }
                    else
                    {
                        targetTab = GetActiveTab();
                        if (targetTab != null)
                        {
                            // アクティブなペインのListViewを取得
                            if (ViewModel.ActivePane == 0)
                            {
                                targetListView = _cachedLeftListView ?? FindListViewInPane(0);
                            }
                            else if (ViewModel.ActivePane == 2)
                            {
                                targetListView = _cachedRightListView ?? FindListViewInPane(2);
                            }
                        }
                    }
                }
                else
                {
                    targetTab = ViewModel.SelectedTab;
                    targetListView = _cachedSinglePaneListView ?? FindListViewInSinglePane();
                }

                if (targetTab?.ViewModel != null && targetListView != null)
                {
                    // すべてのアイテムを選択
                    targetListView.SelectedItems.Clear();
                    foreach (var item in targetTab.ViewModel.Items)
                    {
                        targetListView.SelectedItems.Add(item);
                    }

                    // ViewModelのSelectedItemsも更新
                    UpdateViewModelSelectedItems(targetTab, targetListView.SelectedItems);

                    e.Handled = true;
                }
                return;
            }

            // Keyboard and toolbar both reload from the underlying folder/tag assignments.
            if (e.Key == Key.F5)
            {
                _ = RefreshActiveTabAsync();
                e.Handled = true;
                return;
            }
            // スペースキーが押された場合、2回押下を検出
            if (e.Key == Key.Space)
            {
                // テキストボックスにフォーカスがある場合は処理しない
                var source = e.OriginalSource;
                if (source is TextBox or 
                    System.Windows.Controls.RichTextBox)
                {
                    return;
                }

                // フォーカスされている要素からListViewを探す
                ListView? focusedListView = null;
                var focusedElement = Keyboard.FocusedElement as DependencyObject;
                if (focusedElement != null)
                {
                    focusedListView = VirtualTreeUtil.FindAncestor<ListView>(focusedElement);
                }

                // アクティブなタブのViewModelを取得
                ExplorerTab? targetTab = null;
                if (ViewModel.IsSplitPaneEnabled)
                {
                    // 分割ペインモードの場合、フォーカスされているListViewからペインを判定
                    if (focusedListView != null)
                    {
                        var pane = GetPaneForElement(focusedListView);
                        if (pane == 0)
                        {
                            targetTab = ViewModel.SelectedLeftPaneTab;
                        }
                        else if (pane == 2)
                        {
                            targetTab = ViewModel.SelectedRightPaneTab;
                        }
                        else
                        {
                            // 判定できない場合は、GetActiveTab()を使用
                            targetTab = GetActiveTab();
                        }
                    }
                    else
                    {
                        // ListViewが見つからない場合は、GetActiveTab()を使用
                        targetTab = GetActiveTab();
                    }
                }
                else
                {
                    targetTab = ViewModel.SelectedTab;
                }

                if (targetTab?.ViewModel != null && targetTab.ViewModel.SelectedItem != null)
                {
                    _spaceKeyPressCount++;
                    
                    // タイマーが既に存在する場合は停止
                    if (_spaceKeyDoublePressTimer != null)
                    {
                        _spaceKeyDoublePressTimer.Stop();
                        _spaceKeyDoublePressTimer = null;
                    }

                    // 2回押下された場合
                    if (_spaceKeyPressCount >= 2)
                    {
                        _spaceKeyPressCount = 0;
                        e.Handled = true;
                        ShowFileSortDialog(targetTab.ViewModel.SelectedItem.FullPath);
                        return;
                    }

                    // タイマーを開始（500ms以内に2回目が押されなかった場合はリセット）
                    _spaceKeyDoublePressTimer = new DispatcherTimer
                    {
                        Interval = TimeSpan.FromMilliseconds(500)
                    };
                    _spaceKeyDoublePressTimer.Tick += (s, args) =>
                    {
                        _spaceKeyDoublePressTimer?.Stop();
                        _spaceKeyDoublePressTimer = null;
                        _spaceKeyPressCount = 0;
                    };
                    _spaceKeyDoublePressTimer.Start();
                }
            }
        }

        private void ExplorerPage_PreviewKeyUp(object sender, KeyEventArgs e)
        {
            UpdateDebugGridLinesState();
        }

        private void UpdateDebugGridLinesState()
        {
            var modifiers = Keyboard.Modifiers;
            bool visible = (modifiers & ModifierKeys.Control) == ModifierKeys.Control &&
                           (modifiers & ModifierKeys.Alt) == ModifierKeys.Alt;
            if (IsDebugGridLinesVisible != visible)
                IsDebugGridLinesVisible = visible;
        }

        private void FileDataGrid_GotKeyboardFocus(object sender, KeyboardFocusChangedEventArgs e)
        {
            if (sender is not DataGrid dg)
                return;

            if (dg.SelectedItem == null)
                return;

            // ここでは「即リネーム」は控えめに
            // （Explorerと同じで、F2 or シングルクリック遅延が基本）
            // ↓ 試験的にやるなら以下を有効化
            // DataGridEditGuardBehavior.RequestRename(dg);
        }

        private ExplorerTab? GetTargetTabByElement(DependencyObject element)
        {
            if (ViewModel.IsSplitPaneEnabled)
            {
                var pane = GetPaneForElement(element as FrameworkElement);
                return pane == 0 ? ViewModel.SelectedLeftPaneTab
                     : pane == 2 ? ViewModel.SelectedRightPaneTab
                     : GetActiveTab();
            }
            return ViewModel.SelectedTab;
        }

        /// <summary>
        /// コントロールの選択をViewModelのSelectedItemsに同期します
        /// </summary>
        /// <param name="targetTab">対象のタブ</param>
        /// <param name="selectedItems">選択されたアイテムのコレクション（ListView.SelectedItems または DataGrid.SelectedItems）</param>
        private void UpdateViewModelSelectedItems(ExplorerTab targetTab, System.Collections.IEnumerable selectedItems)
        {
            if (targetTab?.ViewModel == null || selectedItems == null) return;

            // 全選択・範囲選択でもプレビューとステータスの再計算を一度にまとめる。
            targetTab.ViewModel.SelectedItems = new System.Collections.ObjectModel.ObservableCollection<FileSystemItem>(
                selectedItems.OfType<FileSystemItem>());
        }

        /// <summary>
        /// ListViewの選択が変更されたときに呼び出されます
        /// </summary>
        private void ListView_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            var listView = sender as ListView;
            var dataGrid = sender as DataGrid;
            if (listView == null && dataGrid == null)
                return;

            var targetTab = listView != null ? GetTabForListView(listView) : (dataGrid != null ? GetTabForDataGrid(dataGrid) : null);
            var selectedItems = listView != null ? listView.SelectedItems : dataGrid?.SelectedItems;
            if (targetTab is not null && selectedItems != null)
            {
                UpdateViewModelSelectedItems(targetTab, selectedItems);
            }
        }

        /// <summary>
        /// リストビューでキーが押されたときに呼び出されます
        /// </summary>
        /// <param name="sender">イベントの送信元</param>
        /// <param name="e">キーイベント引数</param>
        private async void ListView_PreviewKeyDown(object sender, KeyEventArgs e)
        {
            // 名前編集中は、TextBox側の入力（Backspace等）を優先する
            if (_isRenaming)
            {
                return;
            }

            // テキスト入力コントロールにフォーカスがある場合は処理しない（Backspace等を奪わない）
            var origSource = e.OriginalSource;
            if (origSource is TextBox or System.Windows.Controls.RichTextBox ||
                Keyboard.FocusedElement is TextBox or System.Windows.Controls.RichTextBox)
            {
                return;
            }

            var listView = sender as ListView;
            var dataGrid = sender as DataGrid;
            if (listView == null && dataGrid == null)
                return;
            
            var control = listView as DependencyObject ?? dataGrid as DependencyObject;
            if (control == null)
                return;

            if (FileListBoundaryNavigation.Handle((ItemsControl)control, e.Key, Keyboard.Modifiers))
            {
                e.Handled = true;
                return;
            }

            // F2キーでリネームを開始
            if (e.Key == Key.F2)
            {
                if (listView != null)
                {
                    StartRename(listView);
                    e.Handled = true;
                    return;
                }
                else if (dataGrid != null)
                {
                    DataGridEditGuardBehavior.RequestRename(dataGrid);
                    e.Handled = true;
                    return;
                }
            }

            // Deleteキーで削除確認ダイアログを表示
            if (e.Key == Key.Delete)
            {
                if (listView != null)
                {
                    HandleDeleteKey(listView);
                }
                else if (dataGrid != null)
                {
                    HandleDeleteKey(dataGrid);
                }
                e.Handled = true;
                return;
            }

            // Ctrl+Cが押された場合、コピー操作を実行
            if (e.Key == Key.C && (Keyboard.Modifiers & ModifierKeys.Control) == ModifierKeys.Control)
            {
                // テキストボックスにフォーカスがある場合は処理しない
                // ※ 冒頭でガード済み

                // 分割ペインモードの場合、アクティブなペインのコントロールのみ処理する
                if (ViewModel.IsSplitPaneEnabled)
                {
                    var pane = GetPaneForElement(control as FrameworkElement);
                    if (pane != ViewModel.ActivePane)
                    {
                        // アクティブでないペインのコントロールの場合は処理しない
                        return;
                    }
                }

                // アクティブなタブのViewModelを取得
                ExplorerTab? targetTab = null;
                if (ViewModel.IsSplitPaneEnabled)
                {
                    var pane = GetPaneForElement(control as FrameworkElement);
                    if (pane == 0)
                    {
                        targetTab = ViewModel.SelectedLeftPaneTab;
                    }
                    else if (pane == 2)
                    {
                        targetTab = ViewModel.SelectedRightPaneTab;
                    }
                    else
                    {
                        targetTab = GetActiveTab();
                    }
                }
                else
                {
                    targetTab = ViewModel.SelectedTab;
                }

                if (targetTab?.ViewModel != null)
                {
                    var selectedItem = targetTab.ViewModel.SelectedItem;
                    if (selectedItem != null)
                    {
                        targetTab.ViewModel.CopyItemsCommand.Execute(null);
                        e.Handled = true;
                    }
                    else
                    {
                    }
                }
                else
                {
                }
                return;
            }

            // Ctrl+Xが押された場合、カット操作を実行
            if (e.Key == Key.X && (Keyboard.Modifiers & ModifierKeys.Control) == ModifierKeys.Control)
            {
                // テキストボックスにフォーカスがある場合は処理しない
                var source = e.OriginalSource;
                if (source is TextBox or
                    System.Windows.Controls.RichTextBox)
                {
                    return;
                }

                // 分割ペインモードの場合、アクティブなペインのコントロールのみ処理する
                if (ViewModel.IsSplitPaneEnabled)
                {
                    var pane = GetPaneForElement(control as FrameworkElement);
                    if (pane != ViewModel.ActivePane)
                    {
                        // アクティブでないペインのコントロールの場合は処理しない
                        return;
                    }
                }

                // アクティブなタブのViewModelを取得
                ExplorerTab? targetTab = null;
                if (ViewModel.IsSplitPaneEnabled)
                {
                    var pane = GetPaneForElement(control as FrameworkElement);
                    if (pane == 0)
                    {
                        targetTab = ViewModel.SelectedLeftPaneTab;
                    }
                    else if (pane == 2)
                    {
                        targetTab = ViewModel.SelectedRightPaneTab;
                    }
                    else
                    {
                        targetTab = GetActiveTab();
                    }
                }
                else
                {
                    targetTab = ViewModel.SelectedTab;
                }

                if (targetTab?.ViewModel != null && targetTab.ViewModel.SelectedItem != null)
                {
                    targetTab.ViewModel.CutItemsCommand.Execute(null);
                    e.Handled = true;
                }
                return;
            }

            // Ctrl+Vが押された場合、ペースト操作を実行
            if (e.Key == Key.V && (Keyboard.Modifiers & ModifierKeys.Control) == ModifierKeys.Control)
            {
                // テキストボックスにフォーカスがある場合は処理しない
                var source = e.OriginalSource;
                if (source is TextBox or
                    System.Windows.Controls.RichTextBox)
                {
                    return;
                }

                // 分割ペインモードの場合、アクティブなペインのコントロールのみ処理する
                if (ViewModel.IsSplitPaneEnabled)
                {
                    var pane = GetPaneForElement(control as FrameworkElement);
                    if (pane != ViewModel.ActivePane)
                    {
                        // アクティブでないペインのコントロールの場合は処理しない
                        return;
                    }
                }

                // アクティブなタブのViewModelを取得
                ExplorerTab? targetTab = null;
                if (ViewModel.IsSplitPaneEnabled)
                {
                    var pane = GetPaneForElement(control as FrameworkElement);
                    if (pane == 0)
                    {
                        targetTab = ViewModel.SelectedLeftPaneTab;
                    }
                    else if (pane == 2)
                    {
                        targetTab = ViewModel.SelectedRightPaneTab;
                    }
                    else
                    {
                        targetTab = GetActiveTab();
                    }
                }
                else
                {
                    targetTab = ViewModel.SelectedTab;
                }

                if (targetTab?.ViewModel != null && targetTab.ViewModel.CanPaste())
                {
                    _ = targetTab.ViewModel.PasteItemsCommand.ExecuteAsync(null);
                    e.Handled = true;
                }
                return;
            }

            // Enterキーで選択されているアイテムを開く
            if (e.Key == Key.Enter)
            {
                // テキストボックスにフォーカスがある場合は処理しない
                var source = e.OriginalSource;
                if (source is TextBox or
                    System.Windows.Controls.RichTextBox)
                {
                    return;
                }

                // 分割ペインモードの場合、アクティブなペインのコントロールのみ処理する
                if (ViewModel.IsSplitPaneEnabled)
                {
                    var pane = GetPaneForElement(control as FrameworkElement);
                    if (pane != ViewModel.ActivePane)
                    {
                        // アクティブでないペインのコントロールの場合は処理しない
                        return;
                    }
                }

                // アクティブなタブのViewModelを取得
                ExplorerTab? targetTab = null;
                if (ViewModel.IsSplitPaneEnabled)
                {
                    var pane = GetPaneForElement(control as FrameworkElement);
                    if (pane == 0)
                    {
                        targetTab = ViewModel.SelectedLeftPaneTab;
                    }
                    else if (pane == 2)
                    {
                        targetTab = ViewModel.SelectedRightPaneTab;
                    }
                    else
                    {
                        targetTab = GetActiveTab();
                    }
                }
                else
                {
                    targetTab = ViewModel.SelectedTab;
                }

                if (targetTab?.ViewModel != null)
                {
                    var selectedItem = targetTab.ViewModel.SelectedItem;
                    if (selectedItem != null)
                    {
                        // ディレクトリの場合は、新しいディレクトリに移動した後にスクロール位置を0に戻す
                        if (selectedItem.IsDirectory)
                        {
                            targetTab.ViewModel.NavigateToItemCommand.Execute(selectedItem);
                            _ = Dispatcher.BeginInvoke(new Action(() =>
                            {
                                FocusFileListFirstItem(targetTab);
                            }), DispatcherPriority.Loaded);
                        }
                        else
                        {
                            // ファイルの場合は、ファイルを開く
                            targetTab.ViewModel.NavigateToItemCommand.Execute(selectedItem);
                        }
                        e.Handled = true;
                    }
                }
                return;
            }

            // Keyboard and toolbar both reload from the underlying folder/tag assignments.
            if (e.Key == Key.F5)
            {
                _ = RefreshActiveTabAsync();
                e.Handled = true;
                return;
            }
            // スペースキーが押された場合、2回押下を検出
            if (e.Key == Key.Space)
            {
                // テキストボックスにフォーカスがある場合は処理しない
                var source = e.OriginalSource;
                if (source is TextBox or 
                    System.Windows.Controls.RichTextBox)
                {
                    return;
                }

                // アクティブなタブのViewModelを取得
                ExplorerTab? targetTab = null;
                if (ViewModel.IsSplitPaneEnabled)
                {
                    var pane = GetPaneForElement(control as FrameworkElement);
                    if (pane == 0)
                    {
                        targetTab = ViewModel.SelectedLeftPaneTab;
                    }
                    else if (pane == 2)
                    {
                        targetTab = ViewModel.SelectedRightPaneTab;
                    }
                    else
                    {
                        targetTab = GetActiveTab();
                    }
                }
                else
                {
                    targetTab = ViewModel.SelectedTab;
                }

                if (targetTab?.ViewModel != null && targetTab.ViewModel.SelectedItem != null)
                {
                    _spaceKeyPressCount++;
                    
                    // タイマーが既に存在する場合は停止
                    if (_spaceKeyDoublePressTimer != null)
                    {
                        _spaceKeyDoublePressTimer.Stop();
                        _spaceKeyDoublePressTimer = null;
                    }

                    // 2回押下された場合
                    if (_spaceKeyPressCount >= 2)
                    {
                        _spaceKeyPressCount = 0;
                        e.Handled = true;
                        ShowFileSortDialog(targetTab.ViewModel.SelectedItem.FullPath);
                        return;
                    }

                    // タイマーを開始（500ms以内に2回目が押されなかった場合はリセット）
                    _spaceKeyDoublePressTimer = new DispatcherTimer
                    {
                        Interval = TimeSpan.FromMilliseconds(500)
                    };
                    _spaceKeyDoublePressTimer.Tick += (s, args) =>
                    {
                        _spaceKeyDoublePressTimer?.Stop();
                        _spaceKeyDoublePressTimer = null;
                        _spaceKeyPressCount = 0;
                    };
                    _spaceKeyDoublePressTimer.Start();
                }
            }

            // Ctrl+Zが押された場合、Undo操作を実行
            if (_undoRedoService?.IsExecuting == true && (Keyboard.Modifiers & ModifierKeys.Control) != 0 &&
                (e.Key == Key.Z || e.Key == Key.Y) && e.OriginalSource is not TextBox &&
                e.OriginalSource is not System.Windows.Controls.RichTextBox)
            {
                e.Handled = true;
                return;
            }
            if (e.Key == Key.Z && (Keyboard.Modifiers & ModifierKeys.Control) == ModifierKeys.Control)
            {
                // テキストボックスにフォーカスがある場合は処理しない
                var source = e.OriginalSource;
                if (source is TextBox or 
                    System.Windows.Controls.RichTextBox)
                {
                    return;
                }

                // UndoRedoServiceを取得
                if (_undoRedoService != null && _undoRedoService.CanUndo)
                {
                    try
                    {
                        // Undo操作を実行
                        e.Handled = true;
                        if (await _undoRedoService.UndoAsync())
                        {
                            // 成功した場合、現在のタブをリフレッシュ
                            ExplorerTab? targetTab = null;

                            if (ViewModel.IsSplitPaneEnabled)
                            {
                                // 分割ペインモードの場合、フォーカスがあるコントロールがどのペインに属しているかを判定
                                var pane = GetPaneForElement(control as FrameworkElement);
                                if (pane == 0)
                                {
                                    // 左ペイン
                                    targetTab = ViewModel.SelectedLeftPaneTab;
                                }
                                else if (pane == 2)
                                {
                                    // 右ペイン
                                    targetTab = ViewModel.SelectedRightPaneTab;
                                }
                                else
                                {
                                    // 判定できない場合は、GetActiveTab()を使用
                                    targetTab = GetActiveTab();
                                }
                            }
                            else
                            {
                                // 通常モード
                                targetTab = ViewModel.SelectedTab;
                            }

                            // FileSystemWatcherが自動的にタブを更新するため、明示的なリフレッシュは不要
                            e.Handled = true;
                        }
                    }
                    catch
                    {
                        // Undo操作で例外が発生した場合は何もしない
                        e.Handled = true;
                    }
                }
                return;
            }

            // Ctrl+Yが押された場合、Redo操作を実行
            if (e.Key == Key.Y && (Keyboard.Modifiers & ModifierKeys.Control) == ModifierKeys.Control)
            {
                // テキストボックスにフォーカスがある場合は処理しない
                var source = e.OriginalSource;
                if (source is TextBox or 
                    System.Windows.Controls.RichTextBox)
                {
                    return;
                }

                // UndoRedoServiceを取得
                if (_undoRedoService != null && _undoRedoService.CanRedo)
                {
                    try
                    {
                        // Redo操作を実行
                        e.Handled = true;
                        if (await _undoRedoService.RedoAsync())
                        {
                            // 成功した場合、現在のタブをリフレッシュ
                            ExplorerTab? targetTab = null;

                            if (ViewModel.IsSplitPaneEnabled)
                            {
                                // 分割ペインモードの場合、フォーカスがあるコントロールがどのペインに属しているかを判定
                                var pane = GetPaneForElement(control as FrameworkElement);
                                if (pane == 0)
                                {
                                    // 左ペイン
                                    targetTab = ViewModel.SelectedLeftPaneTab;
                                }
                                else if (pane == 2)
                                {
                                    // 右ペイン
                                    targetTab = ViewModel.SelectedRightPaneTab;
                                }
                                else
                                {
                                    // 判定できない場合は、GetActiveTab()を使用
                                    targetTab = GetActiveTab();
                                }
                            }
                            else
                            {
                                // 通常モード
                                targetTab = ViewModel.SelectedTab;
                            }

                            // FileSystemWatcherが自動的にタブを更新するため、明示的なリフレッシュは不要
                            e.Handled = true;
                        }
                    }
                    catch
                    {
                        // Redo操作で例外が発生した場合は何もしない
                        e.Handled = true;
                    }
                }
                return;
            }

            if (e.Key != Key.Back)
                return;
            if (listView == null && dataGrid == null)
                return;

            ExplorerTab? targetTab2 = null;

            if (ViewModel.IsSplitPaneEnabled)
            {
                // 分割ペインモードの場合、フォーカスがあるコントロールがどのペインに属しているかを判定
                var pane = GetPaneForElement(listView ?? (dataGrid as FrameworkElement));
                if (pane == 0)
                {
                    // 左ペイン
                    targetTab2 = ViewModel.SelectedLeftPaneTab;
                }
                else if (pane == 2)
                {
                    // 右ペイン
                    targetTab2 = ViewModel.SelectedRightPaneTab;
                }
                else
                {
                    // 判定できない場合は、GetActiveTab()を使用
                    targetTab2 = GetActiveTab();
                }
            }
            else
            {
                // 通常モード
                targetTab2 = ViewModel.SelectedTab;
            }

            if (targetTab2 != null)
            {
                targetTab2.ViewModel.NavigateToParentCommand.Execute(null);
                e.Handled = true;
            }
        }

        /// <summary>
        /// Deleteキーが押されたときの処理を行います
        /// </summary>
        /// <param name="listView">対象のListView</param>
        private async void HandleDeleteKey(ListView listView)
        {
            ExplorerTab? targetTab = null;

            if (ViewModel.IsSplitPaneEnabled)
            {
                // 分割ペインモードの場合、フォーカスがあるListViewがどのペインに属しているかを判定
                var pane = GetPaneForElement(listView);
                if (pane == 0)
                {
                    // 左ペイン
                    targetTab = ViewModel.SelectedLeftPaneTab;
                }
                else if (pane == 2)
                {
                    // 右ペイン
                    targetTab = ViewModel.SelectedRightPaneTab;
                }
                else
                {
                    // 判定できない場合は、GetActiveTab()を使用
                    targetTab = GetActiveTab();
                }
            }
            else
            {
                // 通常モード
                targetTab = ViewModel.SelectedTab;
            }

            if (targetTab?.ViewModel == null)
                return;

            // ViewModelのDeleteItemsCommandを実行
            // FileSystemWatcherが自動的にタブを更新するため、明示的なリフレッシュは不要
            await targetTab.ViewModel.DeleteItemsCommand.ExecuteAsync(null);
        }

        private async void HandleDeleteKey(DataGrid dataGrid)
        {
            ExplorerTab? targetTab = null;

            if (ViewModel.IsSplitPaneEnabled)
            {
                // 分割ペインモードの場合、フォーカスがあるDataGridがどのペインに属しているかを判定
                var pane = GetPaneForElement(dataGrid);
                if (pane == 0)
                {
                    // 左ペイン
                    targetTab = ViewModel.SelectedLeftPaneTab;
                }
                else if (pane == 2)
                {
                    // 右ペイン
                    targetTab = ViewModel.SelectedRightPaneTab;
                }
                else
                {
                    // 判定できない場合は、GetActiveTab()を使用
                    targetTab = GetActiveTab();
                }
            }
            else
            {
                // 通常モード
                targetTab = ViewModel.SelectedTab;
            }

            if (targetTab?.ViewModel == null)
                return;

            // ViewModelのDeleteItemsCommandを実行
            // FileSystemWatcherが自動的にタブを更新するため、明示的なリフレッシュは不要
            await targetTab.ViewModel.DeleteItemsCommand.ExecuteAsync(null);
        }

        /// <summary>
        /// リストビューでマウスボタンが押されたときに呼び出されます
        /// </summary>
        /// <param name="sender">イベントの送信元</param>
        /// <param name="e">マウスボタンイベント引数</param>
        private void ListView_MouseButtonDown(object sender, MouseButtonEventArgs e)
        {
            if (e.ChangedButton == MouseButton.Left && BoxSelectionHitTest.IsInteractiveSource(e.OriginalSource as DependencyObject))
                return;
            var listView = sender as ListView;
            var dataGrid = sender as DataGrid;
            if (listView == null && dataGrid == null)
                return;

            ExplorerTab? targetTab = null;

            if (ViewModel.IsSplitPaneEnabled)
            {
                // 分割ペインモードの場合、クリックされたコントロールがどのペインに属しているかを判定
                var pane = GetPaneForElement(listView ?? (dataGrid as FrameworkElement));
                if (pane == 0)
                {
                    // 左ペイン
                    targetTab = ViewModel.SelectedLeftPaneTab;
                    // ActivePaneを更新（必ずアクティブにする）
                    var previousActivePane = ViewModel.ActivePane;
                    ViewModel.ActivePane = 0;

                    // ActivePaneが変更されなかった場合（既に同じ値の場合）、手動で背景色を更新
                    if (previousActivePane == 0)
                    {
                        _cachedLeftListView = null;
                        _cachedRightListView = null;
                        _cachedSinglePaneListView = null;
                        UpdateListViewBackgroundColorsDelayed();
                    }

                    // コントロールにフォーカスを設定
            if (listView != null)
                        listView.Focus();
                    else if (dataGrid != null)
                        dataGrid.Focus();
                }
                else if (pane == 2)
            {
                    // 右ペイン
                    targetTab = ViewModel.SelectedRightPaneTab;
                    // ActivePaneを更新（必ずアクティブにする）
                    var previousActivePane = ViewModel.ActivePane;
                    ViewModel.ActivePane = 2;

                    // ActivePaneが変更されなかった場合（既に同じ値の場合）、手動で背景色を更新
                    if (previousActivePane == 2)
                    {
                        _cachedLeftListView = null;
                        _cachedRightListView = null;
                        _cachedSinglePaneListView = null;
                        UpdateListViewBackgroundColorsDelayed();
                    }

                    // コントロールにフォーカスを設定
                    if (listView != null)
                        listView.Focus();
                    else if (dataGrid != null)
                        dataGrid.Focus();
                }
                else
                {
                    // 判定できない場合は、GetActiveTab()を使用
                    targetTab = GetActiveTab();
                    // コントロールにフォーカスを設定
                    if (listView != null)
                        listView.Focus();
                    else if (dataGrid != null)
                        dataGrid.Focus();
                }
            }
            else
            {
                // 通常モード
                targetTab = ViewModel.SelectedTab;
                // コントロールにフォーカスを設定
                if (listView != null)
                    listView.Focus();
                else if (dataGrid != null)
                    dataGrid.Focus();
            }

            if (targetTab == null)
                return;

            // 左ボタンが空き領域で押された場合、ボックス選択を開始（ListViewまたはDataGrid）
            if (e.ChangedButton == MouseButton.Left && e.ClickCount == 1)
            {
                if (listView != null)
                {
                    // ★ContainerFromElementで「アイテム上かどうか」を判定（派生コンテナでもOK）
                    var hitTestResult = VisualTreeHelper.HitTest(listView, e.GetPosition(listView));
                    if (hitTestResult != null)
                    {
                        var hitElement = hitTestResult.VisualHit as DependencyObject;
                        var container = hitElement != null ? listView.ContainerFromElement(hitElement) as DependencyObject : null;

                        // 項目外でもヘッダー・Thumb・操作部品は空白ではない。
                        if (container == null && BoxSelectionHitTest.IsEmptyArea(listView, e.OriginalSource as DependencyObject, e.GetPosition(listView)) &&
                            BoxSelectionHitTest.IsEmptyArea(listView, hitElement, e.GetPosition(listView)))
                {
                            CancelDelayedRename(); // 誤爆防止
                            _renameCandidate = false;
                            _renameCandidateItem = null;
                            _renameCandidateGrid = null;

                    _isBoxSelecting = true;
                    _boxSelectStartPoint = e.GetPosition(listView);
                    _boxSelectListView = listView;
                    _boxSelectDataGrid = null;
                    listView.CaptureMouse();
                }
            }
                }
                else if (dataGrid != null)
            {
                    // ★ContainerFromElementで「行上かどうか」を判定
                    var hitTestResult = VisualTreeHelper.HitTest(dataGrid, e.GetPosition(dataGrid));
                    if (hitTestResult != null)
                    {
                        var hitElement = hitTestResult.VisualHit as DependencyObject;
                        // ContainerFromElement だけだとテンプレート構造やクリック位置によって null になることがあるため、
                        // 祖先探索でも DataGridRow を拾う（「上下の帯だけ選択にならない」対策）
                        var row =
                            (hitElement != null ? VirtualTreeUtil.FindAncestor<DataGridRow>(hitElement) : null)
                            ?? (hitElement != null ? dataGrid.ContainerFromElement(hitElement) as DataGridRow : null);
                        var isSelectionArea = BoxSelectionHitTest.IsSelectionArea(dataGrid,
                            e.OriginalSource as DependencyObject, e.GetPosition(dataGrid)) &&
                            BoxSelectionHitTest.IsSelectionArea(dataGrid, hitElement, e.GetPosition(dataGrid));

                        // DataGrid はクリック位置によっては既定の行選択が入らないことがあるため、
                        // 行がヒットしている場合はここで選択を明示的に合わせる（修飾キー無しの通常クリックのみ）
                        if (row != null && !isSelectionArea && Keyboard.Modifiers == ModifierKeys.None)
                        {
                            var item = row.Item;

                            // 複数選択中に「選択済み行」を押したケースは、Explorer互換の挙動のため既定/Behaviorに任せる
                            if (!(dataGrid.SelectedItems.Count > 1 && dataGrid.SelectedItems.Contains(item)))
                            {
                                if (!Equals(dataGrid.SelectedItem, item))
                                {
                                    dataGrid.SelectedItems.Clear();
                                    dataGrid.SelectedItem = item;
                                }

                                row.IsSelected = true;

                                if (dataGrid.Columns.Count > 0)
                                    dataGrid.CurrentCell = new DataGridCellInfo(item, dataGrid.Columns[0]);
                            }
                        }

                if (isSelectionArea)
                {
                            CancelDelayedRename(); // 誤爆防止
                            _renameCandidate = false;
                            _renameCandidateItem = null;
                            _renameCandidateGrid = null;

                    _isBoxSelecting = true;
                    _boxSelectStartPoint = e.GetPosition(dataGrid);
                    _boxSelectListView = null;
                    _boxSelectDataGrid = dataGrid;
                    dataGrid.CaptureMouse();
                }
            }
        }
            }
        }

        #endregion

        #region アクティブタブ・ListView取得

        /// <summary>
        /// 現在アクティブなタブを取得します（分割ペインモードも考慮）
        /// </summary>
        /// <returns>現在アクティブなタブ、見つからない場合はnull</returns>
        private ExplorerTab? GetActiveTab()
        {
            if (ViewModel.IsSplitPaneEnabled)
            {
                // 分割ペインモードの場合、右ペインを優先（フォーカスがある方）
                return ViewModel.SelectedRightPaneTab ?? ViewModel.SelectedLeftPaneTab;
            }
            else
            {
                return ViewModel.SelectedTab;
            }
        }

        /// <summary>
        /// ピン留めフォルダーがクリックされたときに呼び出されます
        /// </summary>
        /// <param name="sender">イベントの送信元</param>
        /// <param name="e">マウスボタンイベント引数</param>
        private void PinnedFolder_MouseLeftButtonDown(object sender, MouseButtonEventArgs e)
        {
            var border = sender as Border;
            if (border?.DataContext is Models.FavoriteItem favorite)
            {
                ExplorerTab? targetTab = null;

                if (ViewModel.IsSplitPaneEnabled)
                {
                    // 分割ペインモードの場合、クリックされた要素がどのペインに属しているかを判定
                    var element = border as FrameworkElement;
                    var pane = GetPaneForElement(element);
                    if (pane == 0)
                    {
                        // 左ペイン
                        targetTab = ViewModel.SelectedLeftPaneTab;
                    }
                    else if (pane == 2)
                    {
                        // 右ペイン
                        targetTab = ViewModel.SelectedRightPaneTab;
                    }
                    else
                    {
                        // 判定できない場合は、GetActiveTab()を使用
                        targetTab = GetActiveTab();
                    }
                }
                else
                {
                    // 通常モード
                    targetTab = ViewModel.SelectedTab;
                }

                if (targetTab != null)
                {
                    targetTab.ViewModel.NavigateToPathCommand.Execute(favorite.Path);
                    e.Handled = true;
                }
            }
        }

        /// <summary>
        /// ドライブがクリックされたときに呼び出されます
        /// </summary>
        /// <param name="sender">イベントの送信元</param>
        /// <param name="e">マウスボタンイベント引数</param>
        private void Drive_MouseLeftButtonDown(object sender, MouseButtonEventArgs e)
        {
            var border = sender as Border;
            if (border?.DataContext is Models.DriveInfoModel drive)
            {
                int? pane = null;

                if (ViewModel.IsSplitPaneEnabled)
                {
                    // 分割ペインモードの場合、クリックされた要素がどのペインに属しているかを判定
                    // GetPaneForElementではなく、TabControlを直接検索して確実に判定
                    var element = border as FrameworkElement;
                    var tabControl = VirtualTreeUtil.FindAncestor<TabControl>(element);
                    if (tabControl != null)
                    {
                        var column = Grid.GetColumn(tabControl);
                        if (column == 0 || column == 2)
                        {
                            pane = column;
                        }
                    }

                    // TabControlが見つからない場合は、GetPaneForElementを使用（フォールバック）
                    if (!pane.HasValue)
                    {
                        var paneValue = GetPaneForElement(element);
                        if (paneValue == 0 || paneValue == 2)
                        {
                            pane = paneValue;
                        }
                    }
                }

                // ViewModelのコマンドを呼び出し
                ViewModel.NavigateToDriveCommand.Execute((drive.Path, pane));
                e.Handled = true;
            }
        }

        /// <summary>
        /// 要素がどのペインに属しているかを取得します（分割ペインモードの場合、キャッシュ付き）
        /// </summary>
        /// <param name="element">要素</param>
        /// <returns>左ペインの場合は0、右ペインの場合は2、判定できない場合は-1</returns>
        private int GetPaneForElement(FrameworkElement? element)
        {
            if (element == null)
                return -1;

            // ViewModelプロパティを一度だけ取得してキャッシュ（高速化）
            if (!ViewModel.IsSplitPaneEnabled)
                return -1;

            // キャッシュを確認（ただし、タブ移動後はキャッシュが無効化されている可能性があるため、TabControlを直接検索する方法も併用）
            if (_paneCache.TryGetValue(element, out var cachedPane))
            {
                // キャッシュされた値が有効かどうかを確認するため、TabControlを直接検索して検証
                var tabControl = VirtualTreeUtil.FindAncestor<TabControl>(element);
                if (tabControl != null)
                {
                    var column = Grid.GetColumn(tabControl);
                    if (column == cachedPane && (column == 0 || column == 2))
                    {
                        // キャッシュが有効な場合はそのまま返す
                        return cachedPane;
                    }
                    // キャッシュが無効な場合は更新
                    if (column == 0 || column == 2)
                    {
                        _paneCache[element] = column;
                        return column;
                    }
                }
            }

            // キャッシュがない、または無効な場合は、TabControlを直接検索
            var tabControlDirect = VirtualTreeUtil.FindAncestor<TabControl>(element);
            if (tabControlDirect != null)
            {
                var column = Grid.GetColumn(tabControlDirect);
                if (column == 0 || column == 2)
                {
                    // キャッシュに保存
                    _paneCache[element] = column;
                    return column;
                }
            }

            // 見つからなかった場合もキャッシュに保存（再走査を避ける）
            _paneCache[element] = -1;
            return -1;
        }

        /// <summary>
        /// 最近使用したファイルがクリックされたときに呼び出されます
        /// </summary>
        /// <param name="sender">イベントの送信元</param>
        /// <param name="e">マウスボタンイベント引数</param>
        private void RecentFile_MouseLeftButtonDown(object sender, MouseButtonEventArgs e)
        {
            var border = sender as Border;
            if (border?.DataContext is Models.FileSystemItem fileItem)
            {
                ExplorerTab? targetTab = null;

                if (ViewModel.IsSplitPaneEnabled)
                {
                    // 分割ペインモードの場合、クリックされた要素がどのペインに属しているかを判定
                    var element = border as FrameworkElement;
                    var pane = GetPaneForElement(element);
                    if (pane == 0)
                    {
                        // 左ペイン
                        targetTab = ViewModel.SelectedLeftPaneTab;
                    }
                    else if (pane == 2)
                    {
                        // 右ペイン
                        targetTab = ViewModel.SelectedRightPaneTab;
                    }
                    else
                    {
                        // 判定できない場合は、GetActiveTab()を使用
                        targetTab = GetActiveTab();
                    }
                }
                else
                {
                    // 通常モード
                    targetTab = ViewModel.SelectedTab;
                }

                if (targetTab != null)
                {
                    if (fileItem.IsDirectory)
                    {
                        targetTab.ViewModel.NavigateToPathCommand.Execute(fileItem.FullPath);
                    }
                    else
                    {
                        targetTab.ViewModel.NavigateToItemCommand.Execute(fileItem);
                    }
                    e.Handled = true;
                }
            }
        }

        #endregion

        #region ドラッグ&ドロップ

        // ドラッグ&ドロップ用の変数
        private Point _dragStartPoint;
        private bool _isDragging = false;
        private FileSystemItem? _draggedItem = null;
        private List<FileSystemItem>? _draggedItems = null;
        /// <summary>2列目以降でMouseDownした場合true。ドラッグ開始を抑止する。</summary>
        private bool _suppressDragFromNonPrimaryColumn = false;

        // ドラッグ中のテキスト表示用ポップアップ
        private System.Windows.Controls.Primitives.Popup? _dragDropTextPopup;
        private TextBlock? _dragDropTextBlock;

        // マウスドラッグでの複数選択用の変数
        private bool _isBoxSelecting = false;
        private Point _boxSelectStartPoint;
        private ListView? _boxSelectListView;
        private DataGrid? _boxSelectDataGrid;

        // タブのドラッグ&ドロップ用の変数
        private Point _tabDragStartPoint;
        private ExplorerTab? _draggedTab;
        private System.Windows.Controls.TabItem? _draggedTabItem; // ドラッグ中のTabItemを保持
        private bool _isTabDragging; // タブのドラッグ操作が進行中かどうか

        // ビジュアルツリー走査の結果をキャッシュ（パフォーマンス向上）
        private readonly Dictionary<FrameworkElement, int> _paneCache = new();
        private readonly Dictionary<ListView, System.Windows.Controls.ScrollViewer?> _scrollViewerCache = new();
        private readonly Dictionary<System.Windows.Controls.TabItem, TabControl?> _tabControlCache = new();

        // リネーム用の変数
        private FileSystemItem? _renamingItem = null;

        private bool _pendingRecycleBinRefresh = false;

        // ドラッグ&ドロップのホバー効果用の変数
        private ListViewItem? _hoverListViewItem = null;
        private System.Windows.Media.Brush? _originalListViewItemBackground = null;
        
        // DataGrid用のドラッグ&ドロップホバー効果（1列目のセルのみハイライト）
        private DataGridCell? _hoverDataGridCell = null;
        
        // DataGrid用のドラッグ&ドロップ時の行背景制御（IsMouseOverトリガーを上書き）
        private DataGrid? _hoverDataGrid = null;
        private DataGridRow? _hoverDataGridRow = null;
        
        #endregion

        #region リネーム機能

        // リネーム用の変数
        private TextBox? _renameTextBox = null;
        private TextBlock? _renameTextBlock = null;
        private ListViewItem? _renamingListViewItem = null;
        private DataGridRow? _renamingDataGridRow = null;
        private bool _isRenaming = false;
        private bool _isCommittingRename = false; // リネーム確定処理中のフラグ（重複実行を防ぐ）
        private ExplorerTab? _renamingTab = null;
        private DateTime _renameCompletedTime = DateTime.MinValue;
        private DateTime _renameStartedTime = DateTime.MinValue; // リネーム開始時刻
        private int _activePaneBeforeRename = -1; // リネーム開始前のアクティブペーン
        private string? _originalItemName = null; // リネーム開始時の元の名前（DataGridの編集モードでNameプロパティが更新される前に保存）
        private string? _originalFullPath = null; // リネーム開始時の元のフルパス（DataGridの編集モードでFullPathが更新される前に保存）

        // 遅延リネーム
        private DispatcherTimer? _renameDelayTimer;
        private static readonly TimeSpan RenameDelay = TimeSpan.FromMilliseconds(500);


        /// <summary>
        /// ListViewItemでマウスが押されたときに呼び出されます（ドラッグ開始の検出）
        /// </summary>
        /// <param name="sender">イベントの送信元</param>
        /// <param name="e">マウスボタンイベント引数</param>
        private void ListViewItem_PreviewMouseLeftButtonDown(object sender, MouseButtonEventArgs e)
        {
            _dragStartPoint = e.GetPosition(null);
            _isDragging = false;
            _draggedItem = null;
            _draggedItems = null;

            if (_isRenaming && _renamingDataGridRow != null)
            {
                if (TryCommitRenameFromClick(e.OriginalSource as DependencyObject, sender as DataGridRow))
                {
                    e.Handled = true;
                    return;
                }
            }

            // Ctrl/Shift は複数選択なので遅延リネームしない
            var modifiers = Keyboard.Modifiers;
            bool isMultiSelectMode =
                (modifiers & ModifierKeys.Control) == ModifierKeys.Control ||
                (modifiers & ModifierKeys.Shift) == ModifierKeys.Shift;

            if (isMultiSelectMode)
            {
                CancelDelayedRename();
                return;
            }

            // ダブルクリックは遅延リネームしない（1発目で予約→2発目で誤爆しないよう必ずキャンセル）
            if (e.ClickCount >= 2)
            {
                CancelDelayedRename();
                return;
            }

            // リネーム直後は遅延リネームを発火させない
            if ((DateTime.Now - _renameCompletedTime).TotalMilliseconds < 500)
            {
                CancelDelayedRename();
                return;
            }

            // sender からアイテムを取得（ListViewItem / DataGridRow を許容）
            ListViewItem? systemListViewItem = sender as ListViewItem;
            ListViewItem? uiListViewItem = sender as ListViewItem; // ※Wpf.Ui.Controls.ListViewItem のつもりなら型を直してください
            DataGridRow? dataGridRow = sender as DataGridRow;

            FileSystemItem? item = null;
            if (systemListViewItem?.DataContext is FileSystemItem systemItem)
                item = systemItem;
            else if (uiListViewItem?.DataContext is FileSystemItem uiItem)
                item = uiItem;
            else if (dataGridRow?.DataContext is FileSystemItem dataGridItem)
                item = dataGridItem;

            if (item == null)
            {
                CancelDelayedRename();
                return;
            }

            _draggedItem = item;

            // リネーム中は何もしない（遅延予約もキャンセル）
            if (_isRenaming)
            {
                CancelDelayedRename();
                return;
            }

            // 親コントロール取得
            Models.ExplorerTab? targetTab = null;

            DependencyObject? itemForParent =
                (DependencyObject?)systemListViewItem ??
                (DependencyObject?)uiListViewItem ??
                (DependencyObject?)dataGridRow;

            if (itemForParent == null)
            {
                CancelDelayedRename();
                return;
            }

            var parentListView = VirtualTreeUtil.FindAncestor<ListView>(itemForParent);
            var parentUiListView = VirtualTreeUtil.FindAncestor<ListView>(itemForParent); // Wpf.Ui.Controls.ListView のつもりなら型を直してください
            var parentDataGrid = VirtualTreeUtil.FindAncestor<DataGrid>(itemForParent);

            // 選択アイテム収集（ドラッグ用）※あなたの元ロジックを維持
            _draggedItems = new List<FileSystemItem>();

            if (parentDataGrid != null)
            {
                // 1列目選択モードのとき、2列目以降（主要領域外）をクリックした場合は選択を解除してドラッグしない
                // （DataGridDragDropBehaviorと同じ判定で、ファイル選択を覚えている状態での誤ドラッグを防ぐ）
                if (ViewModel.IsRowSelectionFirstColumnOnly &&
                    !BoxSelectBehavior.IsRowSelectionPrimaryArea(parentDataGrid, e.OriginalSource as DependencyObject))
                {
                    _suppressDragFromNonPrimaryColumn = true;
                    _draggedItem = null;
                    _draggedItems = new List<FileSystemItem>();
                    parentDataGrid.SelectedItems.Clear();
                    e.Handled = true;
                    return;
                }

                _suppressDragFromNonPrimaryColumn = false; // 1列目なのでドラッグ許可

                foreach (var si in parentDataGrid.SelectedItems)
                    if (si is FileSystemItem f) _draggedItems.Add(f);
            }
            else if (parentListView != null)
            {
                foreach (var si in parentListView.SelectedItems)
                    if (si is FileSystemItem f) _draggedItems.Add(f);
            }
            else if (parentUiListView != null)
            {
                // ViewModel から取得（元ロジック）
                if (ViewModel.IsSplitPaneEnabled)
                {
                    var pane = GetPaneForElement(parentUiListView);
                    if (pane == 0) targetTab = ViewModel.SelectedLeftPaneTab;
                    else if (pane == 2) targetTab = ViewModel.SelectedRightPaneTab;
                    else targetTab = GetActiveTab();
                }
                else
                {
                    targetTab = ViewModel.SelectedTab ?? GetActiveTab();
                }

                if (targetTab?.ViewModel != null)
                {
                    if (targetTab.ViewModel.SelectedItems is { Count: > 0 })
                    {
                        foreach (var si in targetTab.ViewModel.SelectedItems)
                            _draggedItems.Add(si);
                    }
                    else if (targetTab.ViewModel.SelectedItem != null)
                    {
                        _draggedItems.Add(targetTab.ViewModel.SelectedItem);
                    }
                    else
                    {
                        _draggedItems.Add(item);
                    }
                }
                else
                {
                    _draggedItems.Add(item);
                }
            }

            if (_draggedItems.Count == 0)
                _draggedItems.Add(item);

            // ペイン判定 + フォーカス（元ロジック）
            if (parentDataGrid != null && ViewModel.IsSplitPaneEnabled)
            {
                var pane = GetPaneForElement(parentDataGrid);
                if (pane == 0) { targetTab = ViewModel.SelectedLeftPaneTab; ViewModel.ActivePane = 0; }
                else if (pane == 2) { targetTab = ViewModel.SelectedRightPaneTab; ViewModel.ActivePane = 2; }
                else targetTab = GetActiveTab();

                parentDataGrid.Focus();
            }
            else if (parentListView != null && ViewModel.IsSplitPaneEnabled)
            {
                var pane = GetPaneForElement(parentListView);
                if (pane == 0) { targetTab = ViewModel.SelectedLeftPaneTab; ViewModel.ActivePane = 0; }
                else if (pane == 2) { targetTab = ViewModel.SelectedRightPaneTab; ViewModel.ActivePane = 2; }
                else targetTab = GetActiveTab();

                parentListView.Focus();
            }
            else if (parentUiListView != null && ViewModel.IsSplitPaneEnabled)
            {
                var pane = GetPaneForElement(parentUiListView);
                if (pane == 0) { targetTab = ViewModel.SelectedLeftPaneTab; ViewModel.ActivePane = 0; }
                else if (pane == 2) { targetTab = ViewModel.SelectedRightPaneTab; ViewModel.ActivePane = 2; }
                else targetTab = GetActiveTab();

                parentUiListView.Focus();
            }
            else
            {
                targetTab = ViewModel.SelectedTab ?? GetActiveTab();
                parentDataGrid?.Focus();
                parentListView?.Focus();
                parentUiListView?.Focus();
            }

            // すでに選択されている行をクリックした → リネーム候補
            if (parentDataGrid != null && Equals(parentDataGrid.SelectedItem, item))
            {
                _renameCandidate = true;
                _renameCandidateItem = item;
                _renameCandidateGrid = parentDataGrid;
            }
            else
            {
                _renameCandidate = false;
                _renameCandidateItem = null;
                _renameCandidateGrid = null;
                CancelDelayedRename();
            }

        }

        private void CancelDelayedRename()
        {
            _renameDelayTimer?.Stop();
                _renameDelayTimer = null;
            }


        private void ScheduleDelayedRename(DataGrid grid, FileSystemItem item)
        {
            CancelDelayedRename();

            _renameDelayTimer = new DispatcherTimer
            {
                Interval = RenameDelay
            };

            _renameDelayTimer.Tick += (s, e) =>
            {
                // 1回だけ発火
                CancelDelayedRename();

                // リネーム中なら何もしない
                if (_isRenaming) return;

                // リネーム完了直後は誤爆防止（あなたの既存変数を利用）
                if ((DateTime.Now - _renameCompletedTime).TotalMilliseconds < 500) return;

                // 選択が変わっていたらキャンセル（誤爆防止）
                if (!Equals(grid.SelectedItem, item)) return;

                // ここでリネーム開始（あなたの overload）
                StartRename(grid, item);
            };

            _renameDelayTimer.Start();
        }

        /// <summary>
        /// ListViewでマウスが移動したときに呼び出されます（ボックス選択の処理）
        /// </summary>
        private void ListView_PreviewMouseMove(object sender, MouseEventArgs e)
        {
            // このハンドラは「矩形選択（ボックス選択）」専用。
            // 通常のドラッグ&ドロップ開始（アイテム上のドラッグ）は ListViewItem/DataGridRow 側で処理するため、
            // ここで _isDragging を立てると DoDragDrop が起動しなくなります。
            if (e.LeftButton != MouseButtonState.Pressed)
            {
                EndBoxSelection();
                return;
            }

            if (!_isBoxSelecting)
                return;

            // アクティブなタブのViewModelを取得
            ExplorerTab? targetTab = null;
            FrameworkElement? targetControl = null;

            if (_boxSelectListView != null)
            {
                targetControl = _boxSelectListView;
                if (ViewModel.IsSplitPaneEnabled)
                {
                    var pane = GetPaneForElement(_boxSelectListView);
                    if (pane == 0)
                    {
                        targetTab = ViewModel.SelectedLeftPaneTab;
                    }
                    else if (pane == 2)
                    {
                        targetTab = ViewModel.SelectedRightPaneTab;
                    }
                    else
                    {
                        targetTab = GetActiveTab();
                    }
                }
                else
                {
                    targetTab = ViewModel.SelectedTab;
                }
            }
            else if (_boxSelectDataGrid != null)
            {
                targetControl = _boxSelectDataGrid;
                if (ViewModel.IsSplitPaneEnabled)
                {
                    var pane = GetPaneForElement(_boxSelectDataGrid);
                    if (pane == 0)
                    {
                        targetTab = ViewModel.SelectedLeftPaneTab;
                    }
                    else if (pane == 2)
                    {
                        targetTab = ViewModel.SelectedRightPaneTab;
                    }
                    else
                    {
                        targetTab = GetActiveTab();
                    }
                }
                else
                {
                    targetTab = ViewModel.SelectedTab;
                }
            }

            if (targetTab?.ViewModel == null || targetControl == null)
                return;

            var currentPoint = e.GetPosition(targetControl);

            // 矩形選択の範囲を計算
            var x = Math.Min(currentPoint.X, _boxSelectStartPoint.X);
            var y = Math.Min(currentPoint.Y, _boxSelectStartPoint.Y);
            var width = Math.Abs(currentPoint.X - _boxSelectStartPoint.X);
            var height = Math.Abs(currentPoint.Y - _boxSelectStartPoint.Y);

            var selectionRect = new Rect(x, y, width, height);

            // 選択範囲内のアイテムを選択
            var selectedItems = new List<FileSystemItem>();

            foreach (var item in targetTab.ViewModel.Items)
            {
                Rect itemRect;
                if (_boxSelectListView != null)
                {
                    var container = _boxSelectListView.ItemContainerGenerator.ContainerFromItem(item) as ListViewItem;
                    if (container == null) continue;
                    var topLeft = container.TranslatePoint(new Point(0, 0), targetControl);
                    itemRect = new Rect(topLeft, new Size(container.ActualWidth, container.ActualHeight));
                }
                else
                {
                    var row = _boxSelectDataGrid?.ItemContainerGenerator.ContainerFromItem(item) as DataGridRow;
                    if (row == null) continue;
                    var topLeft = row.TranslatePoint(new Point(0, 0), targetControl);
                    itemRect = new Rect(topLeft, new Size(row.ActualWidth, row.ActualHeight));
                }

                if (selectionRect.IntersectsWith(itemRect))
                    selectedItems.Add(item);
            }

            if (_boxSelectListView != null)
            {
                _boxSelectListView.SelectedItems.Clear();
                foreach (var item in selectedItems)
                    _boxSelectListView.SelectedItems.Add(item);
            }
            else if (_boxSelectDataGrid != null)
            {
                _boxSelectDataGrid.SelectedItems.Clear();
                foreach (var item in selectedItems)
                    _boxSelectDataGrid.SelectedItems.Add(item);
            }
        }

        /// <summary>
        /// ListViewでマウスボタンが離されたときに呼び出されます（ボックス選択の終了）
        /// </summary>
        private void ListView_PreviewMouseLeftButtonUp(object sender, MouseButtonEventArgs e)
        {
            if (e.ChangedButton == MouseButton.Left)
                _suppressDragFromNonPrimaryColumn = false;

            // リネーム抑止の早期returnでもキャプチャを残さない。
            bool wasBoxSelecting = EndBoxSelection();
            if (_suppressDelayedRenameOnMouseUp)
            {
                _suppressDelayedRenameOnMouseUp = false;
                CancelDelayedRename();
                _renameCandidate = false;
                _renameCandidateItem = null;
                _renameCandidateGrid = null;
                return;
            }

            // 既存：矩形選択の終了
            if (wasBoxSelecting)
            {
                // ★矩形選択は「クリック」ではないので、遅延リネーム予約はしない
                CancelDelayedRename();
                _renameCandidate = false;
                _renameCandidateItem = null;
                _renameCandidateGrid = null;
                return;
            }

            // ★ドラッグだった場合も予約しない
            if (_isDragging)
            {
                CancelDelayedRename();
                _renameCandidate = false;
                _renameCandidateItem = null;
                _renameCandidateGrid = null;
                return;
            }

            // ★候補が立っていれば、ここで初めて 500ms 後リネームを予約
            if (_renameCandidate &&
                _renameCandidateGrid != null &&
                _renameCandidateItem != null)
            {
                // リネーム直後は誤爆防止
                if ((DateTime.Now - _renameCompletedTime).TotalMilliseconds < 500)
                    return;

                ScheduleDelayedRename(_renameCandidateGrid, _renameCandidateItem);
            }
        }


        /// <summary>
        /// ListViewItemでマウスが移動したときに呼び出されます（ドラッグ開始の判定）
        /// </summary>
        /// <param name="sender">イベントの送信元</param>
        /// <param name="e">マウスイベント引数</param>
        private void ListViewItem_PreviewMouseMove(object sender, MouseEventArgs e)
        {
            // 詳細表示のD&Dは共有Behaviorに任せ、二重に開始しない。
            if (sender is DataGridRow row && VirtualTreeUtil.FindAncestor<DataGrid>(row) is DataGrid grid &&
                DataGridDragDropBehavior.GetIsEnabled(grid)) return;
            // コンテキストメニューが表示中の場合はドラッグ&ドロップを無効化
            if (_isShowingContextMenu)
            {
                // コンテキストメニュー表示中はドラッグ開始しない（ログは高頻度なので出さない）
                return;
            }

            // ボックス選択中はドラッグ&ドロップを無効化
            if (_isBoxSelecting)
                return;

            if (_draggedItem == null || _draggedItems == null || _draggedItems.Count == 0)
                return;

            if (e.LeftButton != MouseButtonState.Pressed)
            {
                _isDragging = false;
                return;
            }

            if (_draggedItems?.Any(i => i.IsNetworkResource) == true) return;
            var currentPoint = e.GetPosition(null);
            var diff = _dragStartPoint - currentPoint;

            // ドラッグ開始の閾値（5ピクセル以上移動した場合）
            if (Math.Abs(diff.X) > SystemParameters.MinimumHorizontalDragDistance ||
                Math.Abs(diff.Y) > SystemParameters.MinimumVerticalDragDistance)
            {
                if (!_isDragging)
                {
                    // 2列目以降でMouseDownした場合はドラッグを開始しない
                    if (_suppressDragFromNonPrimaryColumn)
                    {
                        _suppressDragFromNonPrimaryColumn = false;
                        return;
                    }
                    // ドラッグするアイテムがない場合はドラッグを開始しない
                    if (_draggedItems == null || _draggedItems.Count == 0)
                        return;

                    _isDragging = true;
                    var dataObject = new DataObject();
                    
                    // 内部のドラッグ＆ドロップ用（カスタム形式）
                    // 複数選択の場合は最初のアイテムを設定（後方互換性のため）
                    dataObject.SetData("FileSystemItem", _draggedItem);
                    
                    // 複数選択されたアイテムのリストを設定
                    if (_draggedItems.Count > 1)
                    {
                        dataObject.SetData("FileSystemItems", _draggedItems);
                    }
                    
                    var listView = VirtualTreeUtil.FindAncestor<ListView>(sender as DependencyObject);
                    var dataGrid = VirtualTreeUtil.FindAncestor<DataGrid>(sender as DependencyObject);
                    var sourceTab = listView != null ? GetTabForListView(listView) : (dataGrid != null ? GetTabForDataGrid(dataGrid) : null);
                    var isRecycleBinView = sourceTab?.ViewModel?.IsRecycleBinView == true;

                    if (isRecycleBinView)
                    {
                        var recycleBinService = App.Services.GetService(typeof(RecycleBinService)) as RecycleBinService;
                        var shellDataObject = recycleBinService?.CreateShellDataObjectForRecycleBinItems(_draggedItems);
                        if (shellDataObject != null)
                        {
                            // ドラッグ開始前にドラッグ元のDataGridにIsDragActiveを設定（IsMouseOverホバー効果を無効化）
                            if (dataGrid != null)
                            {
                                SetIsDragActive(dataGrid, true);
                            }
                            
                            var shellEffects = DragDrop.DoDragDrop(
                                sender as DependencyObject ?? this,
                                shellDataObject,
                                DragDropEffects.Move | DragDropEffects.Copy);
                            
                            // ドラッグ完了後にドラッグ元のDataGridのIsDragActiveをクリア
                            if (dataGrid != null)
                            {
                                SetIsDragActive(dataGrid, false);
                            }
                            
                            // ドラッグ完了後にテキストポップアップを非表示
                            HideDragDropTextPopup();
                            
                            var refreshTab = sourceTab ?? ViewModel.SelectedTab ?? GetActiveTab();
                            var recycleBinServiceForMissing = App.Services.GetService(typeof(RecycleBinService)) as RecycleBinService;
                            if (recycleBinServiceForMissing != null)
                            {
                                var missing = recycleBinServiceForMissing.GetMissingRecycleBinItems(_draggedItems);
                                if (missing.Count > 0)
                                {
                                    refreshTab?.ViewModel?.RemoveItemsFromView(missing);
                                }
                            }
                            _ = RefreshRecycleBinAfterDragAsync(refreshTab);
                            _isDragging = false;
                            _draggedItem = null;
                            _draggedItems = null;
                            return;
                        }
                    }

                    // 外部アプリケーション（デスクトップなど）へのドラッグ＆ドロップ用（標準形式）
                    var filePaths = new List<string>();
                    foreach (var draggedItem in _draggedItems)
                    {
                        if (draggedItem != null && !string.IsNullOrEmpty(draggedItem.FullPath))
                        {
                            filePaths.Add(draggedItem.FullPath);
                        }
                    }
                    
                    if (filePaths.Count > 0)
                    {
                        dataObject.SetData(DataFormats.FileDrop, filePaths.ToArray());
#if DEBUG
                        // 高頻度ログのため出力しない
#endif
                    }
                    
                    // ドラッグ開始前にドラッグ元のDataGridにIsDragActiveを設定（IsMouseOverホバー効果を無効化）
                    if (dataGrid != null)
                    {
                        SetIsDragActive(dataGrid, true);
                    }
                    
#if DEBUG
                    // 高頻度ログのため出力しない
#endif
                    var effects = DragDrop.DoDragDrop(
                        sender as DependencyObject ?? this,
                        dataObject,
                        DragDropEffects.Move | DragDropEffects.Copy);
                    
                    // ドラッグ完了後にドラッグ元のDataGridのIsDragActiveをクリア
                    if (dataGrid != null)
                    {
                        SetIsDragActive(dataGrid, false);
                    }
                    
                    // ドラッグ完了後にテキストポップアップを非表示
                    HideDragDropTextPopup();
#if DEBUG
                    // 高頻度ログのため出力しない
#endif
                    
                    // ごみ箱からのドラッグは完了後に一覧を更新
                    if (isRecycleBinView)
                    {
#if DEBUG
                        // 高頻度ログのため出力しない
#endif
                        var refreshTab = sourceTab ?? ViewModel.SelectedTab ?? GetActiveTab();
                        var recycleBinService = App.Services.GetService(typeof(RecycleBinService)) as RecycleBinService;
                        if (recycleBinService != null)
                        {
                            var missing = recycleBinService.GetMissingRecycleBinItems(_draggedItems);
                            if (missing.Count > 0)
                            {
                                refreshTab?.ViewModel?.RemoveItemsFromView(missing);
                            }
                        }
                        _ = RefreshRecycleBinAfterDragAsync(refreshTab);
                    }
                    
                    _isDragging = false;
                    _draggedItem = null;
                    _draggedItems = null;
                }
            }
        }

        /// <summary>
        /// ドロップ完了後の遅延更新（外部シェル更新待ちのため複数回実行）。
        /// </summary>
        private static async Task RefreshRecycleBinAfterDragAsync(ExplorerTab? tab)
        {
            if (tab?.ViewModel == null)
                return;

            await Task.Delay(300);
            await tab.ViewModel.Refresh(showProgressRing: false);

            await Task.Delay(700);
            await tab.ViewModel.Refresh(showProgressRing: false);
        }


        /// <summary>
        /// ListViewでドラッグオーバーされたときに呼び出されます（ホバー表示）
        /// </summary>
        /// <param name="sender">イベントの送信元</param>
        /// <param name="e">ドラッグイベント引数</param>
        private void ListView_DragOver(object sender, DragEventArgs e)
        {
            // 外部からのドラッグ＆ドロップ（DataFormats.FileDrop）または内部のドラッグ＆ドロップ（FileSystemItem）をチェック
            bool hasFileDrop = e.Data.GetDataPresent(DataFormats.FileDrop);
            bool hasFileSystemItem = e.Data.GetDataPresent("FileSystemItem") || e.Data.GetDataPresent("FileSystemItems");
            
            if (!hasFileDrop && !hasFileSystemItem)
            {
                e.Effects = DragDropEffects.None;
                e.Handled = true;
                return;
            }

            // Wpf.Ui.Controls.ListView、ListView、またはDataGridのいずれかを受け入れる
            ListView? listView = sender as Wpf.Ui.Controls.ListView;
            ListView? systemListView = sender as ListView;
            DataGrid? dataGrid = sender as DataGrid;
            
            // ListViewの場合はホバー効果を更新（DataGridはChappy側で処理）
            if (listView != null || systemListView != null)
            {
                UpdateListViewHoverItem(sender, e);
            }
            
            // 各コントロールタイプに応じてタブを取得
            ExplorerTab? dropTargetTab = null;
            if (dataGrid != null)
            {
                dropTargetTab = GetTabForDataGrid(dataGrid);
            }
            else if (systemListView != null)
            {
                dropTargetTab = GetTabForListView(systemListView);
            }
            else if (listView != null)
            {
                dropTargetTab = GetTabForListView(listView);
            }
            else if (sender is DependencyObject depObj)
            {
                // senderがコントロールでない場合、ビジュアルツリーをたどってコントロールを見つける
                dataGrid = VirtualTreeUtil.FindAncestor<DataGrid>(depObj);
                if (dataGrid != null)
                {
                    dropTargetTab = GetTabForDataGrid(dataGrid);
                }
                else
                {
                    listView = VirtualTreeUtil.FindAncestor<ListView>(depObj);
                    if (listView != null)
                    {
                        dropTargetTab = GetTabForListView(listView);
                    }
                    else
                    {
                        // Wpf.Ui.Controls.ListViewが見つからない場合、ListViewを探す
                        systemListView = VirtualTreeUtil.FindAncestor<ListView>(depObj);
                        if (systemListView != null)
                        {
                            dropTargetTab = GetTabForListView(systemListView);
                        }
                    }
                }
            }
            
            if (dropTargetTab == null || dropTargetTab.ViewModel.IsNetworkContainer)
            {
                e.Effects = DragDropEffects.None;
                e.Handled = true;
                return;
            }

            // ドロップ先のコントロールを取得（point計算用）
            DependencyObject? controlForPoint = dataGrid as DependencyObject ?? listView as DependencyObject ?? systemListView as DependencyObject;
            if (controlForPoint == null)
            {
                e.Effects = DragDropEffects.None;
                e.Handled = true;
                return;
            }

            var point = e.GetPosition(controlForPoint as IInputElement ?? throw new InvalidOperationException());
            object? item = null;
            DependencyObject? hitSource = null;
            if (dataGrid != null)
            {
                item = GetItemAtPointWithHitSource(dataGrid, point, out hitSource);
                // DataGridのホバー効果を更新（1列目のセルのみハイライト）
                UpdateDataGridHoverCell(dataGrid, hitSource, item);
            }
            else if (listView != null)
            {
                item = GetItemAtPoint(listView, point);
            }
            else if (systemListView != null)
            {
                item = GetItemAtPoint(systemListView, point);
            }

            string? sourcePath = null;
            string? destinationPath = null;

            sourcePath = FileDropInput.GetPaths(e.Data).FirstOrDefault();

            if (string.IsNullOrEmpty(sourcePath))
            {
                e.Effects = DragDropEffects.None;
                e.Handled = true;
                return;
            }

            // ドロップ先のパスを取得
            // 1列目選択モードのとき、DataGrid上でフォルダーへのドロップは1列目のみ許可
            bool isOnPrimaryArea = dataGrid == null || 
                                   Chappy.Wpf.Controls.Behaviors.BoxSelectBehavior.IsRowSelectionPrimaryArea(dataGrid, hitSource);
            
            // フォルダー行の1列目：フォルダーにドロップ
            if (item is FileSystemItem fileItem && fileItem.IsDirectory && isOnPrimaryArea)
            {
                destinationPath = fileItem.FullPath;
            }
            else
            {
                // フォルダー行の2列目以降、ファイル行、空の領域：現在のディレクトリにドロップ
                // DragOverイベントでは重い処理（Directory.Exists）を避けるため、
                // ViewModelのCurrentPathをそのまま使用（存在確認はDrop時に実行）
                var currentPath = dropTargetTab.ViewModel?.CurrentPath;
                if (!string.IsNullOrEmpty(currentPath))
                {
                    destinationPath = currentPath;
                }
            }
            
            if (!string.IsNullOrEmpty(destinationPath))
            {
                // 同一フォルダーでも通常のドラッグ表示を保ち、行の境界で禁止カーソルへ切り替えない。
                // 実際に操作するかどうかは Drop 時に判定する。
                e.Effects = FileDropInput.GetEffect(sourcePath, destinationPath, e.KeyStates, e.AllowedEffects);
                bool isCopy = e.Effects == DragDropEffects.Copy;
                e.Handled = true;
                if (e.Effects == DragDropEffects.None)
                {
                    ClearDataGridHoverCell();
                    HideDragDropTextPopup();
                    return;
                }

                if (ViewModels.Pages.ExplorerPageViewModel.IsNoOpDrop(sourcePath, destinationPath))
                {
                    ClearDataGridHoverCell();
                    HideDragDropTextPopup();
                    return;
                }
                
                // DataGrid上の場合、ドロップ先を示すテキストをホバー表示
                if (dataGrid != null)
                {
                    // スクリーン座標を取得
                    var screenPos = dataGrid.PointToScreen(point);
                    
                    // フォルダー名を取得
                    var folderName = System.IO.Path.GetFileName(destinationPath);
                    if (string.IsNullOrEmpty(folderName))
                    {
                        // ルートドライブの場合（例: "C:\"）
                        folderName = destinationPath;
                    }
                    
                    // 多言語化: 「{フォルダー名} へ移動」または「{フォルダー名} へコピー」の形式で表示
                    // MoveToFolder / CopyToFolder キーを使用（例: "{0} へ移動" / "Move to {0}"）
                    var text = isCopy 
                        ? string.Format(Helpers.LocalizationHelper.GetString("CopyToFolder") ?? "{0} へコピー", folderName)
                        : string.Format(Helpers.LocalizationHelper.GetString("MoveToFolder") ?? "{0} へ移動", folderName);
                    ShowDragDropTextPopup(text, screenPos);
                }
                else
                {
                    HideDragDropTextPopup();
                }
            }
            else
            {
                e.Effects = DragDropEffects.None;
                e.Handled = true;
                HideDragDropTextPopup();
            }
        }

        /// <summary>
        /// ListViewでドラッグが開始されたときに呼び出されます（ホバー効果の適用）
        /// </summary>
        /// <param name="sender">イベントの送信元</param>
        /// <param name="e">ドラッグイベント引数</param>
        private void ListView_DragEnter(object sender, DragEventArgs e)
        {
            UpdateListViewHoverItem(sender, e);
        }

        /// <summary>
        /// ListViewでドラッグが離れたときに呼び出されます（ホバー効果のクリア）
        /// </summary>
        /// <param name="sender">イベントの送信元</param>
        /// <param name="e">ドラッグイベント引数</param>
        private void ListView_DragLeave(object sender, DragEventArgs e)
        {
            ClearListViewHoverItem();
            ClearDataGridHoverCell();
            HideDragDropTextPopup();
        }

        /// <summary>
        /// ListViewのホバー効果を更新します
        /// </summary>
        private void UpdateListViewHoverItem(object sender, DragEventArgs e)
        {
            // ListViewItemを見つける
            ListViewItem? listViewItem = null;
            if (e.OriginalSource is DependencyObject depObj)
            {
                listViewItem = VirtualTreeUtil.FindAncestor<ListViewItem>(depObj);
            }

            // 同じアイテムの場合は何もしない
            if (_hoverListViewItem == listViewItem) return;

            // 前のアイテムのホバー効果をクリア
            ClearListViewHoverItem();

            // 新しいアイテムにホバー効果を適用
            if (listViewItem != null)
            {
                _hoverListViewItem = listViewItem;
                _originalListViewItemBackground = listViewItem.Background;

                // ホバー効果として背景色を変更（薄い青色）
                var hoverBrush = new System.Windows.Media.SolidColorBrush(
                    System.Windows.Media.Color.FromArgb(0x40, 0x00, 0x7A, 0xCC));
                hoverBrush.Freeze();
                listViewItem.Background = hoverBrush;
            }
        }

        /// <summary>
        /// ListViewのホバー効果をクリアします
        /// </summary>
        private void ClearListViewHoverItem()
        {
            if (_hoverListViewItem != null && _originalListViewItemBackground != null)
            {
                _hoverListViewItem.Background = _originalListViewItemBackground;
                _hoverListViewItem = null;
                _originalListViewItemBackground = null;
            }
        }

        /// <summary>
        /// DataGridのドラッグ&ドロップ時のホバー効果を更新します（1列目のセルのみハイライト、行全体のエフェクトを抑制）
        /// </summary>
        /// <param name="dataGrid">対象のDataGrid</param>
        /// <param name="hitSource">HitTestで取得した要素</param>
        /// <param name="item">ホバー中のアイテム</param>
        private void UpdateDataGridHoverCell(DataGrid dataGrid, DependencyObject? hitSource, object? item)
        {
            // DataGridが変わった場合、前のDataGridのIsDragActiveをクリア
            if (_hoverDataGrid != dataGrid)
            {
                if (_hoverDataGrid != null)
                {
                    SetIsDragActive(_hoverDataGrid, false);
                }
                _hoverDataGrid = dataGrid;
                // 新しいDataGridにIsDragActiveを設定（すべての行のIsMouseOverホバー効果を無効化）
                SetIsDragActive(dataGrid, true);
            }
            
            // HitSourceから行を取得
            DataGridRow? targetRow = hitSource != null ? VirtualTreeUtil.FindAncestor<DataGridRow>(hitSource) : null;
            DataGridCell? targetCell = null;
            
            // 1列目にホバーしているかどうかを判定
            bool isOnPrimaryArea = Chappy.Wpf.Controls.Behaviors.BoxSelectBehavior.IsRowSelectionPrimaryArea(dataGrid, hitSource);

            // フォルダーの場合で、かつ1列目にホバーしている場合のみセルをハイライト
            if (item is FileSystemItem fileItem && fileItem.IsDirectory && targetRow != null && isOnPrimaryArea)
            {
                // 1列目のセルを取得
                var firstColumn = Chappy.Wpf.Controls.Behaviors.BoxSelectBehavior.GetFirstVisibleColumn(dataGrid);
                if (firstColumn != null)
                {
                    var cellContent = firstColumn.GetCellContent(targetRow);
                    if (cellContent != null)
                    {
                        targetCell = VirtualTreeUtil.FindAncestor<DataGridCell>(cellContent);
                    }
                }
            }

            // 行が変わった場合、前の行の状態をクリア
            if (_hoverDataGridRow != targetRow)
            {
                // 前の行のすべてのセルの背景をクリア
                ClearAllCellBackgrounds(_hoverDataGridRow);
                
                // 前の行の背景をクリア
                if (_hoverDataGridRow != null)
                {
                    _hoverDataGridRow.ClearValue(DataGridRow.BackgroundProperty);
                }
                _hoverDataGridRow = targetRow;

                // 新しい行の背景を透明に設定
                if (targetRow != null)
                {
                    // 背景を透明に設定（SetValueでローカル値として設定し、スタイルトリガーより優先）
                    targetRow.SetValue(DataGridRow.BackgroundProperty, System.Windows.Media.Brushes.Transparent);
                    // すべてのセルの背景も透明に設定（IsMouseOverのスタイルを上書き）
                    SetAllCellBackgroundsTransparent(targetRow, targetCell);
                }
            }
            else if (targetRow != null)
            {
                // 同じ行内でセルが変わった場合、セルの背景を更新
                SetAllCellBackgroundsTransparent(targetRow, targetCell);
            }

            // セルが変わった場合、ホバー効果を更新
            if (_hoverDataGridCell != targetCell)
            {
                // 前のセルのホバー効果をクリア
                if (_hoverDataGridCell != null)
                {
                    _hoverDataGridCell.SetValue(DataGridCell.BackgroundProperty, System.Windows.Media.Brushes.Transparent);
                }
                _hoverDataGridCell = targetCell;

                // 新しいセルにホバー効果を適用（1列目のフォルダーのみ）
                if (targetCell != null)
                {
                    // カラーテーマのAccentFillColorDefaultBrushを使用
                    var hoverBrush = Application.Current.TryFindResource("AccentFillColorDefaultBrush") as System.Windows.Media.Brush
                        ?? CreateFallbackHoverBrush();
                    targetCell.SetValue(DataGridCell.BackgroundProperty, hoverBrush);
                }
            }
        }
        
        /// <summary>
        /// テーマカラーが見つからない場合のフォールバックブラシを作成します
        /// </summary>
        private static System.Windows.Media.SolidColorBrush CreateFallbackHoverBrush()
        {
            var brush = new System.Windows.Media.SolidColorBrush(
                System.Windows.Media.Color.FromArgb(0x80, 0x00, 0x7A, 0xCC));
            brush.Freeze();
            return brush;
        }
        
        /// <summary>
        /// 行のすべてのセルの背景を処理します
        /// </summary>
        /// <param name="row">対象の行（nullの場合は何もしない）</param>
        /// <param name="excludeCell">処理から除外するセル（nullの場合はすべて処理）</param>
        /// <param name="clear">true: ClearValue、false: 透明に設定</param>
        private static void ProcessAllCellBackgrounds(DataGridRow? row, DataGridCell? excludeCell, bool clear)
        {
            if (row == null) return;
            
            var cellsPresenter = VirtualTreeUtil.FindDescendant<DataGridCellsPresenter>(row);
            if (cellsPresenter == null) return;
            
            for (int i = 0; i < cellsPresenter.Items.Count; i++)
            {
                if (cellsPresenter.ItemContainerGenerator.ContainerFromIndex(i) is DataGridCell cell && cell != excludeCell)
                {
                    if (clear)
                        cell.ClearValue(DataGridCell.BackgroundProperty);
                    else
                        cell.SetValue(DataGridCell.BackgroundProperty, System.Windows.Media.Brushes.Transparent);
                }
            }
        }
        
        /// <summary>
        /// 行のすべてのセルの背景を透明に設定します（ハイライト対象のセルは除く）
        /// </summary>
        private static void SetAllCellBackgroundsTransparent(DataGridRow row, DataGridCell? highlightCell)
            => ProcessAllCellBackgrounds(row, highlightCell, clear: false);
        
        /// <summary>
        /// 行のすべてのセルの背景設定をクリアします
        /// </summary>
        private static void ClearAllCellBackgrounds(DataGridRow? row)
            => ProcessAllCellBackgrounds(row, excludeCell: null, clear: true);

        /// <summary>
        /// DataGridのドラッグ&ドロップ時のホバー効果をクリアします
        /// </summary>
        private void ClearDataGridHoverCell()
        {
            // DataGridのIsDragActiveをクリア
            if (_hoverDataGrid != null)
            {
                SetIsDragActive(_hoverDataGrid, false);
                _hoverDataGrid = null;
            }
            
            // すべてのセルの背景をクリア
            ClearAllCellBackgrounds(_hoverDataGridRow);
            
            // 行の背景をクリア
            if (_hoverDataGridRow != null)
            {
                _hoverDataGridRow.ClearValue(DataGridRow.BackgroundProperty);
            }
            _hoverDataGridRow = null;
            _hoverDataGridCell = null;
        }

        /// <summary>
        /// ListViewでドロップされたときに呼び出されます（ファイル移動またはコピー）
        /// </summary>
        /// <param name="sender">イベントの送信元</param>
        /// <param name="e">ドラッグイベント引数</param>
        private async void ListView_Drop(object sender, DragEventArgs e)
        {
            // ホバー効果をクリア
            ClearListViewHoverItem();
            ClearDataGridHoverCell();
            HideDragDropTextPopup();

            // 外部からのドラッグ＆ドロップ（DataFormats.FileDrop）または内部のドラッグ＆ドロップ（FileSystemItem）をチェック
            bool hasFileDrop = e.Data.GetDataPresent(DataFormats.FileDrop);
            bool hasFileSystemItem = e.Data.GetDataPresent("FileSystemItem") || e.Data.GetDataPresent("FileSystemItems");
            
            if (!hasFileDrop && !hasFileSystemItem)
            {
                return;
            }

            // 受理したD&DはOS標準処理にフォールバックさせない（(1)(2)…の別名コピー等が発生し得るため）
            // 以降で失敗しても、FastExplorer側で一貫した動作（統合/上書き確認）を担保する。
            e.Handled = true;

            // Wpf.Ui.Controls.ListView、ListView、またはDataGridのいずれかを受け入れる
            ListView? listView = sender as ListView;
            ListView? systemListView = sender as ListView;
            DataGrid? dataGrid = sender as DataGrid;
            
            // 各コントロールタイプに応じてタブを取得
            ExplorerTab? dropTargetTab = null;
            if (dataGrid != null)
            {
                dropTargetTab = GetTabForDataGrid(dataGrid);
            }
            else if (systemListView != null)
            {
                dropTargetTab = GetTabForListView(systemListView);
            }
            else if (listView != null)
            {
                dropTargetTab = GetTabForListView(listView);
            }
            else if (sender is DependencyObject depObj)
            {
                // senderがコントロールでない場合、ビジュアルツリーをたどってコントロールを見つける
                dataGrid = VirtualTreeUtil.FindAncestor<DataGrid>(depObj);
                if (dataGrid != null)
                {
                    dropTargetTab = GetTabForDataGrid(dataGrid);
                }
                else
                {
                    listView = VirtualTreeUtil.FindAncestor<ListView>(depObj);
                    if (listView != null)
                    {
                        dropTargetTab = GetTabForListView(listView);
                    }
                    else
                    {
                        // Wpf.Ui.Controls.ListViewが見つからない場合、ListViewを探す
                        systemListView = VirtualTreeUtil.FindAncestor<ListView>(depObj);
                        if (systemListView != null)
                        {
                            dropTargetTab = GetTabForListView(systemListView);
                        }
                    }
                }
            }
            
            if (dropTargetTab == null || dropTargetTab.ViewModel.IsNetworkContainer)
            {
                return;
            }

            // マウス位置にあるアイテムを取得
            DependencyObject? controlForPoint = dataGrid as DependencyObject ?? listView as DependencyObject ?? systemListView as DependencyObject;
            if (controlForPoint == null)
            {
                return;
            }

            var point = e.GetPosition(controlForPoint as IInputElement ?? throw new InvalidOperationException());
            
            // HitTest を使って hitSource を取得
            DependencyObject? hitSource = null;
            object? dropTarget = null;
            if (dataGrid != null)
            {
                dropTarget = GetItemAtPointWithHitSource(dataGrid, point, out hitSource);
            }
            else if (listView != null)
            {
                dropTarget = GetItemAtPoint(listView, point);
            }
            else if (systemListView != null)
            {
                dropTarget = GetItemAtPoint(systemListView, point);
            }

            // 最後の DragOver は別ペインの場合もあるため、実際のドロップ位置から計算する。
            string? destinationPath = null;
            
            // 1列目選択モードでは、フォルダーへのドロップは1列目のみ許可する。
            bool isOnPrimaryArea = dataGrid == null ||
                Chappy.Wpf.Controls.Behaviors.BoxSelectBehavior.IsRowSelectionPrimaryArea(dataGrid, hitSource);

            if (dropTarget is FileSystemItem fileItem && fileItem.IsDirectory && isOnPrimaryArea)
            {
                destinationPath = fileItem.FullPath;
            }
            else
            {
                // ファイル行・2列目以降・空領域は、ドロップ先ペインの現在のディレクトリ。
                destinationPath = dropTargetTab.ViewModel?.CurrentPath;
            }

            if (string.IsNullOrEmpty(destinationPath))
            {
                e.Handled = true;
                return;
            }

            var sourcePaths = FileDropInput.GetPaths(e.Data);
            string? firstSourcePath = sourcePaths.FirstOrDefault();

            if (sourcePaths.Count == 0 || string.IsNullOrEmpty(firstSourcePath))
            {
                e.Handled = true;
                return;
            }

            sourcePaths.RemoveAll(path => ViewModels.Pages.ExplorerPageViewModel.IsNoOpDrop(path, destinationPath) ||
                FileDropInput.GetEffect(path, destinationPath, e.KeyStates, e.AllowedEffects) == DragDropEffects.None);
            if (sourcePaths.Count == 0)
            {
                e.Effects = DragDropEffects.None;
                return;
            }
            firstSourcePath = sourcePaths[0];

            // e.Effectsを再計算（DragOverで設定された値が正しく反映されない場合に備えて）
            // ドライブが異なる場合はコピー、同じ場合は移動
            e.Effects = FileDropInput.GetEffect(firstSourcePath, destinationPath, e.KeyStates, e.AllowedEffects);
            if (e.Effects == DragDropEffects.None) return;
            bool forceCopy = FileDropInput.ForceCopy(e.KeyStates, e.AllowedEffects);

#if DEBUG
            // ドロップは頻度が高くないが、通常運用では不要なためログは出さない
#endif

            // ViewModelのメソッドを使用してドロップ処理を実行
            // 各項目のドライブを個別に判定する。e.Effects は代表項目の表示にのみ使う。
            bool anySuccess = await ViewModel.DropItemsAsync(sourcePaths, destinationPath, isCopy: forceCopy);

            // FileSystemWatcherが自動的にファイル変更を検知して更新するため、明示的なRefreshは不要
            // ドロップ先のタブと移動元のディレクトリを開いているタブは、FileSystemWatcherが監視しているため
            // ファイルやフォルダーの変更が検出されると自動的にListViewが更新される
            //
            // anySuccess が false の場合も OS に処理を渡さない（予期しない別名コピー等を防ぐ）
            // e.Handled は冒頭で true に設定済み。
        }

        /// <summary>
        /// 指定されたポイントにあるListViewItemのDataContextを取得します（ListView用）
        /// </summary>
        /// <param name="listView">ListView</param>
        /// <param name="point">ポイント</param>
        /// <returns>DataContext、見つからない場合はnull</returns>
        private object? GetItemAtPoint(ListView listView, Point point)
        {
            var hitTestResult = VisualTreeHelper.HitTest(listView, point);
            if (hitTestResult == null)
                return null;

            var dependencyObject = hitTestResult.VisualHit;
            while (dependencyObject != null && dependencyObject != listView)
            {
                if (dependencyObject is ListViewItem listViewItem)
                {
                    return listViewItem.DataContext;
                }
                dependencyObject = VisualTreeHelper.GetParent(dependencyObject);
            }

            return null;
        }

        /// <summary>
        /// 指定されたポイントにあるDataGridRowのDataContextを取得します
        /// </summary>
        /// <param name="dataGrid">DataGrid</param>
        /// <param name="point">ポイント</param>
        /// <returns>DataContext、見つからない場合はnull</returns>
        private object? GetItemAtPoint(DataGrid dataGrid, Point point)
        {
            var hitTestResult = VisualTreeHelper.HitTest(dataGrid, point);
            if (hitTestResult == null)
                return null;

            var dependencyObject = hitTestResult.VisualHit;
            while (dependencyObject != null && dependencyObject != dataGrid)
            {
                if (dependencyObject is DataGridRow dataGridRow)
                {
                    return dataGridRow.DataContext;
                }
                dependencyObject = VisualTreeHelper.GetParent(dependencyObject);
            }

            return null;
        }

        /// <summary>
        /// 指定されたポイントにあるDataGridRowのDataContextとヒットソースを取得します
        /// </summary>
        /// <param name="dataGrid">DataGrid</param>
        /// <param name="point">ポイント</param>
        /// <param name="hitSource">ヒットしたDependencyObject（1列目判定用）</param>
        /// <returns>DataContext、見つからない場合はnull</returns>
        private object? GetItemAtPointWithHitSource(DataGrid dataGrid, Point point, out DependencyObject? hitSource)
        {
            hitSource = null;
            var hitTestResult = VisualTreeHelper.HitTest(dataGrid, point);
            if (hitTestResult == null)
                return null;

            hitSource = hitTestResult.VisualHit;
            var dependencyObject = hitTestResult.VisualHit;
            while (dependencyObject != null && dependencyObject != dataGrid)
            {
                if (dependencyObject is DataGridRow dataGridRow)
                {
                    return dataGridRow.DataContext;
                }
                dependencyObject = VisualTreeHelper.GetParent(dependencyObject);
            }

            return null;
        }

        /// <summary>
        /// ドラッグ中のテキスト表示用ポップアップを表示・更新します
        /// </summary>
        /// <param name="text">表示するテキスト（「移動」「コピー」など）</param>
        /// <param name="screenPosition">スクリーン座標でのマウス位置</param>
        private void ShowDragDropTextPopup(string text, Point screenPosition)
        {
            if (_dragDropTextPopup == null)
            {
                _dragDropTextBlock = new TextBlock
                {
                    Padding = new Thickness(8, 4, 8, 4),
                    Background = new SolidColorBrush(Color.FromArgb(230, 45, 45, 45)),
                    Foreground = Brushes.White,
                    FontSize = 12,
                    FontWeight = FontWeights.Medium,
                };
                
                var border = new Border
                {
                    Child = _dragDropTextBlock,
                    CornerRadius = new CornerRadius(4),
                    BorderBrush = new SolidColorBrush(Color.FromArgb(100, 255, 255, 255)),
                    BorderThickness = new Thickness(1),
                    Effect = new System.Windows.Media.Effects.DropShadowEffect
                    {
                        BlurRadius = 8,
                        ShadowDepth = 2,
                        Opacity = 0.5
                    }
                };

                _dragDropTextPopup = new System.Windows.Controls.Primitives.Popup
                {
                    Child = border,
                    AllowsTransparency = true,
                    Placement = System.Windows.Controls.Primitives.PlacementMode.Absolute,
                    IsHitTestVisible = false,
                    PopupAnimation = System.Windows.Controls.Primitives.PopupAnimation.None,
                };
            }

            _dragDropTextBlock!.Text = text;
            
            // マウスカーソルの右下に表示（カーソルに被らないように少しオフセット）
            _dragDropTextPopup.HorizontalOffset = screenPosition.X + 20;
            _dragDropTextPopup.VerticalOffset = screenPosition.Y + 20;
            _dragDropTextPopup.IsOpen = true;
        }

        /// <summary>
        /// ドラッグ中のテキスト表示用ポップアップを非表示にします
        /// </summary>
        private void HideDragDropTextPopup()
        {
            if (_dragDropTextPopup != null)
            {
                _dragDropTextPopup.IsOpen = false;
            }
        }

        /// <summary>
        /// DataGridのドロップ完了後に呼び出されるコールバック
        /// ホバー効果とポップアップをクリアします
        /// </summary>
        private void OnDataGridDropComplete()
        {
            ClearDataGridHoverCell();
            HideDragDropTextPopup();
        }
        
        /// <summary>
        /// 一覧へフォーカスを移し、2列目クリック時はドラッグを抑止する。
        /// ExplorerPageはDataGridの親のためトンネリングで先に届く。
        /// handledEventsToo:true で登録しているため、他でHandledされていても必ず実行される。
        /// </summary>
        private void ExplorerPage_PreviewMouseLeftButtonDown_PrepareFileListInput(object sender, MouseButtonEventArgs e)
        {
            var source = e.OriginalSource as DependencyObject;
            // The grid's box-selection handler can consume the button event before
            // even its PreviewMouseDown handler runs. Focus at the page ancestor.
            if (!_isShowingContextMenu && e.ClickCount == 1 && !BoxSelectionHitTest.IsInteractiveSource(source))
            {
                ItemsControl? fileList = VirtualTreeUtil.FindAncestor<DataGrid>(source);
                fileList ??= VirtualTreeUtil.FindAncestor<ListView>(source);
                fileList?.Focus();
            }

            if (!ViewModel.IsRowSelectionFirstColumnOnly)
                return;

            var dataGrid = VirtualTreeUtil.FindAncestor<DataGrid>(source);
            if (dataGrid == null)
                return;
            if (BoxSelectBehavior.IsRowSelectionPrimaryArea(dataGrid, source))
                return;

            _suppressDragFromNonPrimaryColumn = true;
            _draggedItem = null;
            _draggedItems = new List<FileSystemItem>();
        }

        /// <summary>
        /// MouseUpで_suppressDragFromNonPrimaryColumnをリセット。次回のクリックに備える。
        /// </summary>
        private void ExplorerPage_PreviewMouseLeftButtonUp_ResetDragSuppress(object sender, MouseButtonEventArgs e)
        {
            if (e.ChangedButton == MouseButton.Left)
            {
                _suppressDragFromNonPrimaryColumn = false;
                // 子要素がMouseUpを処理済みにしても終了処理は必ず実行する。
                EndBoxSelection();
            }
        }

        private bool EndBoxSelection()
        {
            bool wasSelecting = _isBoxSelecting;
            var listView = _boxSelectListView;
            var dataGrid = _boxSelectDataGrid;
            // ReleaseMouseCaptureのLostMouseCaptureで再入する前に状態を解除する。
            _isBoxSelecting = false;
            _boxSelectListView = null;
            _boxSelectDataGrid = null;
            if (listView?.IsMouseCaptured == true) listView.ReleaseMouseCapture();
            if (dataGrid?.IsMouseCaptured == true) dataGrid.ReleaseMouseCapture();
            if (wasSelecting)
            {
                CancelDelayedRename();
                _renameCandidate = false;
                _renameCandidateItem = null;
                _renameCandidateGrid = null;
            }
            return wasSelecting;
        }

        private void ExplorerPage_LostBoxSelectionCapture(object sender, MouseEventArgs e)
        {
            if (ReferenceEquals(e.OriginalSource, _boxSelectListView) ||
                ReferenceEquals(e.OriginalSource, _boxSelectDataGrid))
                EndBoxSelection();
        }

        /// <summary>
        /// すべてのDataGridにドロップ完了コールバックを設定します
        /// </summary>
        private void SetDropCompleteCallbackForAllDataGrids()
        {
            // ビジュアルツリーを検索してすべてのDataGridにコールバックを設定
            SetDropCompleteCallbackRecursive(this);
        }
        
        private void SetDropCompleteCallbackRecursive(DependencyObject parent)
        {
            int childCount = System.Windows.Media.VisualTreeHelper.GetChildrenCount(parent);
            for (int i = 0; i < childCount; i++)
            {
                var child = System.Windows.Media.VisualTreeHelper.GetChild(parent, i);
                if (child is DataGrid dataGrid)
                {
                    // DataGridDragDropBehaviorが有効なDataGridにのみコールバックを設定
                    if (Chappy.Wpf.Controls.Behaviors.DataGridDragDropBehavior.GetIsEnabled(dataGrid))
                    {
                        Chappy.Wpf.Controls.Behaviors.DataGridDragDropBehavior.SetOnDropComplete(dataGrid, () =>
                        {
                            OnDataGridDropComplete();
                            var tab = GetTabForDataGrid(dataGrid);
                            if (tab?.ViewModel.IsRecycleBinView == true) _ = RefreshRecycleBinAfterDragAsync(tab);
                        });
                    }
                }
                // 再帰的に子要素を検索
                SetDropCompleteCallbackRecursive(child);
            }
        }

        /// <summary>
        /// ListViewから対応するExplorerTabを取得します
        /// </summary>
        private ExplorerTab? GetTabForListView(ListView listView)
        {
            // 方法1: 分割ペインモードの場合、TabControlから判定（最も確実）
            if (ViewModel.IsSplitPaneEnabled)
            {
                // TabControlを探して、左ペインか右ペインかを判定
                var tabControl = VirtualTreeUtil.FindAncestor<TabControl>(listView);
                if (tabControl != null)
                {
                    // 親のGridを探して、GridのColumnを確認（最も確実な方法）
                    var parentGrid = VirtualTreeUtil.FindAncestor<Grid>(tabControl);
                    if (parentGrid != null)
                    {
                        var column = Grid.GetColumn(tabControl);
                        // 左ペインは0、右ペインは2
                        if (column == 0)
                        {
                            return ViewModel.SelectedLeftPaneTab;
                        }
                        else if (column == 2)
                        {
                            return ViewModel.SelectedRightPaneTab;
                        }
                    }
                    
                    // TabControlのItemsSourceから判定（フォールバック）
                    var itemsSource = tabControl.ItemsSource;
                    if (itemsSource != null)
                    {
                        if (ReferenceEquals(itemsSource, ViewModel.LeftPaneTabs))
                        {
                            return ViewModel.SelectedLeftPaneTab;
                        }
                        else if (ReferenceEquals(itemsSource, ViewModel.RightPaneTabs))
                        {
                            return ViewModel.SelectedRightPaneTab;
                        }
                    }
                }
            }

            // 方法2: ListViewのDataContextから直接取得
            if (listView.DataContext is ExplorerTab tabFromDataContext)
            {
                return tabFromDataContext;
            }

            // 方法3: ビジュアルツリーをたどって、DataContextがExplorerTabである要素を探す
            var current = listView as DependencyObject;
            while (current != null)
            {
                if (current is FrameworkElement frameworkElement && frameworkElement.DataContext is ExplorerTab tab)
                {
                    return tab;
                }
                
                if (current is ContentControl contentControl)
                {
                    if (contentControl.DataContext is ExplorerTab tab2)
                    {
                        return tab2;
                    }
                    if (contentControl.Content is ExplorerTab tab3)
                    {
                        return tab3;
                    }
                }

                if (current is Grid grid && grid.DataContext is ExplorerTab tab4)
                {
                    return tab4;
                }

                current = VisualTreeHelper.GetParent(current);
            }
            
            return GetActiveTab();
        }

        /// <summary>
        /// DataGridから対応するExplorerTabを取得します
        /// </summary>
        /// <param name="dataGrid">DataGrid</param>
        /// <returns>ExplorerTab、見つからない場合はnull</returns>
        private ExplorerTab? GetTabForDataGrid(DataGrid dataGrid)
        {
            // 方法1: 分割ペインモードの場合、TabControlから判定（最も確実）
            if (ViewModel.IsSplitPaneEnabled)
            {
                // TabControlを探して、左ペインか右ペインかを判定
                var tabControl = VirtualTreeUtil.FindAncestor<TabControl>(dataGrid);
                if (tabControl != null)
                {
                    // 親のGridを探して、GridのColumnを確認（最も確実な方法）
                    var parentGrid = VirtualTreeUtil.FindAncestor<Grid>(tabControl);
                    if (parentGrid != null)
                    {
                        var column = Grid.GetColumn(tabControl);
                        // 左ペインは0、右ペインは2
                        if (column == 0)
                        {
                            return ViewModel.SelectedLeftPaneTab;
                        }
                        else if (column == 2)
                        {
                            return ViewModel.SelectedRightPaneTab;
                        }
                    }
                    
                    // TabControlのItemsSourceから判定（フォールバック）
                    var itemsSource = tabControl.ItemsSource;
                    if (itemsSource != null)
                    {
                        if (ReferenceEquals(itemsSource, ViewModel.LeftPaneTabs))
                        {
                            return ViewModel.SelectedLeftPaneTab;
                        }
                        else if (ReferenceEquals(itemsSource, ViewModel.RightPaneTabs))
                        {
                            return ViewModel.SelectedRightPaneTab;
                        }
                    }
                }
            }

            // 方法2: DataGridのDataContextから直接取得
            if (dataGrid.DataContext is ExplorerTab tabFromDataContext)
            {
                return tabFromDataContext;
            }

            // 方法3: ビジュアルツリーをたどって、DataContextがExplorerTabである要素を探す
            var current = dataGrid as DependencyObject;
            while (current != null)
            {
                if (current is FrameworkElement frameworkElement && frameworkElement.DataContext is ExplorerTab tab)
                {
                    return tab;
                }
                
                if (current is ContentControl contentControl)
                {
                    if (contentControl.DataContext is ExplorerTab tab2)
                    {
                        return tab2;
                    }
                    if (contentControl.Content is ExplorerTab tab3)
                    {
                        return tab3;
                    }
                }

                if (current is Grid grid && grid.DataContext is ExplorerTab tab4)
                {
                    return tab4;
                }

                current = VisualTreeHelper.GetParent(current);
            }
            
            return GetActiveTab();
        }

        #endregion

        #region コンテキストメニュー

        /// <summary>
        /// PreviewMouseRightButtonUpイベントハンドラー（OSのメニューを防ぐため）
        /// </summary>
        private void ListViewItem_PreviewMouseRightButtonUp_Handler(object sender, MouseButtonEventArgs e)
        {
            // PreviewMouseRightButtonDownで処理済みの場合は、PreviewMouseRightButtonUpも処理済みにする
            // これにより、OSのメニューが表示されるのを防ぐ
            // ただし、空領域（アイテムのない列）をクリックした場合は、ListView_MouseRightButtonUpで処理するため、処理済みにしない
            if (_isShowingContextMenu || (_previewMouseRightButtonDownHandled && !_clickedOnEmptyColumnArea))
            {
                e.Handled = true;
            }
            else if (_clickedOnEmptyColumnArea)
            {
            }
            else
            {
                // メニューが開いていない場合でも、PreviewMouseRightButtonDownで処理済みの可能性があるため、
                // イベントを処理済みとしてマークしない（OSのメニューを表示するため）
                // ただし、メニューが開く直前の場合は、イベントを処理済みとしてマークする
            }
        }

        /// <summary>
        /// クリック位置が実際の列コンテンツ（TextBlock、Image、StackPanelなど）の上にあるかどうかを判定します
        /// GridViewRowPresenterやListViewItem自体をクリックした場合、または列の右端の空き領域をクリックした場合は、空領域として扱います
        /// </summary>
        /// <param name="originalSource">クリックされた要素</param>
        /// <param name="listViewItem">クリックされたListViewItem（nullの場合はoriginalSourceから判定）</param>
        /// <param name="e">マウスイベント引数（nullの場合は位置判定をスキップ）</param>
        /// <returns>列コンテンツの上にある場合はtrue、それ以外（空領域）の場合はfalse</returns>
        private bool IsClickOnColumnContent(object? originalSource, ListViewItem? listViewItem = null, MouseButtonEventArgs? e = null)
        {
            if (originalSource == null)
                return false;

            var elementType = originalSource.GetType();
            var typeName = elementType.Name;

            // ListViewItemとクリック位置が指定されている場合、位置ベースの判定を最初に行う（最も確実）
            if (listViewItem != null && e != null)
            {
                // ListViewItem内のクリック位置を取得
                var clickPosition = e.GetPosition(listViewItem);
                
                // GridViewを使用している場合、列の幅の合計を計算
                var listView = ItemsControl.ItemsControlFromItemContainer(listViewItem) as ListView;
                if (listView != null && listView.View is GridView gridView)
                {
                    double totalColumnWidth = 0;
                    foreach (GridViewColumn column in gridView.Columns)
                    {
                        double width = column.ActualWidth;
                        // ActualWidthが無効な場合はWidthプロパティを使用
                        if (double.IsNaN(width) || width <= 0 || double.IsInfinity(width))
                        {
                            width = column.Width;
                            if (double.IsNaN(width) || double.IsInfinity(width))
                            {
                                // デフォルト幅を使用
                                width = 100;
                            }
                        }
                        totalColumnWidth += width;
                    }
                    
                    // GridViewRowPresenterのMargin（8,4）を考慮
                    totalColumnWidth += 8; // 左マージン
                    
                    
                    // クリック位置が列の幅の合計を超えている場合は空領域
                    // 少し余裕を持たせて判定（5ピクセル程度の誤差を許容）
                    if (clickPosition.X > totalColumnWidth + 5)
                    {
                        return false;
                    }
                }
            }

            // ListViewItem自体をクリックした場合は空領域として扱う
            if (originalSource is ListViewItem)
            {
                return false;
            }

            // GridViewRowPresenter自体をクリックした場合は空領域として扱う（列の右端の空き領域）
            if (typeName == "GridViewRowPresenter")
            {
                return false;
            }

            // 実際のコンテンツ要素の場合（直接クリック）
            if (originalSource is TextBlock ||
                originalSource is Image ||
                originalSource is FastExplorer.Controls.ShellIconImage ||
                originalSource is StackPanel ||
                originalSource is Grid ||
                originalSource is TextBox)
            {
                return true;
            }

            // Borderの場合は、子要素があるかどうかで判定
            if (originalSource is Border border)
            {
                // Borderに子要素があればコンテンツとして扱う
                if (VisualTreeHelper.GetChildrenCount(border) > 0)
                {
                    return true;
                }
                // 子要素がないBorderは空領域として扱う
                return false;
            }

            // その他の場合は、親要素を遡って確認
            if (originalSource is DependencyObject depObj)
            {
                var current = depObj;
                // ListViewItemに到達するまで親要素を遡る
                while (current != null)
                {
                    var currentTypeName = current.GetType().Name;
                    
                    // ListViewItemに到達した場合は空領域
                    if (current is ListViewItem)
                    {
                        return false;
                    }

                    // GridViewRowPresenterに到達した場合は空領域（列の右端の空き領域）
                    if (currentTypeName == "GridViewRowPresenter")
                    {
                        return false;
                    }

                    // 実際のコンテンツ要素が見つかった場合は列コンテンツ
                    if (current is TextBlock ||
                        current is Image ||
                        current is FastExplorer.Controls.ShellIconImage ||
                        current is StackPanel ||
                        current is Grid ||
                        current is TextBox)
                    {
                        return true;
                    }

                    // Borderの場合は、子要素があるかどうかで判定
                    if (current is Border borderParent)
                    {
                        if (VisualTreeHelper.GetChildrenCount(borderParent) > 0)
                        {
                            return true;
                        }
                    }

                    current = VisualTreeHelper.GetParent(current);
                }
            }

            // デフォルトは空領域として扱う
            return false;
        }

        /// <summary>
        /// 列ヘッダーの右クリックを一覧本文のコンテキストメニュー処理から除外します。
        /// </summary>
        private bool SuppressFileListHeaderContextMenu(MouseButtonEventArgs e, bool showColumnMenu = false)
        {
            for (var current = e.OriginalSource as DependencyObject; current != null; current = GetParentDependencyObject(current))
            {
                if (current is DataGridColumnHeader or DataGridColumnHeadersPresenter or GridViewColumnHeader)
                {
                    if (showColumnMenu && current is not GridViewColumnHeader)
                        DetailsColumnBehavior.ShowHeaderMenu(e.OriginalSource as DependencyObject);
                    _clickedOnEmptyColumnArea = false;
                    _previewMouseRightButtonDownHandled = false;
                    e.Handled = true;
                    return true;
                }
                if (current is DataGrid or ListView) break;
            }
            return false;
        }

        /// <summary>一覧本文の空領域クリックを記録し、右ボタン解放時のメニュー表示に引き継ぎます。</summary>
        private void ListViewOrDataGrid_PreviewMouseRightButtonDown(object sender, MouseButtonEventArgs e)
        {
            if (SuppressFileListHeaderContextMenu(e)) return;
            // ListViewItemまたはDataGridRow上でクリックされた場合は何もしない（子要素のハンドラーで処理される）
            if (e.OriginalSource is DependencyObject source)
            {
                var current = source;
                while (current != null)
                {
                    if (current is ListViewItem || current is DataGridRow)
                        return;
                    current = VisualTreeHelper.GetParent(current);
                }
            }

            // 余白（アイテムのない領域）をクリックした場合、ListView_MouseRightButtonUpでメニュー表示できるようにフラグを設定
            _clickedOnEmptyColumnArea = true;
            _previewMouseRightButtonDownHandled = true;
        }

        /// <summary>
        /// ListViewItemでマウス右ボタンが押されたときに呼び出されます（右クリックメニュー表示）
        /// Windowsのシェルコンテキストメニューを表示します（ファイルとフォルダーで自動的に異なるメニューが表示されます）
        /// </summary>
        /// <param name="sender">イベントの送信元</param>
        /// <param name="e">マウスボタンイベント引数</param>
        private void ListViewItem_PreviewMouseRightButtonDown(object sender, MouseButtonEventArgs e)
        {

            // 既にメニューを表示中の場合は、既存のメニューを閉じて新しいメニューを表示する
            if (_isShowingContextMenu)
            {
                // 既存のメニューを閉じる（FilesContextMenuWrapperが自動的に処理する）
                // 新しいメニューを表示するため、フラグはリセットしない（新しいメニュー表示時に設定される）
                // ただし、一時的にフラグをfalseにして、新しいメニューの表示を許可する
                _isShowingContextMenu = false;
            }
            
            // フラグをリセット（新しいクリックの開始）
            _previewMouseRightButtonDownHandled = false;
            _clickedOnEmptyColumnArea = false;

            var listViewItem = FindListViewItemFromSender(sender);

            // アイテムのない列（空領域）をクリックした場合は、ファイルのコンテキストメニューを表示せず、
            // ListView_MouseRightButtonUpで空領域のメニューを表示させる
            if (listViewItem != null && !IsClickOnColumnContent(e.OriginalSource, listViewItem, e))
            {
                // 空領域をクリックしたことを記録（ListViewItem_MouseRightButtonUpで処理をスキップするため）
                _clickedOnEmptyColumnArea = true;
                _previewMouseRightButtonDownHandled = true; // 処理済みとしてマーク（ただしメニューは表示しない）
                // イベントを処理済みにしない（ListView_MouseRightButtonUpで処理させる）
                return;
            }
            
            // 空領域でない場合はフラグをリセット
            _clickedOnEmptyColumnArea = false;

            if (listViewItem == null)
                return;

            TryHandleListViewItemRightClick(sender, e);
        }

        /// <summary>
        /// ListViewItemの右クリックを処理し、ファイルのコンテキストメニューを表示します。
        /// </summary>
        /// <returns>処理を行った場合はtrue（イベントを処理済みとする）、処理しなかった場合はfalse</returns>
        private bool TryHandleListViewItemRightClick(object sender, MouseButtonEventArgs e)
        {
            var listViewItem = FindListViewItemFromSender(sender);
            if (listViewItem == null) return false;

            if (listViewItem.DataContext is not FileSystemItem fileItem) return false;
            var filePath = fileItem.FullPath;
            if (string.IsNullOrEmpty(filePath)) return false;

            var listView = ItemsControl.ItemsControlFromItemContainer(listViewItem) as ListView;
            var targetTab = listView?.DataContext is ExplorerTab tab
                ? tab
                : (ViewModel.IsSplitPaneEnabled ? GetActiveTab() : ViewModel.SelectedTab);

            _isShowingContextMenu = true;
            _previewMouseRightButtonDownHandled = true;
            e.Handled = true;

            var window = Window.GetWindow(this);
            if (window == null)
            {
                _isShowingContextMenu = false;
                _previewMouseRightButtonDownHandled = false;
                _clickedOnEmptyColumnArea = false;
                return false;
            }

            var point = e.GetPosition(window);
            var screenPoint = window.PointToScreen(point);
            ShowFileContextMenu(filePath, window, screenPoint, listViewItem, targetTab);
            return true;
        }

        /// <summary>
        /// senderからListViewItemを取得します（子要素でイベントが発生した場合は親を遡って探す）
        /// </summary>
        private static ListViewItem? FindListViewItemFromSender(object sender)
        {
            ListViewItem? listViewItem = sender as ListViewItem;
            if (listViewItem == null && sender is DependencyObject depObj)
            {
                listViewItem = VisualTreeHelper.GetParent(depObj) as ListViewItem;
                if (listViewItem == null)
                {
                    DependencyObject? current = depObj;
                    while (current != null && listViewItem == null)
                    {
                        current = VisualTreeHelper.GetParent(current);
                        listViewItem = current as ListViewItem;
                    }
                }
            }
            return listViewItem;
        }

        /// <summary>
        /// senderからDataGridRowを取得します（子要素でイベントが発生した場合は親を遡って探す）
        /// </summary>
        private static DataGridRow? FindDataGridRowFromSender(object sender)
        {
            DataGridRow? dataGridRow = sender as DataGridRow;
            if (dataGridRow == null && sender is DependencyObject depObj)
            {
                dataGridRow = VisualTreeHelper.GetParent(depObj) as DataGridRow;
                if (dataGridRow == null)
                {
                    DependencyObject? current = depObj;
                    while (current != null && dataGridRow == null)
                    {
                        current = VisualTreeHelper.GetParent(current);
                        dataGridRow = current as DataGridRow;
                    }
                }
            }
            return dataGridRow;
        }

        /// <summary>
        /// DataGrid行の右クリックを処理し、適切なコンテキストメニューを表示します。
        /// </summary>
        /// <returns>処理を行った場合はtrue（イベントを処理済みとする）、処理しなかった場合はfalse</returns>
        private bool TryHandleDataGridRowRightClick(object sender, MouseButtonEventArgs e)
        {
            var dataGridRow = FindDataGridRowFromSender(sender);
            if (dataGridRow == null) return false;

            var dataGrid = ItemsControl.ItemsControlFromItemContainer(dataGridRow) as DataGrid;
            if (dataGrid != null && IsRightEmptyArea(dataGrid, e)) return false;

            if (dataGridRow.DataContext is not FileSystemItem fileItem) return false;
            var filePath = fileItem.FullPath;
            if (string.IsNullOrEmpty(filePath)) return false;

            var targetTab = dataGrid?.DataContext is ExplorerTab tab
                ? tab
                : (ViewModel.IsSplitPaneEnabled ? GetActiveTab() : ViewModel.SelectedTab);

            _isShowingContextMenu = true;
            e.Handled = true;

            try
            {
                if (!TryShowDataGridRowContextMenu(filePath, e, dataGridRow, dataGrid, targetTab))
                    _isShowingContextMenu = false;
            }
            catch (Exception)
            {
                _isShowingContextMenu = false;
                throw;
            }
            return true;
        }

        /// <summary>
        /// DataGridRowでマウス右ボタンが押されたときに呼び出されます（右クリックメニュー表示）
        /// Windowsのシェルコンテキストメニューを表示します（ファイルとフォルダーで自動的に異なるメニューが表示されます）
        /// </summary>
        /// <param name="sender">イベントの送信元</param>
        /// <param name="e">マウスボタンイベント引数</param>
        private void DataGridRow_PreviewMouseRightButtonDown(object sender, MouseButtonEventArgs e)
        {
            if (_isShowingContextMenu) _isShowingContextMenu = false;
            _previewMouseRightButtonDownHandled = false;
            _clickedOnEmptyColumnArea = false;

            if (TryHandleDataGridRowRightClick(sender, e))
                _previewMouseRightButtonDownHandled = true;
        }

        /// <summary>
        /// DataGridRowでマウス右ボタンが離されたときに呼び出されます（右クリックメニュー表示）
        /// </summary>
        /// <param name="sender">イベントの送信元</param>
        /// <param name="e">マウスボタンイベント引数</param>
        private void DataGridRow_MouseRightButtonUp(object sender, MouseButtonEventArgs e)
        {
            if (_isShowingContextMenu) return;
            if (_previewMouseRightButtonDownHandled)
            {
                e.Handled = true;
                return;
            }

            TryHandleDataGridRowRightClick(sender, e);
        }

        private void ListViewItem_MouseRightButtonUp(object sender, MouseButtonEventArgs e)
        {
            // ログ出力は不要

            // 空領域（アイテムのない列）をクリックした場合は処理しない（ListView_MouseRightButtonUpで処理する）
            // ただし、イベントを処理済みにしない（ListView_MouseRightButtonUpが呼ばれるようにする）
            if (_clickedOnEmptyColumnArea)
            {
                // ログ出力は不要
                // e.Handled = true; を設定しない（ListView_MouseRightButtonUpで処理するため）
                return;
            }
            
            // 既にメニューを表示中の場合は、既存のメニューを閉じて新しいメニューを表示する
            // （FilesContextMenuWrapperが既存のメニューを閉じる処理を持っているため）
            if (_isShowingContextMenu)
            {
                // ログ出力は不要
                // 新しいメニューを表示するため、フラグを一時的にfalseにして新しいメニューの表示を許可する
                _isShowingContextMenu = false;
            }
            
            // PreviewMouseRightButtonDownで既に処理済みの場合は処理しない（ただし、空領域をクリックした場合は除く）
            if (_previewMouseRightButtonDownHandled && !_clickedOnEmptyColumnArea)
            {
                // ログ出力は不要
                e.Handled = true; // OSのメニューを防ぐために、イベントを処理済みとしてマーク
                return;
            }

            if (_isShowingContextMenu)
            {
                e.Handled = true;
                return;
            }

            TryHandleListViewItemRightClick(sender, e);
        }

        /// <summary>
        /// ListViewでマウス右ボタンが離されたときに呼び出されます（空領域の右クリックメニュー表示）
        /// </summary>
        /// <param name="sender">イベントの送信元</param>
        /// <param name="e">マウスボタンイベント引数</param>
        /// <summary>
        /// DataGrid行の右クリックに応じて適切なコンテキストメニューを表示します。
        /// 2列目以降の場合は余白と同じフォルダーメニュー、1列目の場合はファイルメニューを表示します。
        /// </summary>
        /// <param name="filePath">ファイルパス（ファイルメニュー表示時に使用）</param>
        /// <param name="e">マウスイベント引数</param>
        /// <param name="dataGridRow">DataGridRow</param>
        /// <param name="dataGrid">DataGrid（nullの場合はファイルメニューのみ）</param>
        /// <param name="targetTab">対象タブ（nullの場合はファイルメニューのみ）</param>
        /// <returns>メニューを表示した場合はtrue、表示しなかった場合はfalse</returns>
        private bool TryShowDataGridRowContextMenu(
            string filePath,
            MouseButtonEventArgs e,
            DataGridRow dataGridRow,
            DataGrid? dataGrid,
            ExplorerTab? targetTab)
        {
            var window = Window.GetWindow(this);
            if (window == null)
                return false;

            var point = e.GetPosition(window);
            var screenPoint = window.PointToScreen(point);

            if (dataGrid != null && targetTab != null)
            {
                var columnDisplayIndex = GetClickedDataGridColumnDisplayIndex(e, dataGrid);
                if (columnDisplayIndex >= 1)
                {
                    var folderPath = targetTab.ViewModel?.CurrentPath;
                    if (string.IsNullOrEmpty(folderPath))
                        folderPath = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
                    if (!string.IsNullOrEmpty(folderPath))
                    {
                        if (targetTab.ViewModel != null)
                            targetTab.ViewModel.SelectedItem = null;
                        ShowFolderContextMenu(folderPath, window, screenPoint, targetTab, null, dataGrid);
                        return true;
                    }
                }
            }

            ShowFileContextMenu(filePath, window, screenPoint, dataGridRow, targetTab);
            return true;
        }

        /// <summary>
        /// DataGridで右クリックされたセルの表示列インデックスを取得します。
        /// 2列目以降の場合はDisplayIndex>=1を返します。
        /// </summary>
        /// <param name="e">マウスイベント引数</param>
        /// <param name="dataGrid">DataGrid</param>
        /// <returns>セルのDisplayIndex。取得できない場合は0（1列目扱い）</returns>
        private static int GetClickedDataGridColumnDisplayIndex(MouseButtonEventArgs e, DataGrid dataGrid)
        {
            if (e.OriginalSource is not DependencyObject source)
                return 0;

            var cell = VirtualTreeUtil.FindAncestor<DataGridCell>(source);
            if (cell?.Column == null)
                return 0;

            return cell.Column.DisplayIndex;
        }

        /// <summary>
        /// DataGridの右端の余白をクリックしたかどうかを判定します
        /// </summary>
        /// <param name="dataGrid">DataGrid</param>
        /// <param name="e">マウスイベント引数</param>
        /// <returns>右端の余白をクリックした場合はtrue、それ以外はfalse</returns>
        private bool IsRightEmptyArea(DataGrid dataGrid, MouseEventArgs e)
        {
            var pos = e.GetPosition(dataGrid);

            double columnsWidth = dataGrid.Columns
                .Where(c => c.Visibility == Visibility.Visible)
                .Sum(c => c.ActualWidth);

            return pos.X > columnsWidth;
        }

        private void ListView_MouseRightButtonUp(object sender, MouseButtonEventArgs e)
        {
            if (SuppressFileListHeaderContextMenu(e, showColumnMenu: true)) return;
            // 既にメニューを表示中の場合は、既存のメニューを閉じて新しいメニューを表示する
            // （FilesContextMenuWrapperが既存のメニューを閉じる処理を持っているため）
            if (_isShowingContextMenu && !_clickedOnEmptyColumnArea)
            {
                // ログ出力は不要
                // 新しいメニューを表示するため、フラグを一時的にfalseにして新しいメニューの表示を許可する
                _isShowingContextMenu = false;
            }
            
            // PreviewMouseRightButtonDownで既に処理済み（列コンテンツをクリック）の場合は処理をスキップ
            if (_previewMouseRightButtonDownHandled && !_clickedOnEmptyColumnArea)
            {
                return;
            }

            var listView = sender as ListView;
            var dataGrid = sender as DataGrid;
            
            // DataGridの右端の余白をクリックした場合は、フォルダーのコンテキストメニューを表示
            if (dataGrid != null && IsRightEmptyArea(dataGrid, e))
            {
                e.Handled = true;

                var rightEmptyAreaTab = GetTabForDataGrid(dataGrid);
                if (rightEmptyAreaTab == null)
                {
                    return;
                }

                TryShowEmptyAreaFolderContextMenu(rightEmptyAreaTab, e, null, dataGrid);
                return;
            }

            // ListViewItemまたはDataGridRow上でクリックされた場合は処理しない
            // ただし、空領域（アイテムのない列）をクリックした場合は処理を続行する
            bool isOnItem = false;
            if (e.OriginalSource is DependencyObject source)
            {
                DependencyObject? current = source;
                while (current != null)
                {
                    if (current is ListViewItem || current is DataGridRow)
                    {
                        isOnItem = true;
                        break;
                    }
                    current = VisualTreeHelper.GetParent(current);
                }
            }
            
            // アイテム上でクリックした場合、空領域（アイテムのない列）をクリックした場合は処理を続行
            // PreviewMouseRightButtonDownで処理済み（列コンテンツをクリック）の場合は処理をスキップ
            if (isOnItem)
            {
                // 列コンテンツをクリックした場合は処理をスキップ（既にPreviewMouseRightButtonDownで処理済み）
                if (!_clickedOnEmptyColumnArea && _previewMouseRightButtonDownHandled)
                {
                    return;
                }
            }

            // イベントを処理済みとしてマーク
            e.Handled = true;

            var targetTab = listView != null ? GetTabForListView(listView) : (dataGrid != null ? GetTabForDataGrid(dataGrid) : null);
            if (targetTab == null)
            {
                return;
            }

            TryShowEmptyAreaFolderContextMenu(targetTab, e, listView, dataGrid);
        }

        /// <summary>
        /// ListViewでマウスホイールが回転されたときに呼び出されます（Ctrl+ホイールでフォントサイズと行の高さを変更）
        /// </summary>
        /// <param name="sender">イベントの送信元</param>
        /// <param name="e">マウスホイールイベント引数</param>
        private void ListView_PreviewMouseWheel(object sender, MouseWheelEventArgs e)
        {
            // Ctrlキーが押されていない場合は処理しない
            if (Keyboard.Modifiers != ModifierKeys.Control)
                return;

            // イベントを処理済みとしてマーク（ListView/DataGrid自体の拡大縮小を防ぐ）
            e.Handled = true;

            var listView = sender as ListView;
            var dataGrid = sender as DataGrid;
            var targetTab = listView != null ? GetTabForListView(listView) : (dataGrid != null ? GetTabForDataGrid(dataGrid) : null);
            if (targetTab?.ViewModel == null)
                return;

            targetTab.ViewModel.ZoomFileList(Math.Sign(e.Delta));
        }

        #endregion

        #region ソート・列操作

        /// <summary>
        /// GridViewColumnHeaderがクリックされたときに呼び出されます（ソート処理）
        /// </summary>
        /// <param name="sender">イベントの送信元</param>
        /// <param name="e">ルーティングイベント引数</param>
        private void GridViewColumnHeader_Click(object sender, RoutedEventArgs e)
        {
            if (sender is not System.Windows.Controls.GridViewColumnHeader header)
                return;

            // クリックされたListViewを取得
            var listView = VirtualTreeUtil.FindAncestor<ListView>(header);
            if (listView == null)
                return;

            var targetTab = GetTabForListView(listView);
            if (targetTab?.ViewModel == null)
                return;

            // ヘッダーテキストから列名を取得
            var columnName = GetColumnNameFromHeader(header);
            if (!string.IsNullOrEmpty(columnName))
            {
                targetTab.ViewModel.SortByColumn(columnName);
            }
        }

        /// <summary>
        /// DataGridの列ヘッダーソートをViewModel側のソートに委譲します。
        /// </summary>
        private void FileDataGrid_Sorting(object sender, DataGridSortingEventArgs e)
        {
            if (sender is not DataGrid dataGrid)
                return;

            var targetTab = GetTabForDataGrid(dataGrid);
            if (targetTab?.ViewModel == null)
                return;

            var columnName = GetColumnNameFromSortMemberPath(e.Column?.SortMemberPath);
            if (string.IsNullOrEmpty(columnName))
            {
                // 未対応列はDataGrid標準ソートを抑止して、独自順序の一貫性を保つ
                e.Handled = true;
                return;
            }

            targetTab.ViewModel.SortByColumn(columnName);
            e.Handled = true;
        }

        /// <summary>
        /// グループ化を設定します。
        /// 意図：コンテキストメニューやコマンドから「名前・種類・更新日等でグループ化」を選んだときに、現在表示中のタブの ViewModel に
        /// グループ化種別を渡す。必要性：View は「どのタブがアクティブか」だけ知っており、実際のグループ化は ViewModel が担当するため、この窓口で転送する。
        /// </summary>
        /// <param name="groupBy">グループ化の種類（"None", "Name", "Type", "DateModified"）</param>
        public void SetGroupBy(string groupBy)
        {
            // ログ出力は不要
            
            // 現在のタブを取得
            ExplorerTab? targetTab = null;

            if (ViewModel.IsSplitPaneEnabled)
            {
                // 分割ペインモードの場合、アクティブなペインのタブを使用
                targetTab = ViewModel.ActivePane == 0 ? ViewModel.SelectedLeftPaneTab : ViewModel.SelectedRightPaneTab;
            }
            else
            {
                // 通常モード
                targetTab = ViewModel.SelectedTab;
            }

            if (targetTab?.ViewModel != null)
            {
                // ログ出力は不要
                targetTab.ViewModel.SetGroupBy(groupBy);
            }
            else
            {
                // ログ出力は不要
            }
        }

        /// <summary>
        /// GridViewColumnHeaderがダブルクリックされたときに呼び出されます
        /// リサイズハンドル上でのダブルクリックの場合は列幅を自動調整
        /// </summary>
        /// <param name="sender">イベントの送信元</param>
        /// <param name="e">マウスボタンイベント引数</param>
        private void GridViewColumnHeader_MouseDoubleClick(object sender, MouseButtonEventArgs e)
        {
            if (sender is not GridViewColumnHeader header)
            {
                e.Handled = true;
                return;
            }

            var targetColumn = GetResizeHandleColumn(header, e.GetPosition(header));
            if (targetColumn != null)
            {
                AutoSizeColumn(header, targetColumn);
                e.Handled = true;
                return;
            }

            // リサイズハンドル以外でのダブルクリックは無効化
            e.Handled = true;
        }

        /// <summary>
        /// GridViewColumnHeaderがダブルクリックされる前に呼び出されます（Previewイベント）
        /// リサイズハンドル上でのダブルクリックの場合は列幅を自動調整し、親要素への伝播を防ぐ
        /// </summary>
        /// <param name="sender">イベントの送信元</param>
        /// <param name="e">マウスボタンイベント引数</param>
        private void GridViewColumnHeader_PreviewMouseDoubleClick(object sender, MouseButtonEventArgs e)
        {
            if (sender is not GridViewColumnHeader header)
                return;

            var targetColumn = GetResizeHandleColumn(header, e.GetPosition(header));
            if (targetColumn != null)
            {
                // Previewイベントでは非同期で処理（UIスレッドのブロックを防ぐ）
                var columnToResize = targetColumn;
                Dispatcher.BeginInvoke(new System.Action(() =>
                {
                    AutoSizeColumn(header, columnToResize);
                }), DispatcherPriority.Loaded);
                e.Handled = true;
            }
            // リサイズハンドルでない場合は、通常のイベントを発火させる（Handledしない）
        }

        /// <summary>
        /// クリック位置からリサイズハンドルに対応する列を取得します（最適化：共通メソッド）
        /// </summary>
        /// <param name="header">GridViewColumnHeader</param>
        /// <param name="clickPosition">クリック位置</param>
        /// <returns>リサイズハンドルに対応する列、見つからない場合はnull</returns>
        private GridViewColumn? GetResizeHandleColumn(
            GridViewColumnHeader header,
            Point clickPosition)
        {
            if (header == null)
                return null;

            var headerWidth = header.ActualWidth;
            // リサイズハンドルの検出範囲（ピクセル単位）
            // GridViewColumnHeaderの列境界線付近でクリックされた場合にリサイズハンドルとして認識する範囲
            // 通常のリサイズハンドルは約5ピクセルだが、クリックしやすくするため8ピクセルに設定
            const double resizeHandleWidth = 8.0;

            // 右端のリサイズハンドル（この列の右端）
            if (clickPosition.X >= headerWidth - resizeHandleWidth && clickPosition.X <= headerWidth)
            {
                return header.Column;
            }

            // 左端のリサイズハンドル（前の列の右端、つまりこの列の左端）
            if (clickPosition.X >= 0 && clickPosition.X <= resizeHandleWidth)
            {
                // ListViewを取得
                var listView = VirtualTreeUtil.FindAncestor<ListView>(header);
                if (listView?.View is GridView gridView)
                {
                    var currentColumn = header.Column;
                    if (currentColumn != null)
                    {
                        var columns = gridView.Columns;
                        var currentIndex = columns.IndexOf(currentColumn);
                        if (currentIndex > 0)
                        {
                            return columns[currentIndex - 1];
                        }
                    }
                }
            }

            return null;
        }

        /// <summary>
        /// 列幅を自動調整します（ヘッダーと内容の両方を考慮）
        /// </summary>
        /// <param name="header">GridViewColumnHeader</param>
        /// <param name="column">GridViewColumn</param>
        private void AutoSizeColumn(GridViewColumnHeader header, GridViewColumn column)
        {
            if (header == null || column == null)
                return;

            // ListViewを取得
            var listView = VirtualTreeUtil.FindAncestor<ListView>(header);
            if (listView == null)
                return;

            var targetTab = GetTabForListView(listView);
            if (targetTab?.ViewModel?.Items == null)
                return;

            // ヘッダーテキストの幅を計算
            double maxWidth = 0.0;

            // ヘッダーの幅を測定
            if (header.Content is string headerText)
            {
                var textBlock = new TextBlock
                {
                    Text = headerText,
                    FontFamily = header.FontFamily,
                    FontSize = header.FontSize,
                    FontWeight = header.FontWeight,
                    FontStyle = header.FontStyle,
                    FontStretch = header.FontStretch
                };
                textBlock.Measure(new Size(double.PositiveInfinity, double.PositiveInfinity));
                maxWidth = Math.Max(maxWidth, textBlock.DesiredSize.Width);
            }
            else if (header.Content is FrameworkElement headerElement)
            {
                headerElement.Measure(new Size(double.PositiveInfinity, double.PositiveInfinity));
                maxWidth = Math.Max(maxWidth, headerElement.DesiredSize.Width);
            }

            // 列の内容の幅を測定
            var items = targetTab.ViewModel.Items;
            var itemsCount = items.Count;
            if (itemsCount == 0)
            {
                // アイテムがない場合はヘッダーの幅のみを使用
                column.Width = Math.Max(50.0, maxWidth + 20.0);
                return;
            }

            var cellTemplate = column.CellTemplate;
            var columnHeader = column.Header as string;
            var isNameColumn = columnHeader == LocalizationHelper.GetString("Name", "名前");

            // ListViewのフォントプロパティをキャッシュ（パフォーマンス向上）
            var fontFamily = listView.FontFamily;
            var fontSize = listView.FontSize;
            var fontWeight = listView.FontWeight;
            var fontStyle = listView.FontStyle;
            var fontStretch = listView.FontStretch;

            // 名前列の定数
            const double iconWidth = 20.0;
            const double iconMargin = 12.0;

            if (cellTemplate != null)
            {
                // セルテンプレートを使用して内容の幅を測定
                foreach (var item in items)
                {
                    if (item is FileSystemItem fileItem)
                    {
                        double itemWidth;

                        if (isNameColumn)
                        {
                            // 名前列の場合は、SymbolIcon + マージン + テキストの幅を計算
                            var textBlock = new TextBlock
                            {
                                Text = fileItem.Name,
                                FontFamily = fontFamily,
                                FontSize = fontSize,
                                FontWeight = fontWeight,
                                FontStyle = fontStyle,
                                FontStretch = fontStretch
                            };
                            textBlock.Measure(new Size(double.PositiveInfinity, double.PositiveInfinity));
                            itemWidth = iconWidth + iconMargin + textBlock.DesiredSize.Width;
                        }
                        else
                        {
                            // その他の列はContentPresenterで測定
                            var contentPresenter = new ContentPresenter
                            {
                                Content = fileItem,
                                ContentTemplate = cellTemplate
                            };
                            contentPresenter.Measure(new Size(double.PositiveInfinity, double.PositiveInfinity));
                            itemWidth = contentPresenter.DesiredSize.Width;
                        }

                        maxWidth = Math.Max(maxWidth, itemWidth);
                    }
                }
            }
            else
            {
                // セルテンプレートがない場合は、データを直接測定
                foreach (var item in items)
                {
                    if (item is FileSystemItem fileItem)
                    {
                        string text = GetTextForColumn(fileItem, column);
                        if (!string.IsNullOrEmpty(text))
                        {
                            var textBlock = new TextBlock
                            {
                                Text = text,
                                FontFamily = fontFamily,
                                FontSize = fontSize,
                                FontWeight = fontWeight,
                                FontStyle = fontStyle,
                                FontStretch = fontStretch
                            };
                            textBlock.Measure(new Size(double.PositiveInfinity, double.PositiveInfinity));
                            maxWidth = Math.Max(maxWidth, textBlock.DesiredSize.Width);
                        }
                    }
                }
            }

            // パディングとマージンを考慮（余裕を持たせる）
            const double padding = 20.0; // 左右のパディング
            maxWidth += padding;

            // 最小幅と最大幅を設定
            const double minWidth = 50.0;
            const double maxColumnWidth = 500.0;
            maxWidth = Math.Max(minWidth, Math.Min(maxWidth, maxColumnWidth));

            // 列幅を設定
            column.Width = maxWidth;
        }

        /// <summary>
        /// 列に応じたテキストを取得します
        /// </summary>
        /// <param name="item">FileSystemItem</param>
        /// <param name="column">GridViewColumn</param>
        /// <returns>列に表示するテキスト</returns>
        private static string GetTextForColumn(FileSystemItem item, GridViewColumn column)
        {
            // 列のヘッダーから判定（簡易実装）
            // より正確には、CellTemplateの内容を解析する必要がある
            if (column.Header is string headerText)
            {
                // 多言語化されたヘッダーテキストと比較
                var nameHeader = LocalizationHelper.GetString("Name", "名前");
                var sizeHeader = LocalizationHelper.GetString("Size", "サイズ");
                var typeHeader = LocalizationHelper.GetString("Type", "種類");
                var lastModifiedHeader = LocalizationHelper.GetString("LastModified", "更新日時");
                
                return headerText switch
                {
                    _ when headerText == nameHeader => item.Name,
                    _ when headerText == sizeHeader => item.FormattedSize,
                    _ when headerText == typeHeader => item.Extension,
                    _ when headerText == lastModifiedHeader => item.FormattedDate,
                    _ => item.Name
                };
            }
            return item.Name;
        }

        /// <summary>
        /// ヘッダーから列名を取得します（最適化：定数を使用）
        /// </summary>
        /// <param name="header">GridViewColumnHeader</param>
        /// <returns>列名（"Name", "Size", "Extension", "LastModified"）</returns>
        private static string GetColumnNameFromHeader(GridViewColumnHeader header)
        {
            if (header?.Content is not string headerText)
                return string.Empty;

            // 多言語化されたヘッダーテキストと比較
            var nameHeader = LocalizationHelper.GetString("Name", "名前");
            var sizeHeader = LocalizationHelper.GetString("Size", "サイズ");
            var typeHeader = LocalizationHelper.GetString("Type", "種類");
            var lastModifiedHeader = LocalizationHelper.GetString("LastModified", "更新日時");

            return headerText switch
            {
                _ when headerText == nameHeader => "Name",
                _ when headerText == sizeHeader => "Size",
                _ when headerText == typeHeader => "Extension",
                _ when headerText == lastModifiedHeader => "LastModified",
                _ => string.Empty
            };
        }

        /// <summary>
        /// DataGridのSortMemberPathをViewModelのソート列名に変換します。
        /// </summary>
        private static string GetColumnNameFromSortMemberPath(string? sortMemberPath)
        {
            if (string.IsNullOrWhiteSpace(sortMemberPath))
                return string.Empty;

            return sortMemberPath switch
            {
                "Name" => "Name",
                "Size" => "Size",
                "Extension" => "Extension",
                "LastModified" => "LastModified",
                "DeletedDate" => "DeletedDate",
                _ => string.Empty
            };
        }

        #endregion

        #region パスコピー機能

        /// <summary>
        /// パスコピーボタンがクリックされたときに呼び出されます（現在のタブのパスをクリップボードにコピー）
        /// </summary>
        /// <param name="sender">イベントの送信元</param>
        /// <param name="e">ルーティングイベント引数</param>
        /// <summary>
        /// ホームボタンがクリックされたときのイベントハンドラー
        /// </summary>
        private void HomeButton_Click(object sender, RoutedEventArgs e)
        {
            // ボタンのDataContextから直接タブを取得（最適化：親要素を辿る前にボタン自体のDataContextを確認）
            ExplorerTab? tab = null;

            if (sender is FrameworkElement buttonElement)
            {
                // まずボタン自体のDataContextを確認
                tab = buttonElement.DataContext as ExplorerTab;

                // DataContextが見つからない場合、親要素を辿ってExplorerTabのDataContextを取得（最大5階層まで）
                if (tab == null)
                {
                    var current = VisualTreeHelper.GetParent(buttonElement);
                    int depth = 0;
                    const int maxDepth = 5; // 最大深度を制限してパフォーマンス向上
                    while (current != null && depth < maxDepth)
                    {
                        if (current is FrameworkElement element && element.DataContext is ExplorerTab explorerTab)
                        {
                            tab = explorerTab;
                            break;
                        }
                        current = VisualTreeHelper.GetParent(current);
                        depth++;
                    }
                }
            }

            // ViewModelを一度だけ取得してキャッシュ（パフォーマンス向上）
            var viewModel = ViewModel;
            if (viewModel == null)
                return;

            // 分割ペインモードの場合、クリックされたボタンが属するペインをアクティブにする
            // プロパティアクセスを一度だけ取得してキャッシュ（パフォーマンス向上）
            var isSplitPaneEnabled = viewModel.IsSplitPaneEnabled;
            if (isSplitPaneEnabled && tab != null)
            {
                // タブが左ペインか右ペインかを判定（IndexOfで存在確認とインデックス取得を同時に行う）
                var leftPaneTabs = viewModel.LeftPaneTabs;
                var leftIndex = leftPaneTabs.IndexOf(tab);
                if (leftIndex >= 0)
                {
                    // 左ペインのタブの場合、左ペインをアクティブにする
                    viewModel.ActivePane = 0; // ActivePaneLeft
                }
                else
                {
                    // 右ペインのタブかチェック
                    var rightPaneTabs = viewModel.RightPaneTabs;
                    var rightIndex = rightPaneTabs.IndexOf(tab);
                    if (rightIndex >= 0)
                    {
                        // 右ペインのタブの場合、右ペインをアクティブにする
                        viewModel.ActivePane = 2; // ActivePaneRight
                    }
                }
            }

            // タブが見つかった場合は、そのタブに直接ホームに移動
            if (tab?.ViewModel != null)
            {
                tab.ViewModel.NavigateToPathCommand.Execute(string.Empty);
            }
            else
            {
                // タブが見つからない場合は、NavigateToHomeInActivePaneCommandを使用（フォールバック）
                var command = viewModel.NavigateToHomeInActivePaneCommand;
                if (command?.CanExecute(null) == true)
                {
                    command.Execute(null);
                }
            }
        }

        /// <summary>
        /// 表示モードボタンのクリックイベントハンドラー
        /// </summary>
        private void ViewModeButton_Click(object sender, RoutedEventArgs e)
        {
            // 左クリックでメニューを表示
            if (sender is FrameworkElement buttonElement)
            {
                var contextMenu = buttonElement.ContextMenu;
                if (contextMenu != null)
                {
                    // 現在のタブのViewModelを取得して設定
                    SetContextMenuDataContext(contextMenu, buttonElement);
                    contextMenu.PlacementTarget = buttonElement;
                    contextMenu.Placement = PlacementMode.Bottom;
                    contextMenu.IsOpen = true;
                }
            }
        }

        /// <summary>
        /// 表示モードボタンの右クリックイベントハンドラー
        /// </summary>
        private void ViewModeButton_MouseRightButtonDown(object sender, MouseButtonEventArgs e)
        {
            // 右クリックでメニューを表示
            e.Handled = true;
            if (sender is FrameworkElement buttonElement)
            {
                var contextMenu = buttonElement.ContextMenu;
                if (contextMenu != null)
                {
                    // 現在のタブのViewModelを取得して設定
                    SetContextMenuDataContext(contextMenu, buttonElement);
                    contextMenu.PlacementTarget = buttonElement;
                    contextMenu.Placement = PlacementMode.MousePoint;
                    contextMenu.IsOpen = true;
                }
            }
        }

        /// <summary>
        /// コンテキストメニューのDataContextを現在のタブのViewModelに設定します
        /// </summary>
        private void SetContextMenuDataContext(ContextMenu contextMenu, FrameworkElement buttonElement)
        {
            // まずはボタン自身のDataContextを優先（ExplorerTabContentTemplate内のツールバー等）
            // これが取れれば、分割ペインでも「クリックした側のタブ」を確実に対象にできる
            if (buttonElement.DataContext is ExplorerTab directTab && directTab.ViewModel != null)
            {
                contextMenu.DataContext = directTab;
                return;
            }

            // ボタン名から、どのペイン/タブに属しているかを判定
            var buttonName = (buttonElement as FrameworkElement)?.Name;
            bool isNormalMode = buttonName == "ViewModeButtonNormal";

            // ViewModelから現在のタブを取得
            var viewModel = ViewModel;
            ExplorerTab? tab = null;
            
            if (viewModel.IsSplitPaneEnabled && !isNormalMode)
            {
                // 分割ペインモードの場合、ボタンがどのペインに属しているかを判定
                // ボタンの親要素を辿ってTabControlを見つけ、そのTabControlがどのGridのColumnに配置されているかで判定
                var tabControl = VirtualTreeUtil.FindAncestor<TabControl>(buttonElement);
                if (tabControl != null)
                {
                    int column = Grid.GetColumn(tabControl);
                    if (column == 0)
                    {
                        // 左ペイン
                        tab = viewModel.SelectedLeftPaneTab;
                    }
                    else if (column == 2)
                    {
                        // 右ペイン
                        tab = viewModel.SelectedRightPaneTab;
                    }
                }
                
                // TabControlが見つからない場合は、GetPaneForElementを使用
                if (tab == null)
                {
                    int pane = GetPaneForElement(buttonElement);
                    if (pane == 0)
                    {
                        tab = viewModel.SelectedLeftPaneTab;
                    }
                    else if (pane == 2)
                    {
                        tab = viewModel.SelectedRightPaneTab;
                    }
                }

                // それでも判定できない場合（ツールバー上のボタン等）は、現在のアクティブペインを優先してフォールバック
                if (tab == null)
                {
                    var activePane = viewModel.ActivePane;
                    tab = activePane == 2 ? viewModel.SelectedRightPaneTab
                        : activePane == 0 ? viewModel.SelectedLeftPaneTab
                        : viewModel.SelectedLeftPaneTab ?? viewModel.SelectedRightPaneTab;
                }
            }
            else
            {
                // 通常モードの場合
                tab = viewModel.SelectedTab;
            }

            if (tab != null && tab.ViewModel != null)
            {
                // ListViewのDataContextと同じ構造で設定
                // ListViewのDataContextは { ViewModel = tab.ViewModel } の形式
                contextMenu.DataContext = tab;
            }
        }


        /// <summary>
        /// 表示モードコンテキストメニューが開かれたときのイベントハンドラー
        /// </summary>
        private void ViewModeContextMenu_Opened(object sender, RoutedEventArgs e)
        {
            UpdateViewModeContextMenuCheckState(sender as ContextMenu);
        }

        /// <summary>
        /// 表示モードコンテキストメニューのチェック状態を更新します。
        /// 意図：ViewMode 変更後にメニューを開いたとき、現在の表示モード（Details/一覧等）に対応するメニュー項目にだけチェックが付くようにする。
        /// 必要性：コンテキストメニューは静的に定義されているため、開くたびに現在の ViewMode を取得して各 MenuItem の IsChecked を更新する必要がある。
        /// </summary>
        private void UpdateViewModeContextMenuCheckState(ContextMenu? contextMenu = null)
        {
            // 開いているコンテキストメニューを取得
            var menusToUpdate = new List<ContextMenu>();
            
            if (contextMenu != null)
            {
                menusToUpdate.Add(contextMenu);
            }
            else
            {
                // すべてのViewModeコンテキストメニューを探す
                var viewModeButtons = new List<Button>();
                FindVisualChildren<Button>(this, viewModeButtons, b => b.Name == "ViewModeButton" || b.Name == "ViewModeButtonNormal");
                
                foreach (var button in viewModeButtons)
                {
                    if (button.ContextMenu is ContextMenu menu)
                    {
                        menusToUpdate.Add(menu);
                    }
                }
            }

            // 現在のタブを取得
            ExplorerTab? tab = null;
            var viewModel = ViewModel;
            if (viewModel.IsSplitPaneEnabled)
            {
                var activePane = viewModel.ActivePane;
                tab = activePane == 0 ? viewModel.SelectedLeftPaneTab
                    : activePane == 2 ? viewModel.SelectedRightPaneTab
                    : viewModel.SelectedLeftPaneTab ?? viewModel.SelectedRightPaneTab;
            }
            else
            {
                tab = viewModel.SelectedTab;
            }

            var currentViewMode = tab?.ViewModel?.ViewMode ?? Models.ViewMode.Details;

            // 各メニューのチェック状態を更新
            foreach (var menu in menusToUpdate)
            {
                foreach (var item in menu.Items)
                {
                    if (item is MenuItem menuItem && menuItem.CommandParameter is Models.ViewMode viewMode)
                    {
                        menuItem.IsChecked = viewMode == currentViewMode;
                    }
                }
            }
        }

        /// <summary>
        /// ビジュアルツリーから指定された条件に一致する子要素を検索します
        /// </summary>
        private void FindVisualChildren<T>(DependencyObject parent, List<T> results, Func<T, bool>? predicate = null) where T : DependencyObject
        {
            int count = VisualTreeHelper.GetChildrenCount(parent);
            for (int i = 0; i < count; i++)
            {
                var child = VisualTreeHelper.GetChild(parent, i);
                if (child is T t && (predicate == null || predicate(t)))
                {
                    results.Add(t);
                }
                FindVisualChildren(child, results, predicate);
            }
        }

        private void CopyPathButton_Click(object sender, RoutedEventArgs e)
        {
            // ボタンのDataContextから直接タブを取得（最適化：親要素を辿る前にボタン自体のDataContextを確認）
            ExplorerTab? tab = null;

            if (sender is FrameworkElement buttonElement)
            {
                // まずボタン自体のDataContextを確認
                tab = buttonElement.DataContext as ExplorerTab;

                // DataContextが見つからない場合、親要素を辿ってExplorerTabのDataContextを取得（最大5階層まで）
                if (tab == null)
                {
                    var current = VisualTreeHelper.GetParent(buttonElement);
                    int depth = 0;
                    const int maxDepth = 5; // 最大深度を制限してパフォーマンス向上
                    while (current != null && depth < maxDepth)
                    {
                        if (current is FrameworkElement element && element.DataContext is ExplorerTab explorerTab)
                        {
                            tab = explorerTab;
                            break;
                        }
                        current = VisualTreeHelper.GetParent(current);
                        depth++;
                    }
                }
            }

            // DataContextから取得できない場合は、選択されているタブを使用（フォールバック）
            if (tab == null)
            {
                var viewModel = ViewModel;
                if (viewModel.IsSplitPaneEnabled)
                {
                    var activePane = viewModel.ActivePane;
                    tab = activePane == 0 ? viewModel.SelectedLeftPaneTab
                        : activePane == 2 ? viewModel.SelectedRightPaneTab
                        : viewModel.SelectedLeftPaneTab ?? viewModel.SelectedRightPaneTab;
                }
                else
                {
                    tab = viewModel.SelectedTab;
                }
            }

            // パスを取得してクリップボードにコピー（最適化：null合体演算子を使用）
            var path = tab?.ViewModel?.CurrentPath;
            if (string.IsNullOrEmpty(path))
            {
                path = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
            }

            if (!string.IsNullOrEmpty(path))
            {
                try
                {
                    Clipboard.SetText(path);
                }
                catch
                {
                    // クリップボードへのコピーに失敗した場合は何もしない
                }
            }
        }

        #endregion

        #region タブ操作

        /// <summary>
        /// タブのButtonがクリックされたときに呼び出されます（タブのパスをクリップボードにコピー）
        /// </summary>
        /// <param name="sender">イベントの送信元</param>
        /// <param name="e">ルーティングイベント引数</param>
        private void TabArea_ButtonClick(object sender, RoutedEventArgs e)
        {
            // 閉じるボタン上でクリックされた場合は処理しない
            // 最適化：Tag?.ToString()の代わりに直接比較（メモリ割り当てを削減）
            if (sender is Button button)
            {
                var tag = button.Tag;
                // 文字列の場合は直接比較、それ以外の場合はToString()を呼び出し
                if (tag is string tagString && tagString == "CloseButton")
                {
                    return;
                }
            }

            // タブのDataContextを取得（パターンマッチングを使用）
            ExplorerTab? tab = null;
            if (sender is FrameworkElement element)
            {
                // DataContextを直接取得（DataTemplate内のButtonはDataContextを継承している）
                tab = element.DataContext as ExplorerTab;

                // DataContextが取得できない場合は、親要素を探す
                if (tab == null)
                {
                    var parent = VisualTreeHelper.GetParent(element) as FrameworkElement;
                    tab = parent?.DataContext as ExplorerTab;
                }
            }

            if (tab != null)
            {
                // タブのパスを取得（プロパティアクセスをキャッシュ）
                var path = tab.ViewModel?.CurrentPath;
                if (string.IsNullOrEmpty(path))
                {
                    // パスが空の場合はホームディレクトリを使用
                    path = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
                }

                if (!string.IsNullOrEmpty(path))
                {
                    try
                    {
                        System.Windows.Clipboard.SetText(path);
                    }
                    catch
                    {
                        // クリップボードへのコピーに失敗した場合は何もしない
                    }
                }
            }
        }

        /// <summary>
        /// タブエリアでマウス右ボタンが離されたときに呼び出されます（タブの右クリックメニュー表示）
        /// </summary>
        /// <param name="sender">イベントの送信元</param>
        /// <param name="e">マウスボタンイベント引数</param>
        private void TabArea_MouseRightButtonUp(object sender, MouseButtonEventArgs e)
        {
            // 閉じるボタン上でクリックされた場合は処理しない
            if (e.OriginalSource is DependencyObject source)
            {
                DependencyObject? current = source;
                while (current != null)
                {
                    if (current is Button button && button.Tag?.ToString() == "CloseButton")
                    {
                        // 閉じるボタン上でクリックされた場合は処理しない
                        return;
                    }
                    current = VisualTreeHelper.GetParent(current);
                }
            }

            // タブのDataContextを取得
            ExplorerTab? tab = null;
            if (sender is FrameworkElement element)
            {
                // DataContextを直接取得（DataTemplate内のButtonはDataContextを継承している）
                tab = element.DataContext as ExplorerTab;

                // DataContextが取得できない場合は、親要素を探す
                if (tab == null)
                {
                    var parent = VisualTreeHelper.GetParent(element) as FrameworkElement;
                    tab = parent?.DataContext as ExplorerTab;
                }
            }

            // TabItemを取得してコンテキストメニューを表示
            if (sender is System.Windows.Controls.TabItem tabItem && tab != null)
            {
                // Context targets are independent of the selected tab.
                // コンテキストメニューを表示（XAMLで設定されたコンテキストメニューを使用）
                if (tabItem.ContextMenu != null)
                {
                    // DataContextを設定してバインディングを有効にする
                    tabItem.ContextMenu.DataContext = tab;
                    tabItem.ContextMenu.Tag = tab; // タブをTagに保存して後で使用
                    tabItem.ContextMenu.PlacementTarget = tabItem;
                    tabItem.ContextMenu.IsOpen = true;
                    e.Handled = true;
                }
            }
        }

        /// <summary>
        /// タブのコンテキストメニューが開かれたときに呼び出されます
        /// </summary>
        /// <param name="sender">イベントの送信元</param>
        /// <param name="e">ルーティングイベント引数</param>
        private void TabContextMenu_Opened(object sender, RoutedEventArgs e)
        {
            if (sender is System.Windows.Controls.ContextMenu contextMenu)
            {
                ContextMenuPresentation.Apply(contextMenu, contextMenu.PlacementTarget as FrameworkElement ?? this);
                var tab = (contextMenu.PlacementTarget as FrameworkElement)?.DataContext as ExplorerTab ?? contextMenu.Tag as ExplorerTab;
                // コンテキストメニューの各MenuItemにタブを保存
                foreach (var item in contextMenu.Items)
                {
                    if (item is System.Windows.Controls.MenuItem menuItem)
                    {
                        menuItem.Tag = tab;
                        if (menuItem.Name == "ToggleTabLockMenuItem")
                            menuItem.Header = LocalizationHelper.GetString(tab?.IsLocked == true ? "UnlockTab" : "LockTab");
                        if (menuItem.Name == "MoveTabToOppositePaneMenuItem")
                            menuItem.IsEnabled = tab != null && (ViewModel.CanMoveTabToPane(tab, true) || ViewModel.CanMoveTabToPane(tab, false));
                        if (menuItem.Name == "MoveTabToNewWindowMenuItem")
                            menuItem.IsEnabled = tab?.CanClose == true;
                        if (menuItem.Name == "ReopenClosedTabMenuItem")
                            menuItem.Command = ViewModel.ReopenClosedTabCommand;
                    }
                }
                AddTabDisplayMenu(contextMenu);
                TabGroupPresentation.AddMenu(contextMenu, tab);
                var previousTags = contextMenu.Items.OfType<System.Windows.Controls.MenuItem>().FirstOrDefault(item => item.Name == "FolderTagsMenu");
                if (previousTags != null) contextMenu.Items.Remove(previousTags);
                if (tab != null && TabTagPresentation.CanTag(tab.CurrentPath))
                {
                    var owner = Window.GetWindow(this);
                    if (owner != null)
                    {
                        var tags = FastExplorer.ShellContextMenu.FilesContextMenuWrapper.CreateTagAssignMenuItem(new[] { tab.CurrentPath },
                            contextMenu.Background, contextMenu.BorderBrush, contextMenu.Foreground, owner, null, contextMenu, tab.ViewModel?.TagDatabase);
                        tags.Name = "FolderTagsMenu";
                        contextMenu.Items.Add(tags);
                    }
                }
                ContextMenuPresentation.ApplyItems(contextMenu);
            }
        }

        private void TabDisplayContextMenu_Opened(object sender, RoutedEventArgs e)
        {
            if (sender is not System.Windows.Controls.ContextMenu menu) return;
            ContextMenuPresentation.Apply(menu, menu.PlacementTarget as FrameworkElement ?? this);
            AddTabDisplayMenu(menu);
            var reopen = menu.Items.OfType<MenuItem>().FirstOrDefault(item => item.Name == "ReopenClosedTabMenuItem");
            if (reopen == null)
            {
                reopen = new MenuItem { Name = "ReopenClosedTabMenuItem", InputGestureText = "Ctrl+Shift+T" };
                menu.Items.Insert(0, reopen);
            }
            reopen.Header = LocalizationHelper.GetString("ReopenClosedTab");
            reopen.Command = ViewModel.ReopenClosedTabCommand;
            ContextMenuPresentation.ApplyItems(menu);
        }

        private void AddTabDisplayMenu(System.Windows.Controls.ContextMenu menu)
        {
            var previous = menu.Items.OfType<System.Windows.Controls.MenuItem>().FirstOrDefault(item => item.Name == "TabDisplayModeMenu");
            if (previous != null) menu.Items.Remove(previous);
            var display = new MenuItem { Name = "TabDisplayModeMenu", Header = LocalizationHelper.GetString("TabDisplay") };
            foreach (var mode in new[] { TabDisplayMode.Top, TabDisplayMode.Side })
            {
                var item = new MenuItem
                {
                    Header = LocalizationHelper.GetString(mode == TabDisplayMode.Top ? "TopTabs" : "SideTabs"),
                    IsCheckable = true,
                    Command = ViewModel.ChangeTabDisplayModeCommand,
                    CommandParameter = mode
                };
                item.SetBinding(System.Windows.Controls.MenuItem.IsCheckedProperty, new Binding(
                    mode == TabDisplayMode.Top ? nameof(ExplorerPageViewModel.IsTopTabDisplayMode) : nameof(ExplorerPageViewModel.IsSideTabDisplayMode))
                {
                    Source = ViewModel,
                    Mode = BindingMode.OneWay
                });
                // MenuItem toggles its check before executing the command. Clicking the already
                // selected mode must also leave its check consistent with the shared setting.
                item.Click += (_, _) => item.GetBindingExpression(System.Windows.Controls.MenuItem.IsCheckedProperty)?.UpdateTarget();
                display.Items.Add(item);
            }
            menu.Items.Add(display);
        }

        /// <summary>
        /// タブのコンテキストメニューのアイテムがクリックされたときに呼び出されます
        /// </summary>
        /// <param name="sender">イベントの送信元</param>
        /// <param name="e">ルーティングイベント引数</param>
        private void TabContextMenuItem_Click(object sender, RoutedEventArgs e)
        {
            if (sender is System.Windows.Controls.MenuItem menuItem && menuItem.Tag is ExplorerTab tab)
            {
                var menuItemName = menuItem.Name;

                switch (menuItemName)
                {
                    case "ToggleTabLockMenuItem":
                        ViewModel.ToggleTabLockCommand.Execute(tab);
                        break;
                    case "DuplicateTabMenuItem":
                        ViewModel.DuplicateTabCommand.Execute(tab);
                        break;
                    case "DuplicateTabToNewWindowMenuItem":
                        ViewModel.DuplicateTabToNewWindowCommand.Execute(tab);
                        break;
                    case "MoveTabToOppositePaneMenuItem":
                        MoveTabToPane(tab, ViewModel.LeftPaneTabs.Contains(tab));
                        break;
                    case "MoveTabToNewWindowMenuItem":
                        ViewModel.MoveTabToNewWindowCommand.Execute(tab);
                        break;
                    case "CloseTabsToLeftMenuItem":
                        ViewModel.CloseTabsToLeftCommand.Execute(tab);
                        break;
                    case "CloseTabsToRightMenuItem":
                        ViewModel.CloseTabsToRightCommand.Execute(tab);
                        break;
                    case "CloseOtherTabsMenuItem":
                        ViewModel.CloseOtherTabsCommand.Execute(tab);
                        break;
                }
            }
        }

        #endregion

        #region タブドラッグ&ドロップ

        /// <summary>
        /// TabItemでマウスが押されたときに呼び出されます（タブのドラッグ開始の検出）
        /// </summary>
        /// <param name="sender">イベントの送信元</param>
        /// <param name="e">マウスボタンイベント引数</param>
        private void TabItem_PreviewMouseLeftButtonDown(object sender, MouseButtonEventArgs e)
        {
            // 操作ボタンと、その文字・アイコンからの入力はヘッダー操作として扱わない。
            if (TabActionArea.IsActionSource(e.OriginalSource as DependencyObject))
                return;

            if (sender is not TabItem tabItem || tabItem.DataContext is not ExplorerTab tab)
                return;

            if (e.ClickCount == 2)
            {
                ReleaseMouseCapture();
                _draggedTab = null;
                _draggedTabItem = null;
                _isTabDragging = false;
                ViewModel.ToggleTabLockCommand.Execute(tab);
                e.Handled = true;
                return;
            }

            _tabDragStartPoint = e.GetPosition(null);
            _draggedTab = tab;
            _draggedTabItem = tabItem;
            _isTabDragging = false;
            
            // ドラッグを開始するために、マウスキャプチャを設定
            tabItem.CaptureMouse();
        }

        /// <summary>
        /// 指定された要素が閉じるボタンかどうかを判定します
        /// </summary>
        private static bool IsCloseButton(object? source)
        {
            if (source is not DependencyObject depObj)
                return false;

            DependencyObject? current = depObj;
            while (current != null)
            {
                if (current is Button button)
                {
                    object? tag = button.Tag;
                    if (tag != null && tag.ToString() == "CloseButton")
                        return true;
                }
                current = VisualTreeHelper.GetParent(current);
            }
            return false;
        }

        /// <summary>
        /// TabItemでマウスが移動したときに呼び出されます（タブのドラッグ開始の判定）
        /// </summary>
        /// <param name="sender">イベントの送信元</param>
        /// <param name="e">マウスイベント引数</param>
        private void TabItem_PreviewMouseMove(object sender, MouseEventArgs e)
        {
            // 早期リターン: マウスボタンが離されている場合は処理しない
            if (e.LeftButton != MouseButtonState.Pressed)
            {
                ReleaseMouseCapture();
                return;
            }

            // 早期リターン: ドラッグ条件を満たさない場合は処理しない
            if (_draggedTabItem is not TabItem dragSource || _isTabDragging)
                return;

            // 閉じるボタン上でのドラッグを防ぐ
            if (IsCloseButton(e.OriginalSource))
                return;

            Point currentPoint = e.GetPosition(null);
            double deltaX = currentPoint.X - _tabDragStartPoint.X;
            double deltaY = currentPoint.Y - _tabDragStartPoint.Y;

            // ドラッグ開始の閾値チェック（Math.Absを避けて絶対値比較を最適化）
            double minDragDistance = SystemParameters.MinimumHorizontalDragDistance;
            if ((deltaX > minDragDistance || deltaX < -minDragDistance) ||
                (deltaY > minDragDistance || deltaY < -minDragDistance))
            {
                _isTabDragging = true;

                if (_isDragging)
                {
                    CancelDelayedRename();
                }

                // TabControl_Dropが呼ばれたかどうかを追跡
                bool dropHandled = false;
                DragEventHandler? dropHandler = null;
                dropHandler = (s, e) =>
                {
                    dropHandled = true;
                };

                // すべてのTabControlのDropイベントを監視
                var tabControls = new List<TabControl>();
                FindVisualChildrenRecursive(this, tabControls);

                foreach (var tabControl in tabControls)
                {
                    tabControl.AddHandler(UIElement.PreviewDropEvent, dropHandler, handledEventsToo: true);
                }

                // ウィンドウを取得
                var window = Window.GetWindow(_draggedTabItem);
                var windowHandle = window != null ? new WindowInteropHelper(window).Handle : IntPtr.Zero;

                // ウィンドウ外へのドロップを検出するためのフラグ
                bool droppedOutsideWindow = false;
                // 最後に検出されたマウス位置（ウィンドウ外判定の精度向上のため）
                Point? lastMousePosition = null;

                // GiveFeedbackイベントでマウス位置を追跡（デフォルトの禁止マークを表示するため、特別な処理は不要）
                GiveFeedbackEventHandler? giveFeedbackHandler = null;
                if (_draggedTabItem != null && windowHandle != IntPtr.Zero)
                {
                    giveFeedbackHandler = (s, e) =>
                    {
                        // 現在のマウス位置を取得（ウィンドウ外判定のため）
                        POINT mousePos;
                        if (GetCursorPos(out mousePos))
                        {
                            lastMousePosition = new Point(mousePos.X, mousePos.Y);

                            // ウィンドウの境界を取得（毎回取得して最新の状態を反映）
                            RECT windowRect;
                            if (GetWindowRect(windowHandle, out windowRect))
                            {
                                // マウス位置がウィンドウ外にあるかどうかをチェック
                                // 境界を含めない（境界上はウィンドウ内とみなす）
                                bool isOutsideWindow = mousePos.X < windowRect.Left || mousePos.X > windowRect.Right ||
                                                       mousePos.Y < windowRect.Top || mousePos.Y > windowRect.Bottom;

                                // ウィンドウ外にいる場合、デフォルトの禁止マークを表示（UseDefaultCursors = trueでデフォルト動作）
                                // ウィンドウ内にいる場合も、デフォルトのカーソルを使用
                                e.UseDefaultCursors = true;
                            }
                            else
                            {
                                // ウィンドウの境界取得に失敗した場合、デフォルトカーソルを使用
                                e.UseDefaultCursors = true;
                            }
                        }
                        else
                        {
                            // マウス位置の取得に失敗した場合、デフォルトカーソルを使用
                            e.UseDefaultCursors = true;
                        }
                    };
                    dragSource.GiveFeedback += giveFeedbackHandler;
                }

                bool dragCancelled = false;
                // QueryContinueDragイベントでウィンドウ外へのドロップを検出
                System.Windows.QueryContinueDragEventHandler? queryContinueDragHandler = null;
                if (_draggedTabItem != null)
                {
                    queryContinueDragHandler = (s, e) =>
                    {
                        if (e.EscapePressed || e.Action == DragAction.Cancel) dragCancelled = true;
                        // ドラッグ中にマウス位置を追跡
                        if (e.Action == DragAction.Continue || e.Action == DragAction.Drop)
                        {
                            // 現在のマウス位置を取得
                            POINT mousePos;
                            if (GetCursorPos(out mousePos))
                            {
                                lastMousePosition = new Point(mousePos.X, mousePos.Y);

                                // ウィンドウの境界を取得（毎回取得して最新の状態を反映）
                                RECT windowRect;
                                if (GetWindowRect(windowHandle, out windowRect))
                                {
                                    // マウス位置がウィンドウ外にあるかどうかをチェック
                                    // 境界を含めない（境界上はウィンドウ内とみなす）
                                    bool isOutsideWindow = mousePos.X < windowRect.Left || mousePos.X > windowRect.Right ||
                                                          mousePos.Y < windowRect.Top || mousePos.Y > windowRect.Bottom;
                                    
                                    if (isOutsideWindow)
                                    {
                                        if (e.Action == DragAction.Drop)
                                        {
                                            droppedOutsideWindow = true;
                                        }
                                        // カーソルは変更しない（GiveFeedbackで禁止マークをポップアップ表示）
                                    }
                                }
                            }
                        }
                    };
                    dragSource.QueryContinueDrag += queryContinueDragHandler;
                }

                try
                {
                    using var drag = new TabDragData(_draggedTab!, PaneTabDrop.Format);
                    var dragResult = DragDrop.DoDragDrop(dragSource, drag.Data, DragDropEffects.Move);
                    if (drag.WasTransferred)
                    {
                        ViewModel.CompleteTabTransfer(_draggedTab!);
                        dropHandled = true;
                    }

                    // ウィンドウ外にドロップされた場合、またはTabControl_Dropが呼ばれなかった場合
                    if (!dragCancelled && !dropHandled && _draggedTab != null)
                    {
                        // ドロップ時のマウス位置を再取得して確認
                        Point? dropPosition = null;
                        bool isOutsideWindow = droppedOutsideWindow; // QueryContinueDragで検出された値を優先

                        // dragResultがNoneの場合、タブがどこにもドロップされなかった可能性が高い
                        // この場合、デスクトップにドロップされたとみなす
                        bool dragResultIsNone = dragResult == DragDropEffects.None;

                        if (windowHandle != IntPtr.Zero)
                        {
                            POINT mousePos;
                            if (GetCursorPos(out mousePos))
                            {
                                RECT windowRect;
                                if (GetWindowRect(windowHandle, out windowRect))
                                {
                                    // マウス位置がウィンドウ外にあるかどうかを再確認
                                    // ただし、QueryContinueDragで既に検出されている場合はそれを優先
                                    bool currentIsOutsideWindow = mousePos.X < windowRect.Left || mousePos.X > windowRect.Right ||
                                                                  mousePos.Y < windowRect.Top || mousePos.Y > windowRect.Bottom;

                                    // QueryContinueDragで検出されていない場合のみ、現在のマウス位置で判定
                                    if (!droppedOutsideWindow)
                                    {
                                        isOutsideWindow = currentIsOutsideWindow;
                                    }
                                    
                                    if (isOutsideWindow)
                                    {
                                        dropPosition = new Point(mousePos.X, mousePos.Y);
                                    }
                                }
                            }
                        }

                        // ドロップが処理されなかった場合、デスクトップにドロップされたかどうかを判定
                        bool isDroppedOnDesktop = false;

                        // まず、droppedOutsideWindowがTrueかどうかを確認（最優先）
                        // QueryContinueDragで一度ウィンドウ外に出たことを検出した場合、デスクトップにドロップされたとみなす
                        if (droppedOutsideWindow)
                        {
                            isDroppedOnDesktop = true;
                        }
                        // dragResultがNoneで、dropHandledがfalseの場合、
                        // タブがどこにもドロップされなかったことを意味するため、デスクトップにドロップされたとみなす
                        else if (dragResultIsNone)
                        {
                            // ウィンドウ外にドロップされたかどうかを再確認（ただし、必須ではない）
                            if (isOutsideWindow)
                            {
                                // ウィンドウ外にドロップされた場合、確実にデスクトップにドロップされたとみなす
                                isDroppedOnDesktop = true;
                            }
                            else
                            {
                                // ウィンドウ外でなくても、dragResultがNoneでdropHandledがfalseの場合、
                                // ドロップ後にマウスがウィンドウ内に戻った可能性があるため、デスクトップにドロップされたとみなす
                                // ただし、lastMousePositionを使用して最後のマウス位置を確認
                                if (lastMousePosition.HasValue)
                                {
                                    // lastMousePositionがウィンドウ外にあるかどうかを確認
                                    RECT windowRect;
                                    if (GetWindowRect(windowHandle, out windowRect))
                                    {
                                        bool lastPosOutsideWindow = lastMousePosition.Value.X < windowRect.Left ||
                                                                   lastMousePosition.Value.X > windowRect.Right ||
                                                                   lastMousePosition.Value.Y < windowRect.Top ||
                                                                   lastMousePosition.Value.Y > windowRect.Bottom;

                                        if (lastPosOutsideWindow)
                                        {
                                            isDroppedOnDesktop = true;
                                        }
                                        else
                                        {
                                            // lastMousePositionもウィンドウ内の場合、デスクトップではない可能性が高い
                                        }
                                    }
                                    else
                                    {
                                        // ウィンドウ矩形が取得できない場合、念のためデスクトップにドロップされたとみなす
                                        isDroppedOnDesktop = true;
                                    }
                                }
                                else
                                {
                                    // lastMousePositionがない場合、念のためデスクトップにドロップされたとみなす
                                    isDroppedOnDesktop = true;
                                }
                            }
                        }
                        else if (isOutsideWindow)
                        {
                            // ウィンドウ外にドロップされた場合（droppedOutsideWindowは既に上でチェック済み）
                            if (dropPosition.HasValue)
                            {
                                // ドロップ位置の下にあるウィンドウを取得
                                POINT dropPoint = new POINT { X = (int)dropPosition.Value.X, Y = (int)dropPosition.Value.Y };
                                IntPtr windowUnderPoint = WindowFromPoint(dropPoint);
                                
                                // デスクトップのウィンドウハンドルを取得
                                IntPtr desktopWindow = GetDesktopWindow();
                                
                                // ウィンドウがデスクトップまたはその子ウィンドウであるかを確認（参考情報として）
                                bool isDesktopOrChild = IsDesktopOrChildWindow(windowUnderPoint, desktopWindow);

                                // ドロップ位置の下にあるウィンドウが現在のアプリケーションのウィンドウでない場合
                                if (windowUnderPoint != windowHandle)
                                {
                                    // ウィンドウ外にドロップされ、かつ現在のアプリケーションのウィンドウでない場合
                                    // （droppedOutsideWindowは既に上でチェック済みなので、ここではfalse）

                                    if (dragResult == DragDropEffects.None)
                                    {
                                        // ウィンドウ外にドロップされ、dragResultがNoneの場合、デスクトップにドロップされたとみなす
                                        // isDesktopOrChildの結果に関わらず、これらの条件が満たされればデスクトップと判定
                                        isDroppedOnDesktop = true;
                                    }
                                    else
                                    {
                                        // dragResultがNoneでない場合、別のアプリケーションがドロップを受け取った可能性がある
                                        // ただし、windowUnderPointがデスクトップまたはその子ウィンドウである場合は、デスクトップにドロップされたとみなす
                                        isDroppedOnDesktop = isDesktopOrChild;
                                    }
                                }
                                else
                                {
                                    // 現在のアプリケーションのウィンドウの上にドロップされた場合は、デスクトップではない
                                    isDroppedOnDesktop = false;
                                }
                            }
                            else
                            {
                                // dropPositionが取得できない場合でも、ウィンドウ外にドロップされた場合の判定
                                // （droppedOutsideWindowは既に上でチェック済みなので、ここではfalse）
                                if (dragResult == DragDropEffects.None)
                                {
                                    isDroppedOnDesktop = true;
                                }
                                else
                                {
                                    isDroppedOnDesktop = false;
                                }
                            }
                        }
                        
                        // デスクトップにドロップされた場合のみ、新しいウィンドウを作成
                        if (isDroppedOnDesktop)
                        {
                            try
                            {
                                // デスクトップにドロップされた場合、新しいウィンドウを作成（ドロップ位置を指定）
                                // dropPositionがnullの場合は、lastMousePositionを使用、それもnullの場合は位置を指定しない
                                ViewModel.MoveTabToNewWindow(_draggedTab, dropPosition ?? lastMousePosition);
                                
                                // デスクトップドロップ完了後、変数をクリア
                                _draggedTab = null;
                                _draggedTabItem = null;
                                _isTabDragging = false;
                            }
                            catch (System.Exception)
                            {
                                // 例外が発生した場合、位置を指定せずに新しいウィンドウを作成
                                try
                                {
                                    ViewModel.MoveTabToNewWindow(_draggedTab, null);
                                    
                                    // 例外が発生しても、変数をクリア
                                    _draggedTab = null;
                                    _draggedTabItem = null;
                                    _isTabDragging = false;
                                }
                                catch (System.Exception)
                                {
                                    // 失敗した場合も変数をクリア
                                    _draggedTab = null;
                                    _draggedTabItem = null;
                                    _isTabDragging = false;
                                }
                            }
                        }
                    }
                }
                finally
                {
                    PaneTabDrop.ClearAll();
                    // Dropイベントを削除
                    foreach (var tabControl in tabControls)
                    {
                        tabControl.RemoveHandler(UIElement.PreviewDropEvent, dropHandler);
                    }

                    // GiveFeedbackイベントを削除
                    if (giveFeedbackHandler != null)
                    {
                        dragSource.GiveFeedback -= giveFeedbackHandler;
                    }

                    // QueryContinueDragイベントを削除
                    if (queryContinueDragHandler != null)
                    {
                        dragSource.QueryContinueDrag -= queryContinueDragHandler;
                    }
                    if (dragSource.IsMouseCaptured) dragSource.ReleaseMouseCapture();
                    _draggedTab = null;
                    _draggedTabItem = null;
                    _isTabDragging = false;
                }

                _isTabDragging = false;
            }
        }

        /// <summary>
        /// TabItemでマウスボタンが離されたときに呼び出されます
        /// </summary>
        private void TabItem_PreviewMouseLeftButtonUp(object sender, MouseButtonEventArgs e)
        {
            // 閉じるボタン上でクリックされた場合は処理しない
            if (IsCloseButton(e.OriginalSource))
                return;

            ReleaseMouseCapture();

            // ドラッグが開始されなかった場合（単なるクリック）は、タブを選択
            if (!_isTabDragging && _draggedTab != null && sender is TabItem tabItem && tabItem.DataContext is ExplorerTab tab)
            {
                Point currentPoint = e.GetPosition(null);
                double deltaX = currentPoint.X - _tabDragStartPoint.X;
                double deltaY = currentPoint.Y - _tabDragStartPoint.Y;
                double minDragDistance = SystemParameters.MinimumHorizontalDragDistance;

                // 単なるクリックの場合、タブを選択（Math.Absを避けて絶対値比較を最適化）
                if (deltaX >= -minDragDistance && deltaX <= minDragDistance &&
                    deltaY >= -minDragDistance && deltaY <= minDragDistance)
                {
                    // ViewModelプロパティを一度だけ取得してキャッシュ（高速化）
                    var isSplitPaneEnabled = ViewModel.IsSplitPaneEnabled;
                    if (isSplitPaneEnabled)
                    {
                        // TabControlの親要素を検索（高速化：キャッシュを活用）
                        if (!_tabControlCache.TryGetValue(tabItem, out var tabControl))
                        {
                            tabControl = VirtualTreeUtil.FindAncestor<TabControl>(tabItem);
                            _tabControlCache[tabItem] = tabControl;
                        }
                        if (tabControl != null)
                        {
                            int column = Grid.GetColumn(tabControl);
                            if (column == 0)
                            {
                                ViewModel.SelectedLeftPaneTab = tab;
                            }
                            else if (column == 2)
                            {
                                ViewModel.SelectedRightPaneTab = tab;
                            }
                        }
                    }
                    else
                    {
                        ViewModel.SelectedTab = tab;
                    }
                }
            }

            // 変数をクリア（ドロップが完了していない場合のみ）
            if (!_isTabDragging)
            {
                _draggedTab = null;
                _draggedTabItem = null;
            }
            _isTabDragging = false;
        }

        /// <summary>
        /// マウスキャプチャを解放します
        /// </summary>
        private new void ReleaseMouseCapture()
        {
            if (_draggedTabItem != null)
            {
                _draggedTabItem.ReleaseMouseCapture();
            }
        }

        /// <summary>
        /// TabControlでドラッグオーバーされたときに呼び出されます
        /// </summary>
        /// <param name="sender">イベントの送信元</param>
        /// <param name="e">ドラッグイベント引数</param>
        private TabControl? GetSplitterDropPane(DragEventArgs e)
        {
            if (!ViewModel.IsSplitPaneEnabled || _draggedTab == null || _draggedTabItem == null ||
                e.Data.GetDataPresent(SideTabStrip.DragFormat) ||
                e.Data.GetDataPresent(DataFormats.FileDrop) || e.Data.GetDataPresent("FileSystemItem"))
                return null;
            return ViewModel.LeftPaneTabs.Contains(_draggedTab) ? RightPaneTabControl
                : ViewModel.RightPaneTabs.Contains(_draggedTab) ? LeftPaneTabControl : null;
        }

        private void PaneSplitter_DragOver(object sender, DragEventArgs e)
        {
            if (GetSplitterDropPane(e) is TabControl pane) TabControl_DragOver(pane, e);
            else { e.Effects = DragDropEffects.None; e.Handled = true; }
        }

        private void PaneSplitter_Drop(object sender, DragEventArgs e)
        {
            if (GetSplitterDropPane(e) is TabControl pane) TabControl_Drop(pane, e);
            else { e.Effects = DragDropEffects.None; e.Handled = true; }
        }

        private TabItem? GetTopTabDropTarget(TabControl owner, DragEventArgs e)
        {
            // The divider is a transfer to the opposite pane's corresponding tab region.
            if (_draggedTab != null &&
                VirtualTreeUtil.FindAncestor<GridSplitter>(e.OriginalSource as DependencyObject) == SplitPaneGridSplitter &&
                owner.ItemsSource is ObservableCollection<ExplorerTab> tabs)
            {
                var first = tabs.FirstOrDefault(tab => tab.IsLocked == _draggedTab.IsLocked);
                return first == null ? null : owner.ItemContainerGenerator.ContainerFromItem(first) as TabItem;
            }
            return TabDropHitTest.FindNearestContainer<TabItem>(owner, e.GetPosition(owner));
        }

        public bool MoveTabToPane(ExplorerTab tab, bool right, string? groupId = null,
            bool explicitGroup = false, ExplorerTab? anchor = null, bool after = true)
        {
            if (!ViewModel.MoveTabToPane(tab, right, groupId, explicitGroup, anchor, after)) return false;
            RefreshAfterPaneTabMove();
            return true;
        }

        public bool MoveTabGroupToPane(Wpf.Ui.Controls.TabGroup group, bool right, ExplorerTab? anchor = null, bool after = true)
        {
            if (!ViewModel.MoveTabGroupToPane(group, right, anchor, after)) return false;
            RefreshAfterPaneTabMove();
            return true;
        }

        private void RefreshAfterPaneTabMove()
        {
            _cachedLeftListView = null;
            _cachedRightListView = null;
            _paneCache.Clear();
            Dispatcher.BeginInvoke(new Action(() =>
            {
                _paneCache.Clear();
                UpdateListViewBackgroundColors();
                SyncCommandBarTargetPane();
            }), DispatcherPriority.Loaded);
        }

        private void TabControl_DragLeave(object sender, DragEventArgs e)
        {
            if (sender is FrameworkElement surface) PaneTabDrop.Clear(surface);
        }

        private bool HandleCrossPaneTabDrop(object sender, DragEventArgs e, bool apply)
        {
            if (e.Data.GetDataPresent(SideTabStrip.DragFormat) || e.Data.GetDataPresent(DataFormats.FileDrop) || e.Data.GetDataPresent("FileSystemItem") ||
                e.Data.GetDataPresent(SideTabStrip.GroupDragFormat) || e.Data.GetDataPresent("FastExplorer.TopTabGroupReorder")) return false;
            var tab = TabDragData.GetData(e.Data, PaneTabDrop.Format) as ExplorerTab;
            if (sender is TabControl splitterOwner && tab != null &&
                VirtualTreeUtil.FindAncestor<GridSplitter>(e.OriginalSource as DependencyObject) == SplitPaneGridSplitter &&
                splitterOwner.ItemsSource is ObservableCollection<ExplorerTab> splitterTabs)
            {
                bool right = ReferenceEquals(splitterTabs, ViewModel.RightPaneTabs);
                bool valid = ViewModel.CanMoveTabToPane(tab, right);
                if (apply && valid) valid = MoveTabToPane(tab, right);
                e.Effects = valid ? DragDropEffects.Move : DragDropEffects.None;
                e.Handled = true;
                return true;
            }
            return sender is TabControl owner && PaneTabDrop.Handle(this, owner, owner, e, tab, false, apply);
        }
        private void TabControl_DragOver(object sender, DragEventArgs e)
        {
            if (HandleWindowTabDrop(sender, e, false)) return;
            if (HandleCrossPaneTabDrop(sender, e, false)) return;
            if (sender is TabControl groupOwner && TabGroupPresentation.HandleDrop(groupOwner, e, TabDragData.GetData(e.Data, PaneTabDrop.Format) as ExplorerTab, false)) return;
            // Side drags belong to the nested strip, even if a prior Top gesture left state.
            if (e.Data.GetDataPresent(SideTabStrip.DragFormat)) return;
            // ファイルのドラッグ＆ドロップの場合は処理しない（ListViewで処理する）
            if (e.Data.GetDataPresent(DataFormats.FileDrop) || e.Data.GetDataPresent("FileSystemItem"))
            {
                // ファイルのドラッグ＆ドロップの場合は、TabControlでは処理せず、ListViewに伝播させる
                e.Handled = false;
                return;
            }

            if (TabDragData.GetData(e.Data, PaneTabDrop.Format) is not ExplorerTab dragged || !ReferenceEquals(dragged, _draggedTab)) { e.Effects = DragDropEffects.None; return; }

            // タブの並び替えの場合のみ処理
            if (_draggedTabItem == null)
            {
                e.Effects = DragDropEffects.None;
                e.Handled = false;
                return;
            }

            var target = sender is TabControl owner
                ? GetTopTabDropTarget(owner, e)?.DataContext as ExplorerTab
                : null;
            var tabs = (sender as TabControl)?.ItemsSource as ObservableCollection<ExplorerTab>;
            if (tabs != null && _draggedTab != null)
                target = TabOrderRules.ResolvePaneTarget(tabs, _draggedTab, target);
            e.Effects = _draggedTab != null && tabs != null && TabOrderRules.CanTarget(_draggedTab, target) &&
                TabOrderRules.CanInsert(tabs, _draggedTab, target == null ? tabs.Count : tabs.IndexOf(target))
                ? DragDropEffects.Move : DragDropEffects.None;
            e.Handled = true;
        }

        /// <summary>
        /// TabControlでドロップされたときに呼び出されます（タブの並び替え）
        /// wpfuiの実装を参考に、HitTestを使ってドロップ位置のTabItemを検出
        /// </summary>
        /// <param name="sender">イベントの送信元</param>
        /// <param name="e">ドラッグイベント引数</param>
        private void TabControl_Drop(object sender, DragEventArgs e)
        {
            if (HandleWindowTabDrop(sender, e, true)) return;
            if (HandleCrossPaneTabDrop(sender, e, true)) return;
            if (sender is TabControl groupOwner && TabGroupPresentation.HandleDrop(groupOwner, e, TabDragData.GetData(e.Data, PaneTabDrop.Format) as ExplorerTab, true)) return;
            if (e.Data.GetDataPresent(SideTabStrip.DragFormat)) return;
            try
            {
                // ファイルのドラッグ＆ドロップの場合は処理しない（ListViewで処理する）
                if (e.Data.GetDataPresent(DataFormats.FileDrop) || e.Data.GetDataPresent("FileSystemItem"))
                {
                    // ファイルのドラッグ＆ドロップの場合は、TabControlでは処理せず、ListViewに伝播させる
                    e.Handled = false;
                    return;
                }

                if (TabDragData.GetData(e.Data, PaneTabDrop.Format) is not ExplorerTab dragged || !ReferenceEquals(dragged, _draggedTab)) { e.Effects = DragDropEffects.None; return; }

                // 早期リターン: 必要な変数がnullの場合は処理しない
                if (_draggedTabItem == null || _draggedTab == null || sender is not TabControl dropTabControl)
                    return;

                e.Handled = true;

                // ViewModelプロパティを一度だけ取得してキャッシュ（高速化）
                var isSplitPaneEnabled = ViewModel.IsSplitPaneEnabled;

                // ドロップ先のコレクションを取得（dropColumnをキャッシュして再利用）
                ObservableCollection<ExplorerTab>? dropTabs;
                int dropColumn = -1;
                if (isSplitPaneEnabled)
                {
                    dropColumn = Grid.GetColumn(dropTabControl);
                    dropTabs = dropColumn == 0 ? ViewModel.LeftPaneTabs
                        : dropColumn == 2 ? ViewModel.RightPaneTabs
                        : null;
                    if (dropTabs == null)
                        return;
                }
                else
                {
                    dropTabs = ViewModel.Tabs;
                }

                // ドラッグ元のコレクションを取得（高速化：キャッシュされたTabControlを使用）
                ObservableCollection<ExplorerTab>? sourceTabs;
                if (isSplitPaneEnabled)
                {
                    // ドラッグ元のTabControlを特定（高速化：キャッシュを活用）
                    TabControl? sourceTabControl = null;
                    if (_draggedTabItem != null && !_tabControlCache.TryGetValue(_draggedTabItem, out sourceTabControl))
                    {
                        sourceTabControl = VirtualTreeUtil.FindAncestor<TabControl>(_draggedTabItem);
                        if (_draggedTabItem != null)
                        {
                            _tabControlCache[_draggedTabItem] = sourceTabControl;
                        }
                    }
                    if (sourceTabControl == null)
                        return;

                    int sourceColumn = Grid.GetColumn(sourceTabControl);
                    sourceTabs = sourceColumn == 0 ? ViewModel.LeftPaneTabs
                        : sourceColumn == 2 ? ViewModel.RightPaneTabs
                        : null;
                    if (sourceTabs == null)
                        return;
                }
                else
                {
                    sourceTabs = ViewModel.Tabs;
                }

                // ペイン間での移動か、同じペイン内での移動かを判定
                bool isCrossPaneMove = sourceTabs != dropTabs;

                // DragOverと同じ位置判定を使い、境界の隙間でもロック領域の判定を維持する。
                Point dropPosition = e.GetPosition(dropTabControl);
                var targetTabItem = GetTopTabDropTarget(dropTabControl, e);
                var targetTab = targetTabItem?.DataContext as ExplorerTab;
                targetTab = TabOrderRules.ResolvePaneTarget(dropTabs, _draggedTab, targetTab);
                if (!TabOrderRules.CanTarget(_draggedTab, targetTab) ||
                    !TabOrderRules.CanInsert(dropTabs, _draggedTab, targetTab == null ? dropTabs.Count : dropTabs.IndexOf(targetTab)))
                {
                    e.Effects = DragDropEffects.None;
                    e.Handled = true;
                    return;
                }

                // コレクション変更を高速化するため、UI更新を最小限に抑制
                if (isCrossPaneMove)
                {
                    if (!MoveTabToPane(_draggedTab, dropColumn == 2, anchor: targetTab, after: false)) e.Effects = DragDropEffects.None;
                }
                else
                {
                    // 同じペイン内での移動
                    int draggedIndex = dropTabs.IndexOf(_draggedTab);
                    if (draggedIndex < 0)
                        return;

                    // ターゲットタブが見つからない場合は、ドロップ位置から挿入位置を決定
                    if (targetTab == null || targetTab == _draggedTab)
                    {
                        // ドロップ位置が最後のタブより右側にある場合は、最後に追加
                        if (dropTabs.Count > 0)
                        {
                            var lastTab = dropTabs[dropTabs.Count - 1];
                            if (dropTabControl.ItemContainerGenerator.ContainerFromItem(lastTab) is TabItem lastItem)
                            {
                                var lastPosition = lastItem.TransformToAncestor(dropTabControl).Transform(new Point(0, 0));
                                if (dropPosition.X > lastPosition.X + lastItem.ActualWidth)
                                {
                                    // 最後のタブより右側にドロップされた場合は、最後に移動
                                    int lastIndex = dropTabs.Count - 1;
                                    if (draggedIndex != lastIndex)
                                    {
                                        // Moveメソッドを使用してUI更新を1回に削減
                                        if (!TabOrderRules.Move(dropTabs, _draggedTab, lastIndex)) return;
                                        dropTabControl.SelectedItem = _draggedTab;
                                    }
                                    return;
                                }
                            }
                        }
                        // それ以外の場合は移動しない（既に正しい位置にある可能性がある）
                        return;
                    }

                    // ターゲットタブがドラッグ中のタブと同じ場合は移動しない
                    if (targetTabItem == _draggedTabItem)
                        return;

                    // タブの並び替えを直接実行（最適化: Moveメソッドを使用してUI更新を1回に削減）
                    int targetIndex = dropTabs.IndexOf(targetTab);
                    if (targetIndex < 0 || draggedIndex == targetIndex)
                        return;

                    // コレクションの変更を実行（Moveメソッドで1回のUI更新のみ）
                    // ObservableCollection.Moveは、RemoveAtとInsertを1回の操作として実行し、
                    // CollectionChangedイベントを1回だけ発火するため、パフォーマンスが向上
                    if (!TabOrderRules.Move(dropTabs, _draggedTab, targetIndex)) return;

                    // SelectedItemを同期的に設定（ListViewが表示されるようにする）
                    // TwoWayバインディングにより、ViewModelも自動的に更新され、TabItemのIsSelectedも自動的に更新される
                    dropTabControl.SelectedItem = _draggedTab;
                }

                // ドロップ完了後に変数をクリア
                _draggedTab = null;
                _draggedTabItem = null;
                _isTabDragging = false;

                // タブが移動したため、ペインキャッシュをクリア（ドライブ要素などのペイン判定を正しく更新するため）
                // 即座にクリアして、UI更新後にも再クリア（ビジュアルツリーが更新されるのを待つ）
                _paneCache.Clear();

                // UI更新後に再度キャッシュをクリア（ビジュアルツリーの更新を確実に反映）
                // デリゲートをキャッシュしてメモリ割り当てを削減
                Dispatcher.BeginInvoke(
                    new System.Action(() => _paneCache.Clear()),
                    DispatcherPriority.Loaded);
            }
            catch (System.Exception)
            {
                // ドロップ完了後に変数をクリア（例外が発生しても状態をリセット）
                _draggedTab = null;
                _draggedTabItem = null;
                _isTabDragging = false;
            }
        }

        #endregion

        #region タブイベント

        /// <summary>
        /// TabControlでタブが追加されようとしたときに呼び出されます
        /// </summary>
        /// <param name="sender">イベントの送信元</param>
        /// <param name="e">タブ追加イベント引数</param>
        private void TabControl_TabAdding(object sender, TabAddingEventArgs e)
        {
            if (sender is not TabControl tabControl)
                return;

            // どのTabControlから呼ばれたかを判定
            var column = Grid.GetColumn(tabControl);
            if (ViewModel.IsSplitPaneEnabled)
            {
                if (column == 0)
                {
                    // 左ペイン
                    ViewModel.CreateNewLeftPaneTabCommand.Execute(tabControl.SelectedItem as ExplorerTab);
                }
                else if (column == 2)
                {
                    // 右ペイン
                    ViewModel.CreateNewRightPaneTabCommand.Execute(tabControl.SelectedItem as ExplorerTab);
                }
            }
            else
            {
                // 通常モード
                ViewModel.CreateNewTabCommand.Execute(tabControl.SelectedItem as ExplorerTab);
            }

            if (e.TargetGroupId != null && tabControl.SelectedItem is ExplorerTab added &&
                tabControl is Wpf.Ui.Controls.TabView grouped && grouped.TabGroups?.Any(g => g.Id == e.TargetGroupId) == true)
            {
                added.GroupId = e.TargetGroupId;
                var group = grouped.TabGroups.First(g => g.Id == e.TargetGroupId);
                grouped.TrySetGroupExpanded(group, true);
                if (tabControl.ItemsSource is ObservableCollection<ExplorerTab> tabs) ViewModel.NormalizeTabLocks(tabs);
            }

            // イベントをキャンセル（WPFUI標準のタブ追加を防ぐ）
            e.Cancel = true;
        }

        /// <summary>
        /// TabControlでタブが閉じられようとしたときに呼び出されます
        /// </summary>
        /// <param name="sender">イベントの送信元</param>
        /// <param name="e">タブ閉じるイベント引数</param>
        private void TabControl_TabClosing(object sender, TabClosingEventArgs e)
        {
            if (e.TabItem?.DataContext is ExplorerTab tab)
            {
                // ViewModelのCloseTabCommandを実行
                ViewModel.CloseTabCommand.Execute(tab);
                // イベントをキャンセル（WPFUI標準のタブ閉じる処理を防ぐ）
                e.Cancel = true;
            }
        }

        #endregion

        #region Win32 API定義

        // Win32 APIの定義
        [StructLayout(LayoutKind.Sequential)]
        private struct POINT
        {
            public int X;
            public int Y;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct RECT
        {
            public int Left;
            public int Top;
            public int Right;
            public int Bottom;
        }

        [DllImport("user32.dll")]
        private static extern bool GetCursorPos(out POINT lpPoint);

        [DllImport("user32.dll")]
        private static extern IntPtr WindowFromPoint(POINT point);

        [DllImport("user32.dll")]
        private static extern IntPtr GetDesktopWindow();

        [DllImport("user32.dll")]
        private static extern IntPtr GetParent(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern bool GetWindowRect(IntPtr hWnd, out RECT lpRect);

        #endregion

        #region ウィンドウ操作（Win32 API）

        /// <summary>
        /// 指定されたウィンドウがデスクトップまたはその子ウィンドウであるかを確認します
        /// </summary>
        /// <param name="hWnd">確認するウィンドウハンドル</param>
        /// <param name="desktopWindow">デスクトップのウィンドウハンドル</param>
        /// <returns>デスクトップまたはその子ウィンドウである場合はtrue、それ以外はfalse</returns>
        private static bool IsDesktopOrChildWindow(IntPtr hWnd, IntPtr desktopWindow)
        {
            if (hWnd == IntPtr.Zero)
                return false;

            // デスクトップウィンドウ自体である場合
            if (hWnd == desktopWindow)
                return true;

            // 親ウィンドウを再帰的に確認して、デスクトップの子ウィンドウであるかを確認
            IntPtr currentWindow = hWnd;
            const int maxDepth = 10; // 無限ループを防ぐための最大深度
            int depth = 0;

            while (depth < maxDepth)
            {
                IntPtr parent = GetParent(currentWindow);
                if (parent == IntPtr.Zero)
                {
                    // 親ウィンドウがない場合、デスクトップの子ウィンドウではない
                    break;
                }

                if (parent == desktopWindow)
                {
                    // 親ウィンドウがデスクトップである場合、デスクトップの子ウィンドウである
                    return true;
                }

                currentWindow = parent;
                depth++;
            }

            return false;
        }

        #endregion

        #region カーソル操作（Win32 API）

        [DllImport("user32.dll")]
        private static extern IntPtr SetCursor(IntPtr hCursor);

        [DllImport("user32.dll", CharSet = CharSet.Auto)]
        private static extern IntPtr LoadCursor(IntPtr hInstance, IntPtr lpCursorName);

        [DllImport("user32.dll")]
        private static extern uint GetDoubleClickTime();

        private static readonly IntPtr IDC_HAND = new IntPtr(32649); // Windows標準の手カーソル

        #endregion

        #region リネーム処理

        /// <summary>
        /// 指定されたListViewで選択中のアイテムのリネームを開始します
        /// </summary>
        /// <param name="listView">対象のListView</param>
        private void StartRename(ListView listView)
        {
            if (listView == null)
                return;

            // リネーム開始前のアクティブペーンを記録（F2キー時点で記録）
            _activePaneBeforeRename = ViewModel.IsSplitPaneEnabled ? ViewModel.ActivePane : -1;

            // ListViewがどのペインに属しているかを判定してタブを取得
            ExplorerTab? targetTab = null;

            if (ViewModel.IsSplitPaneEnabled)
            {
                var pane = GetPaneForElement(listView);
                if (pane == 0)
                {
                    targetTab = ViewModel.SelectedLeftPaneTab;
                }
                else if (pane == 2)
                {
                    targetTab = ViewModel.SelectedRightPaneTab;
                }
                else
                {
                    targetTab = GetActiveTab();
                }
            }
            else
            {
                targetTab = ViewModel.SelectedTab;
            }

            if (targetTab == null)
                return;

            var selectedItem = targetTab.ViewModel.SelectedItem;
            if (selectedItem == null)
                return;

            // 選択中のListViewItemを取得
            var listViewItem = listView.ItemContainerGenerator.ContainerFromItem(selectedItem) as ListViewItem;
            if (listViewItem == null)
                return;

            StartRenameForItem(listViewItem, selectedItem, targetTab);
        }

        /// <summary>
        /// 指定されたDataGridで指定アイテムのリネームを開始します（クリックから呼ぶ用）
        /// </summary>
        private void StartRename(DataGrid dataGrid, FileSystemItem item)
        {
            if (item?.IsNetworkResource == true) return;
            if (dataGrid == null) return;
            if (item == null) return;
            if (_isRenaming) return;

            // リネーム開始前のアクティブペーンを記録
            _activePaneBeforeRename = ViewModel.IsSplitPaneEnabled ? ViewModel.ActivePane : -1;

            var targetTab = GetTabForDataGrid(dataGrid);
            if (targetTab?.ViewModel == null) return;

            // ★ここが重要：確実に「この item」を選択状態にする
            targetTab.ViewModel.SelectedItem = item;

            // UI側も合わせる（DataGridの選択状態）
            if (!Equals(dataGrid.SelectedItem, item))
                dataGrid.SelectedItem = item;

            dataGrid.ScrollIntoView(item);
            dataGrid.UpdateLayout();

            // 行を取得して既存処理へ
            var row = dataGrid.ItemContainerGenerator.ContainerFromItem(item) as DataGridRow;
            if (row == null)
            {
                var dispatcher = Application.Current?.Dispatcher;
                if (dispatcher == null) return;

                var retry = 0;
                System.Action? tryGetRow = null;
                tryGetRow = () =>
                {
                    row = dataGrid.ItemContainerGenerator.ContainerFromItem(item) as DataGridRow;
                    if (row == null && retry < 5)
                    {
                        retry++;
                        dispatcher.BeginInvoke(DispatcherPriority.Loaded, tryGetRow);
                    }
                    else if (row != null)
                    {
                        StartRenameForDataGridRow(row, item, targetTab);
                    }
                };
                dispatcher.BeginInvoke(DispatcherPriority.Loaded, tryGetRow);
                return;
            }

            StartRenameForDataGridRow(row, item, targetTab);
        }


        /// <summary>
        /// 指定されたDataGridRowで選択中のアイテムのリネームを開始します
        /// </summary>
        /// <param name="dataGridRow">対象のDataGridRow</param>
        /// <param name="item">リネーム対象のFileSystemItem</param>
        /// <param name="tab">リネーム対象のタブ</param>
        private void StartRenameForDataGridRow(DataGridRow dataGridRow, FileSystemItem item, ExplorerTab? tab = null)
        {
            if (item.IsNetworkResource) return;
            if (_isRenaming)
                return;

            // DataGridRowがまだレンダリングされていない場合は、レンダリングされるまで待つ
            if (!dataGridRow.IsLoaded)
            {
                dataGridRow.Loaded += (s, e) =>
                {
                    StartRenameForDataGridRow(dataGridRow, item, tab);
                };
                return;
            }

            // DataGridRowから最初のセル（名前列）を取得
            var nameCell = FindNameCellInRow(dataGridRow);
            if (nameCell == null)
            {
                // セルが見つからない場合は、少し待ってから再試行
                var dispatcher = Application.Current?.Dispatcher;
                if (dispatcher != null)
                {
                    dispatcher.BeginInvoke(DispatcherPriority.Loaded, new System.Action(() =>
                    {
                        nameCell = FindNameCellInRow(dataGridRow);
                        if (nameCell != null)
                        {
                            StartRenameForDataGridRowInternal(dataGridRow, item, tab, nameCell);
                        }
                    }));
                }
                return;
            }

            // DataGridの編集モードに入る前に、元の名前とフルパスを保存（重要！）
            // BeginEdit()が呼ばれると、DataGridが自動的にTextBoxの値をViewModelのプロパティにバインドして、
            // その結果item.Nameが更新されてしまう可能性があるため、事前に保存する必要がある
            _originalItemName = item.Name;
            _originalFullPath = item.FullPath;
            
            // DataGridの編集モードに入る
            var dataGrid = VirtualTreeUtil.FindAncestor<DataGrid>(dataGridRow);
            if (dataGrid != null)
            {
                // 行を選択
                dataGrid.SelectedItem = item;
                dataGrid.CurrentItem = item;
                
                // セルにフォーカスを設定してから編集モードに入る
                nameCell.Focus();
                
                // セルが編集可能か確認
                if (nameCell.Column != null && !nameCell.Column.IsReadOnly)
                {
                    // 編集モードに入る（セルに直接フォーカスを設定してからBeginEditを呼び出す）
                    var dispatcher = Application.Current?.Dispatcher;
                    if (dispatcher != null)
                    {
                        dispatcher.BeginInvoke(DispatcherPriority.Input, new Action(() =>
                        {
                            // セルに再度フォーカスを設定
                            nameCell.Focus();
                            
                            // 編集モードに入る
                            if (dataGrid.BeginEdit())
                            {
                                // 編集モードに入った後にTextBoxを取得してイベントハンドラーを追加
                                dispatcher.BeginInvoke(DispatcherPriority.Input, new Action(() =>
                                {
                                    StartRenameForDataGridRowInternal(dataGridRow, item, tab, nameCell);
                                }));
                            }
                        }));
                    }
                }
            }
        }

        /// <summary>
        /// DataGridRowのリネーム処理の内部実装
        /// </summary>
        private void StartRenameForDataGridRowInternal(DataGridRow dataGridRow, FileSystemItem item, ExplorerTab? tab, DataGridCell nameCell, int retryCount = 0)
        {
            // Dispatcherを一度だけ取得
            var dispatcher = Application.Current?.Dispatcher;

            // セル内のTextBoxを見つける（編集モードではCellEditingTemplateが使用される）
            var textBox = FindVisualChild<TextBox>(nameCell, "FileNameTextBox");

            if (textBox == null)
            {
                // 見つからない場合は、少し待ってから再試行（最大3回）
                if (retryCount < 3 && dispatcher != null)
                {
                    dispatcher.BeginInvoke(DispatcherPriority.Loaded, new Action(() =>
                    {
                        StartRenameForDataGridRowInternal(dataGridRow, item, tab, nameCell, retryCount + 1);
                    }));
                }
                return;
            }

            // リネーム開始前のアクティブペーンは、StartRenameで既に記録済み

            _isRenaming = true;
            _renameStartedTime = DateTime.Now; // リネーム開始時刻を記録
            _renamingItem = item;
            // _originalItemNameと_originalFullPathは既にStartRenameForDataGridRowで保存済み
            // BeginEdit()の後にitem.Nameやitem.FullPathが更新されている可能性があるため、
            // 既に保存された値を使用する（上書きしない）
            if (_originalItemName == null)
                _originalItemName = item.Name;
            if (_originalFullPath == null)
                _originalFullPath = item.FullPath;
            
            _renameTextBox = textBox;
            _renameTextBlock = null; // 編集モードではTextBlockは使用しない
            _renamingDataGridRow = dataGridRow;
            _renamingTab = tab ?? GetActiveTab();

            // DataGridの列幅に基づいてTextBoxのMaxWidthを更新
            var dataGrid = VirtualTreeUtil.FindAncestor<DataGrid>(dataGridRow);
            if (dataGrid != null)
            {
                UpdateTextBoxMaxWidth(textBox, dataGrid);
                
                // 列幅変更を監視（初回のみ）
                if (!_columnWidthChangedHandlers.ContainsKey(dataGrid))
                {
                    var handler = new EventHandler((s, e) =>
                    {
                        // リネーム中の場合、TextBoxのMaxWidthを更新
                        if (_isRenaming && _renameTextBox != null)
                        {
                            UpdateTextBoxMaxWidth(_renameTextBox, dataGrid);
                        }
                    });
                    
                    // DataGridのLayoutUpdatedイベントで列幅変更を監視
                    dataGrid.LayoutUpdated += handler;
                    _columnWidthChangedHandlers[dataGrid] = handler;
                }
            }

            // イベントハンドラーを追加
            // PreviewKeyDownで処理することで、ExplorerPage_PreviewKeyDownより先に処理される
            textBox.PreviewKeyDown += RenameTextBox_PreviewKeyDown;
            textBox.LostFocus += RenameTextBox_LostFocus;

            // TextBoxが完全にレンダリングされた後にフォーカスを設定
            if (dispatcher != null)
            {
                // まずLoadedイベントを待つか、Loaded優先度で処理
                if (textBox.IsLoaded)
                {
                    // 既にロードされている場合は、すぐにフォーカスを設定
                    dispatcher.BeginInvoke(DispatcherPriority.Loaded, new Action(() =>
                    {
                        SetFocusAndSelectText(textBox, item);
                    }));
                }
                else
                {
                    // まだロードされていない場合は、Loadedイベントを待つ
                    textBox.Loaded += (s, e) =>
                    {
                        dispatcher.BeginInvoke(DispatcherPriority.Loaded, new Action(() =>
                        {
                            SetFocusAndSelectText(textBox, item);
                        }));
                    };
                }
            }
            else
            {
                // Dispatcherが取得できない場合は直接設定を試みる
                SetFocusAndSelectText(textBox, item);
            }
        }

        /// <summary>
        /// TextBoxにフォーカスを設定し、テキストを選択する
        /// </summary>
        private void SetFocusAndSelectText(TextBox textBox, FileSystemItem item)
        {
            // フォーカスを設定（Keyboard.Focusも試す）
            if (!textBox.Focus())
            {
                Keyboard.Focus(textBox);
            }

            // フォーカスが確実に設定されるまで少し待ってから選択処理を行う
            var dispatcher = Application.Current?.Dispatcher;
            if (dispatcher != null)
            {
                dispatcher.BeginInvoke(DispatcherPriority.Input, new Action(() =>
                {
                    // まず右端に移動してスクロール
                    textBox.CaretIndex = textBox.Text.Length;
                    
                    // TextBox内のScrollViewerを取得して右端までスクロール
                    var scrollViewer = GetScrollViewer(textBox);
                    if (scrollViewer != null)
                    {
                        // 右端までスクロール（大きなオフセット値を設定）
                        scrollViewer.ScrollToHorizontalOffset(scrollViewer.ExtentWidth);
                    }
                    else
                    {
                        // ScrollViewerが見つからない場合は、ScrollToEnd()を試す
                        textBox.ScrollToEnd();
                    }
                    
                    // 右端に移動後、拡張子の前にカーソルを移動して拡張子以外を選択
                    dispatcher.BeginInvoke(DispatcherPriority.Input, new Action(() =>
                    {
                        // ファイルの場合、拡張子を除いた部分を選択
                        if (!item.IsDirectory && item.Name.Contains('.'))
                        {
                            var lastDotIndex = item.Name.LastIndexOf('.');
                            textBox.Select(0, lastDotIndex);
                        }
                        else
                        {
                            // フォルダーの場合は全選択
                            textBox.SelectAll();
                        }
                    }));
                }));
            }
        }

        /// <summary>
        /// DataGridの列幅に基づいてTextBoxのMaxWidthを更新します
        /// </summary>
        private void UpdateTextBoxMaxWidth(TextBox textBox, DataGrid dataGrid)
        {
            // 名前列（DisplayIndex == 0）を探す
            DataGridColumn? nameColumn = null;
            foreach (DataGridColumn column in dataGrid.Columns)
            {
                if (column.DisplayIndex == 0)
                {
                    nameColumn = column;
                    break;
                }
            }

            if (nameColumn != null)
            {
                // 列幅を取得（ActualWidthまたはWidth）
                double columnWidth = nameColumn.ActualWidth > 0 ? nameColumn.ActualWidth : 
                                    (nameColumn.Width.IsAbsolute ? nameColumn.Width.Value : 
                                     (nameColumn.Width.IsStar ? 350 : 350)); // デフォルト値

                // Imageの幅（20px）+ マージン（4px + 12px = 16px）= 36pxを引く
                double maxWidth = Math.Max(200, columnWidth - 36);
                textBox.MaxWidth = maxWidth;
            }
        }

        private DataGridCell? FindNameCellInRow(DataGridRow row)
        {
            // 最初の列（名前列）のセルを探す
            // DataGridCellsPresenterを探す
            var cellsPresenter = FindVisualChild<DataGridCellsPresenter>(row);
            
            if (cellsPresenter == null)
            {
                // 直接VisualTreeHelperで探す
                for (int i = 0; i < VisualTreeHelper.GetChildrenCount(row); i++)
                {
                    var child = VisualTreeHelper.GetChild(row, i);
                    if (child is DataGridCellsPresenter presenter)
                    {
                        cellsPresenter = presenter;
                        break;
                    }
                }
            }

            if (cellsPresenter == null)
                return null;

            var cellCount = VisualTreeHelper.GetChildrenCount(cellsPresenter);

            // 最初のセル（DisplayIndex == 0）を探す
            for (int j = 0; j < cellCount; j++)
            {
                var child = VisualTreeHelper.GetChild(cellsPresenter, j);
                var cell = child as DataGridCell;
                if (cell != null && cell.Column != null && cell.Column.DisplayIndex == 0)
                {
                    return cell;
                }
            }

            // DisplayIndexで見つからない場合は、最初のセルを返す（フォールバック）
            // 名前列は通常最初の列なので、最初のセルを使用
            if (cellCount > 0)
            {
                var firstChild = VisualTreeHelper.GetChild(cellsPresenter, 0);
                var firstCell = firstChild as DataGridCell;
                if (firstCell != null)
                {
                    return firstCell;
                }
                else
                {
                    // 再帰的にDataGridCellを探す
                    firstCell = FindDataGridCellRecursive(firstChild);
                    if (firstCell != null)
                    {
                        return firstCell;
                    }
                }
            }

            return null;
        }

        /// <summary>
        /// 再帰的にDataGridCellを探す
        /// </summary>
        private DataGridCell? FindDataGridCellRecursive(DependencyObject? parent)
        {
            if (parent == null)
                return null;

            if (parent is DataGridCell cell)
                return cell;

            for (int i = 0; i < VisualTreeHelper.GetChildrenCount(parent); i++)
            {
                var child = VisualTreeHelper.GetChild(parent, i);
                var found = FindDataGridCellRecursive(child);
                if (found != null)
                    return found;
            }

            return null;
        }

        private TextBox? FindTextBoxInCell(DependencyObject? parent)
        {
            if (parent == null)
                return null;

            for (int i = 0; i < VisualTreeHelper.GetChildrenCount(parent); i++)
            {
                var child = VisualTreeHelper.GetChild(parent, i);
                if (child is TextBox textBox)
                {
                    return textBox;
                }
                var found = FindTextBoxInCell(child);
                if (found != null)
                    return found;
            }
            return null;
        }

        /// <summary>
        /// 新規作成したアイテムの名前変更モードを開始します。
        /// 意図：「新しいフォルダ」等で作成した直後に、そのアイテムを選択してインラインリネーム（F2）状態に入る。Details の場合は DataGrid、それ以外は ListView 経由で開始する。
        /// 必要性：作成直後は一覧にまだ反映されていない場合があるため、呼び出し元で Dispatcher 遅延や FileSystemWatcher 待ちをしたうえで呼ぶ。DataGrid/ListView が null の場合はペインから検索する。
        /// </summary>
        /// <param name="itemPath">作成したアイテムのパス</param>
        /// <param name="listView">対象のListView（Detailsの場合はnullでもよい）</param>
        /// <param name="dataGrid">対象のDataGrid（Detailsの場合に使用）</param>
        /// <param name="tab">対象のタブ</param>
        private void StartRenameForNewItem(string itemPath, ListView? listView, DataGrid? dataGrid, ExplorerTab? tab)
        {
            if (tab?.ViewModel == null)
                return;

            // Details表示は DataGrid 経由でリネーム開始（ListView前提だとコンテナが生成されず失敗する）
            if (tab.ViewModel.ViewMode == Models.ViewMode.Details)
            {
                var targetGrid = dataGrid;
                if (targetGrid == null)
                {
                    if (ViewModel.IsSplitPaneEnabled)
                    {
                        var pane = tab == ViewModel.SelectedLeftPaneTab ? 0
                                 : tab == ViewModel.SelectedRightPaneTab ? 2
                                 : ViewModel.ActivePane;
                        targetGrid = pane == 0 ? (_cachedLeftDataGrid ?? FindDataGridInPane(0))
                                   : pane == 2 ? (_cachedRightDataGrid ?? FindDataGridInPane(2))
                                   : (_cachedSinglePaneDataGrid ?? FindDataGridInSinglePane());
                    }
                    else
                    {
                        targetGrid = _cachedSinglePaneDataGrid ?? FindDataGridInSinglePane();
                    }
                }

                if (targetGrid != null)
                {
                    StartRenameForNewItemInDataGrid(itemPath, targetGrid, tab);
                }
                return;
            }

            // Details以外は ListView 経由
            if (listView == null)
            {
                if (ViewModel.IsSplitPaneEnabled)
                {
                    var pane = tab == ViewModel.SelectedLeftPaneTab ? 0
                             : tab == ViewModel.SelectedRightPaneTab ? 2
                             : ViewModel.ActivePane;
                    listView = pane == 0 ? (_cachedLeftListView ?? FindListViewInPane(0))
                           : pane == 2 ? (_cachedRightListView ?? FindListViewInPane(2))
                           : (_cachedSinglePaneListView ?? FindListViewInSinglePane());
                }
                else
                {
                    listView = _cachedSinglePaneListView ?? FindListViewInSinglePane();
                }
            }

            if (listView != null)
            {
                StartRenameForNewItemInListView(itemPath, listView, tab);
            }
        }

        private void StartRenameForNewItemInDataGrid(string itemPath, DataGrid dataGrid, ExplorerTab tab)
        {
            if (tab?.ViewModel == null || dataGrid == null)
                return;

            // FileSystemWatcher で Items が更新されるのを待つ（Refresh を伴わないため）
            var dispatcher = Application.Current?.Dispatcher ?? Dispatcher.CurrentDispatcher;
            var timer = new System.Windows.Threading.DispatcherTimer(DispatcherPriority.Background, dispatcher)
            {
                Interval = TimeSpan.FromMilliseconds(120)
            };

            var remaining = 25; // 約3秒
            timer.Tick += (s, e) =>
            {
                if (remaining-- <= 0)
                {
                    timer.Stop();
                    return;
                }

                // リネーム確定中は待機。リネーム中なら重複開始を避ける
                if (_isCommittingRename)
                    return;
                if (_isRenaming)
                {
                    if (_renamingItem != null &&
                        string.Equals(_renamingItem.FullPath, itemPath, StringComparison.OrdinalIgnoreCase))
                    {
                        timer.Stop();
                    }
                    return;
                }

                var item = tab.ViewModel.Items.FirstOrDefault(i =>
                    string.Equals(i.FullPath, itemPath, StringComparison.OrdinalIgnoreCase));

                if (item == null)
                    return;

                timer.Stop();
                _renameCandidate = false;
                _renameCandidateItem = null;
                _renameCandidateGrid = null;
                CancelDelayedRename();

                try
                {
                    dataGrid.UnselectAll();
                }
                catch { }

                dataGrid.Focus();
                StartRename(dataGrid, item);
            };

            timer.Start();
        }

        /// <summary>
        /// 新規作成したアイテムの名前変更モードを開始します（ListView用）
        /// </summary>
        private void StartRenameForNewItemInListView(string itemPath, ListView listView, ExplorerTab? tab)
        {
            if (tab?.ViewModel == null || listView == null)
                return;

            var dispatcher = Application.Current?.Dispatcher ?? Dispatcher.CurrentDispatcher;
            var timer = new System.Windows.Threading.DispatcherTimer(DispatcherPriority.Background, dispatcher)
            {
                Interval = TimeSpan.FromMilliseconds(120)
            };

            var remaining = 25; // 約3秒
            timer.Tick += (s, e) =>
            {
                if (remaining-- <= 0)
                {
                    timer.Stop();
                    return;
                }

                // リネーム確定中は待機。リネーム中なら重複開始を避ける
                if (_isCommittingRename)
                    return;
                if (_isRenaming)
                {
                    if (_renamingItem != null &&
                        string.Equals(_renamingItem.FullPath, itemPath, StringComparison.OrdinalIgnoreCase))
                    {
                        timer.Stop();
                    }
                    return;
                }

                var item = tab.ViewModel.Items.FirstOrDefault(i =>
                    string.Equals(i.FullPath, itemPath, StringComparison.OrdinalIgnoreCase));

                if (item == null)
                    return;

                // まず選択とスクロールでコンテナ生成を促す
                listView.Focus();
                try { listView.UnselectAll(); } catch { }

                tab.ViewModel.SelectedItem = item;
                if (!Equals(listView.SelectedItem, item))
                    listView.SelectedItem = item;

                listView.ScrollIntoView(item);
                listView.UpdateLayout();

                var listViewItem = listView.ItemContainerGenerator.ContainerFromItem(item) as ListViewItem;
                if (listViewItem == null)
                    return; // 次Tickで再試行

                timer.Stop();
                _renameCandidate = false;
                _renameCandidateItem = null;
                _renameCandidateGrid = null;
                CancelDelayedRename();

                listViewItem.Focus();
                StartRenameForItem(listViewItem, item, tab);
            };

            timer.Start();
        }

        /// <summary>
        /// 指定されたアイテムのリネームを開始します
        /// </summary>
        /// <param name="listViewItem">リネーム対象のListViewItem</param>
        /// <param name="item">リネーム対象のFileSystemItem</param>
        /// <param name="tab">リネーム対象のタブ（nullの場合はアクティブなタブを使用）</param>
        private void StartRenameForItem(ListViewItem listViewItem, FileSystemItem item, ExplorerTab? tab = null)
        {
            if (item.IsNetworkResource) return;
            if (_isRenaming)
                return;

            // TextBlockとTextBoxを検索
            var textBlock = FindVisualChild<TextBlock>(listViewItem, "FileNameTextBlock");
            var textBox = FindVisualChild<TextBox>(listViewItem, "FileNameTextBox");

            if (textBlock == null || textBox == null)
                return;

            // リネーム開始前のアクティブペーンは、StartRenameで既に記録済み

            _isRenaming = true;
            _renameStartedTime = DateTime.Now; // リネーム開始時刻を記録
            _renamingItem = item;
            _originalItemName = item.Name; // リネーム開始時の元の名前を保存
            _originalFullPath = item.FullPath; // リネーム開始時の元のフルパスを保存
            // ログ出力は不要
            _renameTextBox = textBox;
            _renameTextBlock = textBlock;
            _renamingListViewItem = listViewItem;
            _renamingTab = tab ?? GetActiveTab();

            // TextBlockを非表示にし、TextBoxを表示
            textBlock.Visibility = Visibility.Collapsed;
            textBox.Visibility = Visibility.Visible;
            textBox.Text = item.Name;

            // まず右端に移動してスクロール
            textBox.Focus();
            textBox.CaretIndex = textBox.Text.Length;
            
            // 右端が見えるようにスクロール
            var dispatcher = Application.Current?.Dispatcher;
            if (dispatcher != null)
            {
                dispatcher.BeginInvoke(DispatcherPriority.Input, new Action(() =>
                {
                    // TextBox内のScrollViewerを取得して右端までスクロール
                    var scrollViewer = GetScrollViewer(textBox);
                    if (scrollViewer != null)
                    {
                        // 右端までスクロール（大きなオフセット値を設定）
                        scrollViewer.ScrollToHorizontalOffset(scrollViewer.ExtentWidth);
                    }
                    else
                    {
                        // ScrollViewerが見つからない場合は、ScrollToEnd()を試す
                        textBox.ScrollToEnd();
                    }
                    
                    // 右端に移動後、拡張子の前にカーソルを移動して拡張子以外を選択
                    dispatcher.BeginInvoke(DispatcherPriority.Input, new Action(() =>
                    {
                        // ファイルの場合、拡張子を除いた部分を選択
                        if (!item.IsDirectory && item.Name.Contains('.'))
                        {
                            var lastDotIndex = item.Name.LastIndexOf('.');
                            textBox.Select(0, lastDotIndex);
                        }
                        else
                        {
                            // フォルダーの場合は全選択
                            textBox.SelectAll();
                        }
                    }));
                }));
            }

            // イベントハンドラーを追加
            // DataGridの編集モードでは、PreviewKeyDownだけで処理する（KeyDownは削除して重複実行を防ぐ）
            textBox.PreviewKeyDown += RenameTextBox_PreviewKeyDown;
            textBox.LostFocus += RenameTextBox_LostFocus;
        }

        /// <summary>
        /// リネームを確定します
        /// </summary>
        private async void CommitRename()
        {
            // 既に処理中の場合は、重複実行を防ぐ
            if (_isCommittingRename || !_isRenaming || _renamingItem == null || _renameTextBox == null)
                return;

            // 処理中フラグを設定して、重複実行を防ぐ
            _isCommittingRename = true;
            _isRenaming = false;
            CancelDelayedRename();
            _renameCandidate = false;
            _renameCandidateItem = null;
            _renameCandidateGrid = null;

            try
            {
                // DataGridの編集モードでは、NameプロパティとFullPathが既に更新されている可能性があるため、
                // リネーム開始時に保存した元の名前とフルパスを使用する
                var oldName = _originalItemName ?? _renamingItem.Name;
                var oldPath = _originalFullPath ?? _renamingItem.FullPath; // 保存した元のフルパスを使用
                var isDirectory = _renamingItem.IsDirectory;
                var renamingTab = _renamingTab;

                // リネームを開始したペインを記録
                var originalActivePane = ViewModel.ActivePane;

                // TextBoxの値から新しい名前を取得
                // DataGridの編集モードでは DataGrid_CellEditEnding で処理されるため、
                // ここではListViewの場合のみ処理される
                var newName = _renameTextBox?.Text?.Trim() ?? string.Empty;

                // 名前が変更されていない場合はキャンセル
                if (string.IsNullOrWhiteSpace(newName) || newName == oldName)
                {
                    CancelRename();
                    return;
                }

                // リネーム開始前のアクティブペーンを保存
                var paneToRestore = _activePaneBeforeRename;
                var shouldMaintainPane = ViewModel.IsSplitPaneEnabled && (paneToRestore == 0 || paneToRestore == 2);

                // ViewModelのRenameItemCommandを実行して実際のファイルシステムのリネームを行う
                if (renamingTab?.ViewModel != null)
                {
                    try
                    {
                        // 新しいパスを計算
                        var directory = System.IO.Path.GetDirectoryName(oldPath);
                        if (directory == null)
                        {
                            await ShowRenameErrorMessageAsync(LocalizationHelper.GetString("RenameFailed"));
                            CancelRename();
                            return;
                        }

                        var newPath = System.IO.Path.Combine(directory, newName);

                        // oldPathが実際に存在するか確認
                        bool oldPathExists = isDirectory ? System.IO.Directory.Exists(oldPath) : System.IO.File.Exists(oldPath);

                        if (!oldPathExists)
                        {
                            await ShowRenameErrorMessageAsync(LocalizationHelper.GetString("RenameFailed"));
                            CancelRename();
                            return;
                        }

                        // リネーム処理開始を通知（FileSystemWatcherの更新を一時的に無効化）
                        renamingTab.ViewModel.BeginRename();

                        bool renameSuccess = false;
                        try
                        {
                            // FileSystemServiceを使用してリネーム処理を実行
                            var fileSystemService = App.Services.GetService(typeof(FileSystemService)) as FileSystemService;
                            if (fileSystemService != null)
                            {
                                var renameOperation = RenameOperation.FromPending(oldPath, newPath, isDirectory, fileSystemService);
                                renameSuccess = fileSystemService.RenameItem(oldPath, newName);
                                
                                if (renameSuccess)
                                {
                                    // Undo/Redo操作を記録
                                    var undoRedoService = App.Services.GetService(typeof(UndoRedoService)) as UndoRedoService;
                                    if (undoRedoService != null)
                                    {
                                        undoRedoService.AddOperation(renameOperation);
                                    }
                                }
                            }

                            if (!renameSuccess)
                            {
                                // エラーメッセージを表示
                                await ShowRenameErrorMessageAsync(LocalizationHelper.GetString("RenameFailed"));
                                
                                // エラーが発生した場合は、TextBoxの値を元の名前に戻す
                                if (_renameTextBox != null && _originalItemName != null)
                                {
                                    _renameTextBox.Text = _originalItemName;
                                }

                                // アイテムの表示も元に戻す
                                if (_renamingItem != null && _originalItemName != null)
                                {
                                    _renamingItem.Name = _originalItemName;
                                    renamingTab.ViewModel.RefreshItemView();
                                }

                                CancelRename();
                                return;
                            }
                        }
                        finally
                        {
                            // リネーム処理終了を通知（成功時もエラー時も必ず呼ぶ）
                            renamingTab.ViewModel.EndRename();
                        }

                        FileSystemItem? itemForFocus = null;
                        if (renameSuccess)
                        {
                            // リネームされたアイテムだけを更新（全体のリフレッシュを避けてチラつきを防ぐ）
                            // _originalFullPathを使用してItemsコレクションから検索して更新する
                            var updatedItem = renamingTab.ViewModel.UpdateRenamedItem(oldPath, newPath);

                            // 更新されたアイテムがあれば、_renamingItemを更新（フォーカス設定のため）
                            if (updatedItem != null)
                            {
                                _renamingItem = updatedItem;
                                itemForFocus = updatedItem;  // Dispatcherクロージャ用に退避（EndRenameでクリアされるため）
                            }

                            // フォルダーの名前を変更した場合、他のタブのパスを先に更新（パス更新を優先）
                            if (isDirectory)
                            {
                                ViewModel.UpdateTabPathsAfterRename(oldPath, newPath, renamingTab);
                            }

                            // UIの更新（リネームUIを終了）
                            // リネームが成功した場合は、DataGridの編集をキャンセルしない
                            EndRename(success: true);
                        }
                        else
                        {
                            // リネームが失敗した場合
                            EndRename(success: false);
                        }

                        // リネームを開始したタブをリフレッシュ（アクティブペーンを保持）
                        // パス更新の後に実行して、バックスペースの反応を改善
                        var tabToRefresh = renamingTab;
                        // Dispatcher.BeginInvokeの戻り値は明示的に無視（警告を抑制）
                        _ = Dispatcher.BeginInvoke(new Action(() =>
                        {
                            // RefreshCommandの実行前後でアクティブペーンを保持
                            if (shouldMaintainPane)
                            {
                                ViewModel.ActivePane = paneToRestore;
                            }

                            //tabToRefresh.ViewModel.RefreshCommand.Execute(null);

                            // RefreshCommandの実行後、再度アクティブペーンとフォーカスを設定
                            if (shouldMaintainPane)
                            {
                                ViewModel.ActivePane = paneToRestore;
                                // Details表示の場合はDataGridのDataGridCellにフォーカス、それ以外はListViewにフォーカス
                                var viewMode = tabToRefresh?.ViewModel?.ViewMode ?? Models.ViewMode.Details;
                                if (viewMode == Models.ViewMode.Details)
                                {
                                    var dataGrid = FindDataGridInPane(paneToRestore);
                                    if (dataGrid != null && itemForFocus != null)
                                    {
                                        RestoreRenameItemFocus(dataGrid, itemForFocus);
                                    }
                                    else if (dataGrid != null)
                                    {
                                        dataGrid.Focus();
                                    }
                                }
                                else
                                {
                                    var listView = FindListViewInPane(paneToRestore);
                                    listView?.Focus();
                                }
                            }
                        }), DispatcherPriority.Loaded);
                    }
                    catch (Exception ex)
                    {
                        await ShowRenameErrorMessageAsync(LocalizationHelper.GetString("RenameFailedWithError", new object[] { ex.Message }));
                        // エラーが発生した場合は、TextBoxの値を元の名前に戻す
                        if (_renameTextBox != null && _originalItemName != null)
                        {
                            _renameTextBox.Text = _originalItemName;
                        }
                        // リネームをキャンセル
                        CancelRename();
                    }
                }
                else
                {
                    // ViewModelが取得できない場合は、リネームをキャンセル
                    CancelRename();
                }
            }
            catch (Exception ex)
            {
                await ShowRenameErrorMessageAsync($"リネーム中にエラーが発生しました: {ex.Message}");
                CancelRename();
            }
            finally
            {
                // 処理中フラグをリセット
                _isCommittingRename = false;
            }
        }

        /// <summary>
        /// リネームエラーメッセージを表示します
        /// </summary>
        /// <param name="message">表示するメッセージ</param>
        /// <returns>メッセージボックスの結果</returns>
        private async Task<Wpf.Ui.Controls.MessageBoxResult> ShowRenameErrorMessageAsync(string message)
        {
            var messageBox = new Wpf.Ui.Controls.MessageBox
            {
                Title = LocalizationHelper.GetString("RenameTitle", "名前の変更"),
                Content = message,
                CloseButtonText = "OK",
                Owner = Window.GetWindow(this)
            };
            return await messageBox.ShowCenteredAsync();
        }

        /// <summary>
        /// DataGridにCellEditEndingイベントハンドラーを登録します
        /// </summary>
        private readonly HashSet<DataGrid> _registeredDataGridsForCellEditEnding = new();
        
        private void RegisterDataGridCellEditEndingHandler(DataGrid dataGrid)
        {
            if (dataGrid == null || _registeredDataGridsForCellEditEnding.Contains(dataGrid))
                return;
            
            dataGrid.CellEditEnding += DataGrid_CellEditEnding;
            _registeredDataGridsForCellEditEnding.Add(dataGrid);
        }
        
        /// <summary>
        /// DataGridのセル編集が終了したときに呼び出されます
        /// </summary>
        private async void DataGrid_CellEditEnding(object? sender, DataGridCellEditEndingEventArgs e)
        {
            // キャンセルされた場合は何もしない
            if (e.EditAction == DataGridEditAction.Cancel)
            {
                // 元の名前とフルパスをクリア
                _originalItemName = null;
                _originalFullPath = null;
                _renamingItem = null;
                _renamingTab = null;
                return;
            }
            
            // 元の名前とフルパスが設定されていない場合は何もしない
            if (_originalItemName == null || _originalFullPath == null || _renamingItem == null)
                return;
            
            // 既に処理中の場合は何もしない
            if (_isCommittingRename)
                return;
            
            // 処理中フラグを設定
            _isCommittingRename = true;
            
            try
            {
                // 編集中のTextBoxから新しい名前を取得
                string newName = string.Empty;
                if (e.EditingElement is TextBox textBox)
                {
                    newName = textBox.Text?.Trim() ?? string.Empty;
                }
                else if (e.EditingElement is ContentPresenter cp)
                {
                    var tb = VirtualTreeUtil.FindDescendant<TextBox>(cp);
                    if (tb != null)
                    {
                        newName = tb.Text?.Trim() ?? string.Empty;
                    }
                }
                
                var oldName = _originalItemName;
                var oldPath = _originalFullPath;
                var isDirectory = _renamingItem.IsDirectory;
                var renamingTab = _renamingTab;
                
                // 名前が変更されていない場合は何もしない
                if (string.IsNullOrWhiteSpace(newName) || newName == oldName)
                {
                    return;
                }
                
                // 実際のファイルシステムのリネームを実行
                if (renamingTab?.ViewModel != null)
                {
                    var directory = System.IO.Path.GetDirectoryName(oldPath);
                    if (directory == null)
                    {
                        await ShowRenameErrorMessageAsync(LocalizationHelper.GetString("RenameFailed"));
                        return;
                    }
                    
                    var newPath = System.IO.Path.Combine(directory, newName);
                    
                    // oldPathが実際に存在するか確認
                    bool oldPathExists = isDirectory ? System.IO.Directory.Exists(oldPath) : System.IO.File.Exists(oldPath);
                    
                    if (!oldPathExists)
                    {
                        await ShowRenameErrorMessageAsync(LocalizationHelper.GetString("RenameFailed"));
                        return;
                    }
                    
                    // FileSystemServiceを直接使用してリネーム処理を実行
                    var fileSystemService = App.Services.GetService(typeof(FileSystemService)) as FileSystemService;
                    if (fileSystemService != null)
                    {
                        var renameOperation = RenameOperation.FromPending(oldPath, newPath, isDirectory, fileSystemService);
                        bool renameSuccess = fileSystemService.RenameItem(oldPath, newName);
                        
                        if (renameSuccess)
                        {
                            // Undo/Redo操作を記録
                            var undoRedoService = App.Services.GetService(typeof(UndoRedoService)) as UndoRedoService;
                            if (undoRedoService != null)
                            {
                                undoRedoService.AddOperation(renameOperation);
                            }
                            
                            // リネームされたアイテムだけを更新
                            renamingTab.ViewModel.UpdateRenamedItem(oldPath, newPath);
                            
                            // フォルダーの名前を変更した場合、他のタブのパスを更新
                            if (isDirectory)
                            {
                                ViewModel.UpdateTabPathsAfterRename(oldPath, newPath, renamingTab);
                            }
                        }
                        else
                        {
                            _ = await ShowRenameErrorMessageAsync(LocalizationHelper.GetString("RenameFailed"));
                            _renamingItem.Name = oldName;
                            renamingTab.ViewModel.RefreshItemView();
                            // リネーム失敗時もDataGridCellにフォーカスを戻す
                            if (sender is DataGrid dg && _renamingItem != null)
                            {
                                var item = _renamingItem;
                                await Dispatcher.BeginInvoke(new Action(() =>
                                {
                                    RestoreRenameItemFocus(dg, item);
                                }), DispatcherPriority.Send);
                            }
                        }
                    }
                }
            }
            finally
            {
                // 元の名前とフルパスをクリア
                _originalItemName = null;
                _originalFullPath = null;
                _renamingItem = null;
                _renamingTab = null;
                _isCommittingRename = false;
            }
        }

        /// <summary>
        /// リネームをキャンセルします
        /// </summary>
        private void CancelRename()
        {
            // LostFocusイベントが発生してCommitRename()が呼ばれるのを防ぐため、
            // 先に_isRenamingと_isCommittingRenameを設定し、イベントハンドラーを解除する
            _isRenaming = false;
            _isCommittingRename = true; // CommitRename()が実行されないようにする
            CancelDelayedRename();
            _renameCandidate = false;
            _renameCandidateItem = null;
            _renameCandidateGrid = null;
            
            if (_renameTextBox != null)
            {
                _renameTextBox.LostFocus -= RenameTextBox_LostFocus;
            }
            
            EndRename();
            
            // EndRename()の最後で_isCommittingRenameをリセットする必要があるが、
            // EndRename()ではリセットしていないため、ここでリセットする
            _isCommittingRename = false;
        }

        /// <summary>
        /// リネームモードを終了します
        /// </summary>
        /// <param name="success">リネームが成功した場合はtrue、キャンセルされた場合はfalse</param>
        private void EndRename(bool success = false)
        {
            // リネームがキャンセルされた場合、元の名前に戻す（ListViewの場合のみ必要）
            // DataGridの場合は、CancelEdit()が自動的に処理するため不要
            if (!success && _renamingItem != null && _originalItemName != null && _renamingListViewItem != null)
            {
                _renamingItem.Name = _originalItemName;
                // CollectionViewSourceのViewをリフレッシュして、ソート順序を更新
                if (_renamingTab?.ViewModel != null)
                {
                    _renamingTab.ViewModel.RefreshItemView();
                }
            }

            // DataGridの編集モードを終了
            if (_renamingDataGridRow != null)
            {
                var paneToUse = _activePaneBeforeRename >= 0 ? _activePaneBeforeRename : ViewModel.ActivePane;
                var isSinglePane = _activePaneBeforeRename < 0;  // 退避（EndRename末尾でクリアされるため）
                var item = _renamingItem;            // ★ここで退避（null になる前に掴む）

                Dispatcher.BeginInvoke(new Action(() =>
                {
                    // 単一ペインの場合はFindDataGridInSinglePaneを使用
                    DataGrid? dataGrid = isSinglePane
                        ? FindDataGridInSinglePane()
                        : FindDataGridInPane(paneToUse);

                    if (dataGrid != null)
                    {
                        // 編集モードを明示的に終了（EnterでHandledしたためDataGridは自発的にコミットしない）
                        CommitEditIfOpen(dataGrid);
                        dataGrid.Focus();
                        // リネーム対象にフォーカスを当てる
                        if (item != null)
                        {
                            RestoreRenameItemFocus(dataGrid, item);
                        }
                    }
                }), DispatcherPriority.Send);  // Sendで最優先実行
            }

            if (_renameTextBox != null)
            {
                _renameTextBox.PreviewKeyDown -= RenameTextBox_PreviewKeyDown;
                _renameTextBox.LostFocus -= RenameTextBox_LostFocus;
                
                // ListViewItem用の処理（DataGridの場合は編集モードが終了しているので不要）
                if (_renamingListViewItem != null)
                {
                    _renameTextBox.Visibility = Visibility.Collapsed;

                    // ZIndexをリセット
                    var parent = VisualTreeHelper.GetParent(_renameTextBox) as FrameworkElement;
                    if (parent != null)
                    {
                        Panel.SetZIndex(parent, 0);
                    }
                }
            }

            if (_renameTextBlock != null)
            {
                _renameTextBlock.Visibility = Visibility.Visible;
            }

            _isRenaming = false;
            _renamingItem = null;
            _originalItemName = null; // 元の名前をクリア
            _originalFullPath = null; // 元のフルパスをクリア
            _renameTextBox = null;
            _renameTextBlock = null;
            _renamingListViewItem = null;
            _renamingDataGridRow = null;
            _renamingTab = null;
            _activePaneBeforeRename = -1;

            // リネーム完了時刻を記録（直後のダブルクリック誤動作防止）
            _renameCompletedTime = DateTime.Now;
        }

        /// <summary>
        /// リネーム対象にフォーカスを当てます
        /// </summary>
        /// <param name="dataGrid"></param>
        private void RestoreRenameItemFocus(DataGrid dataGrid, FileSystemItem renamingItem)
        {
            // リネームされたアイテムの行を見つける
            var row = dataGrid.ItemContainerGenerator.ContainerFromItem(renamingItem) as DataGridRow;
            if (row != null)
            {
                // 行を選択状態にして、キーボードナビゲーションを有効にする
                row.IsSelected = true;

                // 名前列（最初の列）を取得
                DataGridColumn? nameColumn = null;
                foreach (DataGridColumn column in dataGrid.Columns)
                {
                    if (column.DisplayIndex == 0)
                    {
                        nameColumn = column;
                        break;
                    }
                }

                if (nameColumn != null)
                {
                    // CurrentCellを設定して、キーボードナビゲーションを有効にする（編集モードに入らない）
                    var cellInfo = new DataGridCellInfo(renamingItem, nameColumn);
                    dataGrid.CurrentCell = cellInfo;
                }

                // DataGridにフォーカスを当てる（キーボードナビゲーションのため）
                dataGrid.Focus();

                // 名前列のセルを見つけてフォーカスを当てる（確実にフォーカスを当てるため）
                var nameCell = FindNameCellInRow(row);
                if (nameCell != null)
                {
                    // セルにフォーカスを当てる（編集モードに入らないようにする）
                    nameCell.Focusable = true;
                    nameCell.Focus();
                }
            }
            else
            {
                // 行が見つからない場合は、DataGridにフォーカスを当てる
                dataGrid.Focus();
            }
        }

        /// <summary>
        /// リネームTextBoxでキーが押されたときのハンドラー
        /// </summary>
        private void RenameTextBox_PreviewKeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.Enter)
            {
                // DataGridのリネームTextBoxなら、常にDataGridコミット経路を優先する
                if (sender is TextBox tb && string.Equals(tb.Name, "FileNameTextBox", StringComparison.Ordinal))
                {
                    var grid = VirtualTreeUtil.FindAncestor<DataGrid>(tb) ?? GetFocusedDataGrid();
                    if (grid != null)
                    {
                        CommitEditIfOpen(grid);
                        if (grid.CurrentCell.Item is FileSystemItem currentItem)
                        {
                            RestoreRenameItemFocus(grid, currentItem);
                        }
                        else
                        {
                            grid.Focus();
                            Keyboard.Focus(grid);
                        }
                    }

                    e.Handled = true;
                    return;
                }

                CommitRename();
                e.Handled = true;
            }
            else if (e.Key == Key.Escape)
            {
                // LostFocusイベントが非同期で処理されてCommitRename()が呼ばれるのを防ぐため、
                // 先に_isRenamingをfalseに設定する（CancelRename()内でも設定しているが、ここで先に設定することで確実に防ぐ）
                _isRenaming = false;
                CancelRename();
                e.Handled = true;
            }
        }

        /// <summary>
        /// DataGridCellがクリックされたときのハンドラー（リネーム確定用）
        /// </summary>
        private void DataGridCell_PreviewMouseLeftButtonDown(object sender, MouseButtonEventArgs e)
        {
            if (_isRenaming && TryCommitRenameFromClick(e.OriginalSource as DependencyObject))
            {
                e.Handled = true;
                return;
            }

            // DataGridCellのクリックイベントをDataGridRowに委譲して、行全体のクリックを処理できるようにする
            if (sender is DataGridCell dataGridCell)
            {
                var dataGridRow = VirtualTreeUtil.FindAncestor<DataGridRow>(dataGridCell);
                if (dataGridRow != null)
                {
                    // DataGridRowのイベントハンドラーを呼び出す
                    ListViewItem_PreviewMouseLeftButtonDown(dataGridRow, e);
                }
            }

            // DataGridのEditModeは標準的な動作（F2キーまたはセルのダブルクリック）に任せる
            // シングルクリックで編集モードに入る処理は削除（タイマーが不要になる）
        }

        /// <summary>
        /// 検索TextBoxでテキストが変更されたときのハンドラー
        /// </summary>
        private void SearchTextBox_TextChanged(object sender, TextChangedEventArgs e)
        {
            // ViewModelのSearchTextプロパティがTwoWayバインディングで自動的に更新されるため、
            // ここでは特に処理は不要（フィルターはViewModelで自動的に適用される）
        }

        /// <summary>
        /// 検索TextBoxでキーが押されたときのハンドラー
        /// </summary>
        private void SearchTextBox_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.Escape)
            {
                // Escapeキーで検索をクリア
                ExplorerTab? targetTab = null;

                if (ViewModel.IsSplitPaneEnabled)
                {
                    targetTab = ViewModel.ActivePane == 0 ? ViewModel.SelectedLeftPaneTab : ViewModel.SelectedRightPaneTab;
                }
                else
                {
                    targetTab = ViewModel.SelectedTab;
                }

                if (targetTab != null)
                {
                    targetTab.ViewModel.ClearSearchCommand.Execute(null);
                }

                e.Handled = true;
            }
            else if (e.Key == Key.Enter)
            {
                // Enterキーで最初の検索結果にフォーカスを移動
                ExplorerTab? targetTab = null;

                if (ViewModel.IsSplitPaneEnabled)
                {
                    targetTab = ViewModel.ActivePane == 0 ? ViewModel.SelectedLeftPaneTab : ViewModel.SelectedRightPaneTab;
                }
                else
                {
                    targetTab = ViewModel.SelectedTab;
                }

                if (targetTab != null && targetTab.ViewModel.FilteredItemsView != null)
                {
                    var firstItem = targetTab.ViewModel.FilteredItemsView.Cast<FileSystemItem>().FirstOrDefault();
                    if (firstItem != null)
                    {
                        targetTab.ViewModel.SelectedItem = firstItem;
                        
                        // ListViewにフォーカスを移動
                        Dispatcher.BeginInvoke(new Action(() =>
                        {
                            var listView = FindListViewForTab(targetTab);
                            if (listView != null)
                            {
                                listView.Focus();
                                if (listView.ItemContainerGenerator.ContainerFromItem(firstItem) is ListViewItem listViewItem)
                                {
                                    listViewItem.Focus();
                                }
                            }
                        }), DispatcherPriority.Loaded);
                    }
                }

                e.Handled = true;
            }
        }

        /// <summary>
        /// 指定されたタブに対応するListViewを取得します
        /// </summary>
        private ListView? FindListViewForTab(ExplorerTab tab)
        {
            // 分割ペインモードの場合
            if (ViewModel.IsSplitPaneEnabled)
            {
                var activePane = ViewModel.ActivePane;
                if (activePane == 0)
                {
                    // 左ペイン
                    if (_cachedLeftListView == null)
                    {
                        _cachedLeftListView = FindVisualChild<ListView>(this);
                    }
                    return _cachedLeftListView;
                }
                else
                {
                    // 右ペイン
                    if (_cachedRightListView == null)
                    {
                        _cachedRightListView = FindVisualChild<ListView>(this);
                    }
                    return _cachedRightListView;
                }
            }
            else
            {
                // 通常モード
                if (_cachedSinglePaneListView == null)
                {
                    _cachedSinglePaneListView = FindVisualChild<ListView>(this);
                }
                return _cachedSinglePaneListView;
            }
        }

        /// <summary>
        /// ビジュアルツリーから指定された型の子要素を検索します
        /// </summary>
        private static T? FindVisualChild<T>(DependencyObject parent) where T : DependencyObject
        {
            for (int i = 0; i < VisualTreeHelper.GetChildrenCount(parent); i++)
            {
                var child = VisualTreeHelper.GetChild(parent, i);
                if (child is T t)
                {
                    return t;
                }
                var childOfChild = FindVisualChild<T>(child);
                if (childOfChild != null)
                {
                    return childOfChild;
                }
            }
            return null;
        }

        /// <summary>
        /// リネームTextBoxがフォーカスを失ったときのハンドラー
        /// </summary>
        private void RenameTextBox_LostFocus(object sender, RoutedEventArgs e)
        {
            // 少し遅延させて、別の操作（例：エラーダイアログ）によるフォーカス喪失を処理
            Dispatcher.BeginInvoke(new Action(() =>
            {
                // DataGrid編集中は DataGridEditGuardBehavior 側の LostFocus 制御に任せる
                if (_renamingDataGridRow != null)
                {
                    return;
                }

                // CancelRename()が呼ばれた場合は、_isRenamingがfalseになっているため、ここでチェック
                // また、_isCommittingRenameがtrueの場合は、既にCommitRename()が実行中なので、重複実行を防ぐ
                if (_isRenaming && !_isCommittingRename && _renameTextBox != null && !_renameTextBox.IsFocused)
                {
                    // リネーム開始から短い時間（300ms）以内のフォーカス喪失は無視
                    // これは、クリックで編集モードに入った直後の予期しないフォーカス喪失を防ぐため
                    var timeSinceStart = (DateTime.Now - _renameStartedTime).TotalMilliseconds;
                    if (timeSinceStart > 300)
                    {
                        CommitRename();
                    }
                }
            }), DispatcherPriority.Background);
        }

        #endregion

        #region ヘルパーメソッド

        /// <summary>
        /// ビジュアルツリーを再帰的に走査して、指定された型の子要素をすべて見つけます
        /// </summary>
        /// <typeparam name="T">検索する型</typeparam>
        /// <param name="parent">親要素</param>
        /// <param name="results">結果を格納するリスト</param>
        private void FindVisualChildrenRecursive<T>(DependencyObject parent, List<T> results) where T : DependencyObject
        {
            if (parent == null)
                return;

            for (int i = 0; i < VisualTreeHelper.GetChildrenCount(parent); i++)
            {
                var child = VisualTreeHelper.GetChild(parent, i);
                if (child is T t)
                {
                    results.Add(t);
                }
                FindVisualChildrenRecursive(child, results);
            }
        }

        /// <summary>
        /// 指定された名前の子要素を検索します
        /// </summary>
        private T? FindVisualChild<T>(DependencyObject parent, string name) where T : FrameworkElement
        {
            if (parent == null)
                return null;

            for (int i = 0; i < VisualTreeHelper.GetChildrenCount(parent); i++)
            {
                var child = VisualTreeHelper.GetChild(parent, i);
                if (child is T typedChild && typedChild.Name == name)
                {
                    return typedChild;
                }

                var result = FindVisualChild<T>(child, name);
                if (result != null)
                    return result;
            }

            return null;
        }

        /// <summary>
        /// ファイル仕分けダイアログを表示します（パフォーマンス改善版）
        /// </summary>
        /// <param name="sourceFilePath">移動するファイルのパス</param>
        private async void ShowFileSortDialog(string sourceFilePath)
        {
            try
            {
                // 移動前にアクティブなタブとペインを保存（移動後にフォーカスを戻すため）
                ExplorerTab? activeTabBeforeMove = null;
                int activePaneBeforeMove = ViewModel.ActivePane;
                
                if (ViewModel.IsSplitPaneEnabled)
                {
                    // 分割ペインモードの場合、ActivePaneに基づいてタブを取得
                    if (ViewModel.ActivePane == 0)
                    {
                        activeTabBeforeMove = ViewModel.SelectedLeftPaneTab;
                    }
                    else if (ViewModel.ActivePane == 2)
                    {
                        activeTabBeforeMove = ViewModel.SelectedRightPaneTab;
                    }
                }
                else
                {
                    activeTabBeforeMove = ViewModel.SelectedTab;
                }

                // サービスを取得
                var fileSystemService = App.Services.GetService(typeof(FileSystemService)) as FileSystemService;
                var favoriteService = App.Services.GetService(typeof(FavoriteService)) as FavoriteService;

                if (fileSystemService == null)
                    return;

                // ViewModelを作成
                var viewModel = new FileSortDialogViewModel(fileSystemService, favoriteService)
                {
                    SourceFilePath = sourceFilePath
                };

                // データが読み込まれているか確認
                if (viewModel.SortFolders.Count == 0)
                {
                    var messageWindow = Application.Current.MainWindow;
                    if (messageWindow != null)
                    {
                        var messageBox = new MessageBox
                        {
                            Title = LocalizationHelper.GetString("Information", "情報"),
                            Content = LocalizationHelper.GetString("SortFoldersNotFound", "仕分け候補フォルダーが見つかりませんでした。"),
                            PrimaryButtonText = LocalizationHelper.GetString("OK", "OK"),
                            Owner = messageWindow
                        };
                        await messageBox.ShowCenteredAsync();
                    }
                    return;
                }

                // メインウィンドウを取得
                var mainWindow = Application.Current.MainWindow;
                if (mainWindow == null)
                    return;

                // シンプルなPopupコンテンツを作成（パフォーマンス最適化）
                var border = new Border
                {
                    Background = new SolidColorBrush(Color.FromRgb(255, 255, 255)),
                    BorderBrush = new SolidColorBrush(Color.FromRgb(200, 200, 200)),
                    BorderThickness = new Thickness(1),
                    CornerRadius = new CornerRadius(4),
                    Padding = new Thickness(15),
                    Effect = new System.Windows.Media.Effects.DropShadowEffect
                    {
                        Color = System.Windows.Media.Colors.Black,
                        Direction = 315,
                        ShadowDepth = 5,
                        Opacity = 0.3,
                        BlurRadius = 10
                    },
                    Width = 450,
                    MaxHeight = 500
                };

                var grid = new System.Windows.Controls.Grid();
                grid.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
                grid.RowDefinitions.Add(new RowDefinition { Height = new GridLength(1, GridUnitType.Star) });
                grid.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });

                // タイトル
                var title = new TextBlock
                {
                    Text = LocalizationHelper.GetString("SortFiles", "ファイルを仕分け"),
                    FontSize = 18,
                    FontWeight = FontWeights.Bold,
                    Margin = new Thickness(0, 0, 0, 15)
                };
                Grid.SetRow(title, 0);
                grid.Children.Add(title);

                // シンプルなListBoxを使用（ListViewより軽量）
                var listBox = new ListBox
                {
                    Margin = new Thickness(0, 0, 0, 15),
                    MinHeight = 250,
                    MaxHeight = 350,
                    Focusable = true
                };
                listBox.SetBinding(ListBox.ItemsSourceProperty,
                    new Binding("SortFolders") { Source = viewModel });
                listBox.SetBinding(ListBox.SelectedItemProperty,
                    new Binding("SelectedFolder") { Source = viewModel, Mode = BindingMode.TwoWay });

                // シンプルなItemTemplate（パフォーマンス最適化）
                var itemTemplate = new DataTemplate(typeof(SortFolderItem));
                var stackPanel = new FrameworkElementFactory(typeof(StackPanel));
                stackPanel.SetValue(StackPanel.OrientationProperty, Orientation.Vertical);
                stackPanel.SetValue(StackPanel.MarginProperty, new Thickness(8, 4, 8, 4));

                var nameBlock = new FrameworkElementFactory(typeof(TextBlock));
                nameBlock.SetBinding(TextBlock.TextProperty, new Binding("Name"));
                nameBlock.SetValue(TextBlock.FontWeightProperty, FontWeights.Bold);
                nameBlock.SetValue(TextBlock.FontSizeProperty, 14.0);

                var pathBlock = new FrameworkElementFactory(typeof(TextBlock));
                pathBlock.SetBinding(TextBlock.TextProperty, new Binding("Path"));
                pathBlock.SetValue(TextBlock.FontSizeProperty, 11.0);

                stackPanel.AppendChild(nameBlock);
                stackPanel.AppendChild(pathBlock);
                itemTemplate.VisualTree = stackPanel;
                listBox.ItemTemplate = itemTemplate;

                Grid.SetRow(listBox, 1);
                grid.Children.Add(listBox);

                // ボタン
                var buttonPanel = new StackPanel
                {
                    Orientation = Orientation.Horizontal,
                    HorizontalAlignment = HorizontalAlignment.Right
                };

                var moveButton = new System.Windows.Controls.Button
                {
                    Content = LocalizationHelper.GetString("Move", "移動"),
                    Margin = new Thickness(0, 0, 10, 0),
                    Padding = new Thickness(15, 8, 15, 8),
                    MinWidth = 100
                };

                var cancelButton = new System.Windows.Controls.Button
                {
                    Content = LocalizationHelper.GetString("Cancel", "キャンセル"),
                    Padding = new Thickness(15, 8, 15, 8),
                    MinWidth = 100
                };

                buttonPanel.Children.Add(moveButton);
                buttonPanel.Children.Add(cancelButton);
                Grid.SetRow(buttonPanel, 2);
                grid.Children.Add(buttonPanel);

                border.Child = grid;

                // Popupを作成
                var popup = new Popup
                {
                    Placement = PlacementMode.Center,
                    PlacementTarget = mainWindow,
                    StaysOpen = true,
                    AllowsTransparency = true,
                    PopupAnimation = PopupAnimation.Fade,
                    Child = border
                };

                // ボタンのイベントハンドラー
                var tcs = new TaskCompletionSource<bool>();
                bool dialogResult = false;
                bool isClosed = false;

                moveButton.Click += (s, e) =>
                {
                    e.Handled = true;
                    if (viewModel.SelectedFolder != null && !isClosed)
                    {
                        dialogResult = true;
                        isClosed = true;
                        popup.IsOpen = false;
                        // Closedイベントが発火しない場合に備えて、直接SetResultを呼ぶ
                        if (!tcs.Task.IsCompleted)
                        {
                            tcs.SetResult(true);
                        }
                    }
                };
                cancelButton.Click += (s, e) =>
                {
                    e.Handled = true;
                    if (!isClosed)
                    {
                        dialogResult = false;
                        isClosed = true;
                        popup.IsOpen = false;
                        // Closedイベントが発火しない場合に備えて、直接SetResultを呼ぶ
                        if (!tcs.Task.IsCompleted)
                        {
                            tcs.SetResult(false);
                        }
                    }
                };

                // Popupが閉じられたときの処理（二重にSetResultが呼ばれないようにチェック）
                popup.Closed += (s, e) =>
                {
                    if (!tcs.Task.IsCompleted)
                    {
                        tcs.SetResult(dialogResult);
                    }
                };

                // Popupを表示
                popup.IsOpen = true;

                // キーボードイベントハンドラー（EnterキーとEscキー）
                // Popup全体でキーボードイベントを処理するため、BorderにPreviewKeyDownを設定
                border.PreviewKeyDown += (s, e) =>
                {
                    if (e.Key == Key.Enter)
                    {
                        e.Handled = true;
                        // 移動ボタンをクリック（直接クリックハンドラーのロジックを実行）
                        if (viewModel.SelectedFolder != null && !isClosed)
                        {
                            dialogResult = true;
                            isClosed = true;
                            popup.IsOpen = false;
                            if (!tcs.Task.IsCompleted)
                            {
                                tcs.SetResult(true);
                            }
                        }
                    }
                    else if (e.Key == Key.Escape)
                    {
                        e.Handled = true;
                        // キャンセルボタンをクリック（直接クリックハンドラーのロジックを実行）
                        if (!isClosed)
                        {
                            dialogResult = false;
                            isClosed = true;
                            popup.IsOpen = false;
                            if (!tcs.Task.IsCompleted)
                            {
                                tcs.SetResult(false);
                            }
                        }
                    }
                };

                // Popupが表示された後にListBoxにフォーカスを設定
                _ = popup.Dispatcher.InvokeAsync(() =>
                {
                    if (listBox.IsLoaded)
                    {
                        // 最初のアイテムを選択
                        if (listBox.Items.Count > 0)
                        {
                            listBox.SelectedIndex = 0;
                            // 選択されたアイテムにフォーカスを設定
                            if (listBox.ItemContainerGenerator.ContainerFromIndex(0) is ListBoxItem firstItem)
                            {
                                firstItem.Focus();
                            }
                            else
                            {
                                listBox.Focus();
                            }
                        }
                        else
                        {
                            listBox.Focus();
                        }
                    }
                }, DispatcherPriority.Loaded);

                // Popupが閉じられるまで待機
                await tcs.Task;

                // 移動ボタンが押された場合、ファイルを移動
                if (dialogResult && viewModel.SelectedFolder != null)
                {
                    await viewModel.MoveToSelectedFolderCommand.ExecuteAsync(null);
                    
                    // FileSystemWatcherが自動的に更新するため、明示的なRefreshは不要
                    // 保存したペインのListViewにフォーカスを戻す
                    if (ViewModel.IsSplitPaneEnabled)
                    {
                        // ActivePaneを元に戻す
                        ViewModel.ActivePane = activePaneBeforeMove;
                            
                        // 対応するListViewにフォーカスを設定
                        _ = Dispatcher.InvokeAsync(() =>
                        {
                            ListView? listView = null;
                            if (activePaneBeforeMove == 0)
                            {
                                listView = _cachedLeftListView ?? FindListViewInPane(0);
                            }
                            else if (activePaneBeforeMove == 2)
                            {
                                listView = _cachedRightListView ?? FindListViewInPane(2);
                            }
                                
                            if (listView != null && listView.IsVisible && listView.IsLoaded)
                            {
                                listView.Focus();
                            }
                        }, DispatcherPriority.Input);
                    }
                    else
                    {
                        // 通常モードの場合、ListViewにフォーカスを戻す
                        _ = Dispatcher.InvokeAsync(() =>
                        {
                            var listView = _cachedSinglePaneListView ?? FindListViewInPane(1);
                            if (listView != null && listView.IsVisible && listView.IsLoaded)
                            {
                                listView.Focus();
                            }
                        }, DispatcherPriority.Input);
                    }
                }
            }
            catch (Exception)
            {
                // ログ出力は不要
                throw;
            }
        }

        #endregion

        /// <summary>
        /// リフレッシュボタンがクリックされたときに呼び出されます
        /// </summary>
        /// <param name="sender">イベントの送信元</param>
        /// <param name="e">ルーティングイベント引数</param>
        private Task RefreshActiveTabAsync() => RefreshTabAsync(ViewModel.IsSplitPaneEnabled
            ? (ViewModel.ActivePane == 0 ? ViewModel.SelectedLeftPaneTab : ViewModel.SelectedRightPaneTab)
            : ViewModel.SelectedTab);

        private static Task RefreshTabAsync(ExplorerTab? tab) => tab?.ViewModel?.Refresh(showProgressRing: true) ?? Task.CompletedTask;

        private async void RefreshButton_Click(object sender, RoutedEventArgs e)
        {
            ExplorerTab? targetTab = null;

            // ボタンがクリックされた場合、そのボタンが属するペインのタブを取得
            if (sender is System.Windows.FrameworkElement button)
            {
                // ボタンのDataContextからExplorerTabを取得
                // ExplorerTabContentTemplateのDataContextはExplorerTabなので、親要素をたどって取得
                var currentElement = button;
                while (currentElement != null)
                {
                    if (currentElement.DataContext is ExplorerTab tab)
                    {
                        targetTab = tab;
                        break;
                    }
                    currentElement = currentElement.Parent as System.Windows.FrameworkElement;
                }
            }

            // タブが取得できなかった場合は、フォールバック処理（アクティブなペインのタブを使用）
            if (targetTab == null)
            {
                if (ViewModel.IsSplitPaneEnabled)
                {
                    // 分割ペインモードの場合、アクティブなペインのタブを取得
                    if (ViewModel.ActivePane == 0)
                    {
                        targetTab = ViewModel.SelectedLeftPaneTab;
                    }
                    else if (ViewModel.ActivePane == 2)
                    {
                        targetTab = ViewModel.SelectedRightPaneTab;
                    }
                    else
                    {
                        targetTab = GetActiveTab();
                    }
                }
                else
                {
                    // 通常モード
                    targetTab = ViewModel.SelectedTab;
                }
            }

            if (targetTab?.ViewModel != null)
            {
                await RefreshTabAsync(targetTab);
            }
        }

        private void UserControl_PreviewMouseDown(object sender, MouseButtonEventArgs e)
        {
            if (TryHandleMouseHistoryNavigation(e)) return;
            {
                // クリックされた要素
                var source = e.OriginalSource as DependencyObject;

                // クリック先が DataGrid 内か？
                var clickedGrid = VirtualTreeUtil.FindAncestor<DataGrid>(source);

                // 現在フォーカスされている DataGrid（＝編集中の可能性あり）
                var focusedGrid = VirtualTreeUtil.FindAncestor<DataGrid>(
                    Keyboard.FocusedElement as DependencyObject);

                if (_isRenaming && focusedGrid != null && !IsOnRenameTextBox(source))
                {
                    // 同じ DataGrid 内の余白/別セルでも確定（余白クリックの挙動に合わせる）
                    CommitRename();
                    _suppressDelayedRenameOnMouseUp = true;
                    e.Handled = true;
                }
                else if (focusedGrid != null && focusedGrid != clickedGrid)
                {
                    // DataGrid の外をクリックした or 別の DataGrid をクリックした
                    CommitEditIfOpen(focusedGrid);
                }
            }
        }

        private bool TryHandleMouseHistoryNavigation(MouseButtonEventArgs e)
        {
            if (e.Handled || e.ChangedButton is not (MouseButton.XButton1 or MouseButton.XButton2)) return false;
            var source = e.OriginalSource as DependencyObject;
            var element = source as FrameworkElement ?? VirtualTreeUtil.FindAncestor<FrameworkElement>(source);
            int pane = GetPaneForElement(element);
            if (pane != 0 && pane != 2) pane = ViewModel.ActivePane;
            var tab = !ViewModel.IsSplitPaneEnabled ? ViewModel.SelectedTab :
                pane == 2 ? ViewModel.SelectedRightPaneTab : ViewModel.SelectedLeftPaneTab;
            if (tab == null) return false;
            // Handle at the page so Home, toolbars and every list view share one route.
            e.Handled = true;
            if (ViewModel.IsSplitPaneEnabled) { ViewModel.ActivePane = pane; SyncCommandBarTargetPane(); }
            if (_isRenaming) CommitRename();
            if (e.ChangedButton == MouseButton.XButton1)
            {
                if (tab.ViewModel.CanGoBack) tab.ViewModel.NavigateToParentCommand.Execute(null);
            }
            else if (tab.ViewModel.CanGoForward) tab.ViewModel.NavigateForwardCommand.Execute(null);
            return true;
        }

        private bool TryCommitRenameFromClick(DependencyObject? source, DataGridRow? clickedRow = null)
        {
            if (!_isRenaming || _renameTextBox == null)
                return false;

            if (IsOnRenameTextBox(source))
                return false;

            var row = clickedRow ?? (source != null ? VirtualTreeUtil.FindAncestor<DataGridRow>(source) : null);
            if (row == null)
                return false;

            CommitRename();
            _suppressDelayedRenameOnMouseUp = true;
            return true;
        }

        private bool IsOnRenameTextBox(DependencyObject? source)
        {
            return source != null &&
                   (ReferenceEquals(source, _renameTextBox) ||
                    ReferenceEquals(VirtualTreeUtil.FindAncestor<TextBox>(source), _renameTextBox));
        }

        private static DataGrid? GetFocusedDataGrid()
        {
            var fe = Keyboard.FocusedElement as DependencyObject;
            return VirtualTreeUtil.FindAncestor<DataGrid>(fe);
        }

        private bool TryRecoverDataGridNavigationFromWindow(Key key)
        {
            DataGrid? dataGrid = ViewModel.IsSplitPaneEnabled
                ? FindDataGridInPane(ViewModel.ActivePane == 2 ? 2 : 0)
                : FindDataGridInSinglePane();

            if (dataGrid == null || dataGrid.Items.Count == 0)
                return false;

            var baseIndex = -1;
            if (dataGrid.CurrentCell.Item != null)
                baseIndex = dataGrid.Items.IndexOf(dataGrid.CurrentCell.Item);
            if (baseIndex < 0 && dataGrid.SelectedItem != null)
                baseIndex = dataGrid.Items.IndexOf(dataGrid.SelectedItem);
            if (baseIndex < 0)
                baseIndex = 0;

            var targetIndex = key == Key.Down
                ? Math.Min(dataGrid.Items.Count - 1, baseIndex + 1)
                : Math.Max(0, baseIndex - 1);

            var targetItem = dataGrid.Items[targetIndex];
            dataGrid.SelectedItem = targetItem;
            dataGrid.ScrollIntoView(targetItem);

            DataGridColumn? firstColumn = null;
            foreach (DataGridColumn col in dataGrid.Columns)
            {
                if (firstColumn == null || col.DisplayIndex < firstColumn.DisplayIndex)
                {
                    firstColumn = col;
                }
            }

            if (firstColumn != null)
            {
                dataGrid.CurrentCell = new DataGridCellInfo(targetItem, firstColumn);
            }

            dataGrid.Focus();
            if (dataGrid.ItemContainerGenerator.ContainerFromItem(targetItem) is DataGridRow row)
            {
                row.MoveFocus(new TraversalRequest(FocusNavigationDirection.First));
            }

            return true;
        }

        private static void CommitEditIfOpen(DataGrid? grid)
        {
            if (grid == null) return;

            // 編集が開いてなくても害はないので、無条件CommitでOK
            grid.CommitEdit(DataGridEditingUnit.Cell, true);
            grid.CommitEdit(DataGridEditingUnit.Row, true);
        }

        #region コマンドバー イベントハンドラ

        /// <summary>
        /// コマンドバーでコマンドが実行されたときに呼び出されます
        /// </summary>
        private void CommandBarControl_CommandExecuted(object? sender, Controls.CommandExecutedEventArgs e)
        {
            // 結果に応じて通知を表示（必要であれば）
            if (!e.Result.Success && !string.IsNullOrEmpty(e.Result.ErrorMessage))
            {
                // エラーメッセージを表示（簡易実装：デバッグ出力）
                System.Diagnostics.Debug.WriteLine($"Command Error: {e.Result.ErrorMessage}");
            }
        }

        private void CommandBarControl_FocusPaneRequested(object? sender, int targetPane)
        {
            if (ViewModel.IsSplitPaneEnabled)
                ViewModel.ActivePane = targetPane;
            // Search the selected pane directly: cached searches can resolve a hidden pane.
            // Preserve selections made by commands such as "select".
            var owner = ViewModel.IsSplitPaneEnabled
                ? (targetPane == 2 ? RightPaneTabControl : LeftPaneTabControl) : SinglePaneTabControl;
            var tab = owner.SelectedItem;
            var grid = FindChild<DataGrid>(owner, control => control.IsVisible && ReferenceEquals(control.DataContext, tab));
            var list = FindChild<ListView>(owner, control => control.IsVisible && ReferenceEquals(control.DataContext, tab));
            if (grid?.IsVisible == true)
                grid.Focus();
            else if (list?.IsVisible == true)
                list.Focus();
        }

        /// <summary>
        /// コマンドバーでターゲットペインが変更されたときに呼び出されます
        /// </summary>
        private void CommandBarControl_TargetPaneChanged(object? sender, int targetPane)
        {
            // ターゲットペインを更新
            ViewModel.ActivePane = targetPane;

            // コマンドバーのCurrentPathを更新
            UpdateCommandBarCurrentPath();
        }

        /// <summary>
        /// 分割ペインのコンテンツがクリックされたときに呼び出されます
        /// </summary>
        private void SplitPaneContent_PreviewMouseDown(object sender, MouseButtonEventArgs e)
        {
            if (!ViewModel.IsSplitPaneEnabled)
                return;

            // The containing pane receives preview input before the Side strip can handle
            // its context menu. Keep the active pane intact for a tab/group right-click.
            if (e.ChangedButton == MouseButton.Right &&
                VirtualTreeUtil.FindAncestor<Controls.SideTabStrip>(e.OriginalSource as DependencyObject) != null)
                return;

            var element = sender as FrameworkElement;
            if (element == null)
                return;

            var pane = GetPaneForElement(element);
            if (pane == 0 || pane == 2)
            {
                var previousActivePane = ViewModel.ActivePane;
                ViewModel.ActivePane = pane;

                // コマンドバーのTargetPaneも同期
                SyncCommandBarTargetPane();

                // ActivePaneが変更されなかった場合（既に同じ値の場合）、手動で背景色を更新
                if (previousActivePane == pane)
                {
                    UpdateListViewBackgroundColorsDelayed();
                }
            }
        }

        /// <summary>
        /// コマンドバーのTargetPaneをViewModelのActivePaneと同期します
        /// </summary>
        private void SyncCommandBarTargetPane()
        {
            var activePane = ViewModel.ActivePane;
            if (activePane >= 0 && CommandBarControl.TargetPane != activePane)
            {
                CommandBarControl.TargetPane = activePane;
                UpdateCommandBarCurrentPath();
            }
        }

        /// <summary>
        /// コマンドバーのCurrentPathを更新します
        /// </summary>
        private void UpdateCommandBarCurrentPath()
        {
            var targetPane = CommandBarControl.TargetPane;
            string currentPath;

            if (ViewModel.IsSplitPaneEnabled)
            {
                currentPath = targetPane == 0
                    ? ViewModel.SelectedLeftPaneTab?.ViewModel?.CurrentPath ?? string.Empty
                    : ViewModel.SelectedRightPaneTab?.ViewModel?.CurrentPath ?? string.Empty;
            }
            else
            {
                currentPath = ViewModel.SelectedTab?.ViewModel?.CurrentPath ?? string.Empty;
            }

            CommandBarControl.CurrentPath = currentPath;
        }

        /// <summary>
        /// CommandBarServiceからのナビゲーション要求を処理します
        /// </summary>
        private async Task CommandBarService_NavigationRequested(string path, int targetPane)
        {
            ExplorerViewModel? targetViewModel = GetTargetViewModel(targetPane);
            if (targetViewModel != null)
            {
                await targetViewModel.NavigateToDirectoryAsync(path);
                if (!NavigationPathIdentity.Equals((targetViewModel.LastNavigationDestination ?? targetViewModel).CurrentPath, path))
                    throw new DirectoryNotFoundException(path);
            }
        }

        /// <summary>
        /// CommandBarServiceからの新しいタブ要求を処理します
        /// </summary>
        private void CommandBarService_NewTabRequested(string path, int targetPane)
        {
            // CreateTabInternalを使用してタブを作成し、適切なコレクションに追加
            var newTab = ViewModel.CreateTabInternal(path);
            
            if (ViewModel.IsSplitPaneEnabled)
            {
                if (targetPane == 0)
                {
                    ViewModel.LeftPaneTabs.Add(newTab);
                    ViewModel.SelectedLeftPaneTab = newTab;
                }
                else
                {
                    ViewModel.RightPaneTabs.Add(newTab);
                    ViewModel.SelectedRightPaneTab = newTab;
                }
            }
            else
            {
                ViewModel.Tabs.Add(newTab);
                ViewModel.SelectedTab = newTab;
            }
        }

        /// <summary>
        /// CommandBarServiceからの更新要求を処理します
        /// </summary>
        private void CommandBarService_RefreshRequested(int targetPane)
        {
            ExplorerViewModel? targetViewModel = GetTargetViewModel(targetPane);
            if (targetViewModel != null)
            {
                _ = targetViewModel.Refresh();
            }
        }

        /// <summary>
        /// CommandBarServiceからの表示モード変更要求を処理します
        /// </summary>
        private void CommandBarService_ViewModeChangeRequested(string viewMode, int targetPane)
        {
            ExplorerViewModel? targetViewModel = GetTargetViewModel(targetPane);
            if (targetViewModel != null)
            {
                targetViewModel.ViewMode = viewMode.ToLowerInvariant() switch
                {
                    "list" => ViewMode.List,
                    "details" => ViewMode.Details,
                    "tiles" => ViewMode.Tiles,
                    "icons" or "large" => ViewMode.LargeIcons,
                    "medium" => ViewMode.MediumIcons,
                    "small" => ViewMode.SmallIcons,
                    _ => ViewMode.Details
                };
            }
        }

        /// <summary>
        /// CommandBarServiceからのソート変更要求を処理します
        /// </summary>
        private void CommandBarService_SortChangeRequested(string sortBy, int targetPane)
        {
            ExplorerViewModel? targetViewModel = GetTargetViewModel(targetPane);
            if (targetViewModel != null)
            {
                // SortByColumnメソッドを使用
                var columnName = sortBy.ToLowerInvariant() switch
                {
                    "name" => "Name",
                    "date" => "DateModified",
                    "size" => "Size",
                    "type" => "Type",
                    _ => "Name"
                };
                targetViewModel.SortByColumn(columnName);
            }
        }

        /// <summary>
        /// CommandBarServiceからのフィルタ要求を処理します
        /// </summary>
        private void CommandBarService_FilterRequested(string pattern, int targetPane)
        {
            ExplorerViewModel? targetViewModel = GetTargetViewModel(targetPane);
            if (targetViewModel != null)
            {
                targetViewModel.SearchText = pattern;
            }
        }

        /// <summary>
        /// CommandBarServiceからの選択要求を処理します
        /// </summary>
        private void CommandBarService_SelectionRequested(string pattern, int targetPane)
        {
            // パターンに一致するアイテムを選択
            ExplorerViewModel? targetViewModel = GetTargetViewModel(targetPane);
            if (targetViewModel == null) return;

            var owner = ViewModel.IsSplitPaneEnabled
                ? (targetPane == 2 ? RightPaneTabControl : LeftPaneTabControl) : SinglePaneTabControl;
            var tab = owner.SelectedItem;
            var grid = FindChild<DataGrid>(owner, control => control.IsVisible && ReferenceEquals(control.DataContext, tab));
            var list = FindChild<ListView>(owner, control => control.IsVisible && ReferenceEquals(control.DataContext, tab));
            System.Collections.IList? selectedItems = grid?.IsVisible == true ? grid.SelectedItems
                : list?.IsVisible == true ? list.SelectedItems : null;
            if (selectedItems == null) return;
            var visibleItems = grid?.IsVisible == true ? grid.Items : list!.Items;
            selectedItems.Clear();
            foreach (var item in visibleItems.OfType<FileSystemItem>())
                if (pattern == "*" || MatchWildcard(item.Name, pattern)) selectedItems.Add(item);
        }

        /// <summary>
        /// CommandBarServiceからの隠しファイル表示トグル要求を処理します
        /// </summary>
        private void CommandBarService_ToggleHiddenRequested(int targetPane)
        {
            GetTargetViewModel(targetPane)?.ToggleHiddenFilesCommand.Execute(null);
        }

        /// <summary>
        /// CommandBarServiceからの設定画面を開く要求を処理します
        /// </summary>
        private void CommandBarService_SettingsRequested()
        {
            try
            {
                // 既に開いている設定ウィンドウをチェック
                foreach (Window window in Application.Current.Windows)
                {
                    if (window is Views.Windows.SettingsWindow existingSettingsWindow)
                    {
                        // 既に開いている場合はアクティブにする
                        existingSettingsWindow.Activate();
                        existingSettingsWindow.WindowState = WindowState.Normal;
                        existingSettingsWindow.Focus();
                        return;
                    }
                }

                // SettingsViewModelを取得
                var settingsViewModel = App.Services.GetService(typeof(ViewModels.Pages.SettingsViewModel)) as ViewModels.Pages.SettingsViewModel;
                if (settingsViewModel == null)
                {
                    return;
                }

                // MainWindowを取得してメッセージフックを無効化
                var mainWindow = Window.GetWindow(this) as Views.Windows.MainWindow;

                // SettingsWindowを作成して表示
                var settingsWindow = new Views.Windows.SettingsWindow(settingsViewModel)
                {
                    Owner = mainWindow
                };

                // メッセージフックを無効化してSettingsWindowの閉じるボタンが正常に動作するようにする
                mainWindow?.DisableMessageHook();
                try
                {
                    settingsWindow.ShowDialog();
                }
                finally
                {
                    // SettingsWindowが閉じた後、メッセージフックを再有効化
                    Dispatcher.BeginInvoke(new System.Action(() =>
                    {
                        mainWindow?.EnableMessageHook();
                    }), System.Windows.Threading.DispatcherPriority.Normal);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Settings window error: {ex.Message}");
            }
        }

        /// <summary>
        /// ターゲットペインに対応するViewModelを取得します
        /// </summary>
        private ExplorerViewModel? GetTargetViewModel(int targetPane)
        {
            if (ViewModel.IsSplitPaneEnabled)
            {
                return targetPane == 0
                    ? ViewModel.SelectedLeftPaneTab?.ViewModel
                    : ViewModel.SelectedRightPaneTab?.ViewModel;
            }
            else
            {
                return ViewModel.SelectedTab?.ViewModel;
            }
        }

        /// <summary>
        /// ワイルドカードパターンマッチングを行います
        /// </summary>
        private static bool MatchWildcard(string text, string pattern)
        {
            // 簡易ワイルドカードマッチング（*と?をサポート）
            var regexPattern = "^" + System.Text.RegularExpressions.Regex.Escape(pattern)
                .Replace("\\*", ".*")
                .Replace("\\?", ".") + "$";
            return System.Text.RegularExpressions.Regex.IsMatch(text, regexPattern, System.Text.RegularExpressions.RegexOptions.IgnoreCase);
        }

        #endregion
    }
}

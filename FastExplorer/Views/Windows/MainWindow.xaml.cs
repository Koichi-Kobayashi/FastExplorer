using FastExplorer.DevTools;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ShellContextMenu;
using FastExplorer.ViewModels.Windows;
using Microsoft.Extensions.DependencyInjection;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using Vanara.PInvoke;
using Wpf.Ui;
using Wpf.Ui.Abstractions;
using Wpf.Ui.Appearance;
using Wpf.Ui.Controls;

namespace FastExplorer.Views.Windows;

/// <summary>
/// メインウィンドウを表すクラス。
/// 意図：アプリのルートウィンドウとして、ナビゲーション・ExplorerPage・設定画面・スナックバー等を束ねる。INavigationWindow を実装し外部から Navigate を呼べるようにする。
/// 必要性：起動時のテーマ・ウィンドウ位置の復元、背景画像、フッターメニュー、WindowChrome のメッセージフック等をここで一元管理する。
/// </summary>
public partial class MainWindow : INavigationWindow
{
    #region フィールド

    private readonly WindowSettingsService _windowSettingsService;
    private readonly INavigationService _navigationService;
    private readonly ISnackbarService _snackbarService;
    private HwndSource? _hwndSource;
    private HwndSourceHook? _wndProcHook; // メッセージフックの参照を保持
    
    // リフレクション結果をキャッシュ（パフォーマンス向上）
    private static PropertyInfo? _cachedInvokedItemContainerProperty;
    private static Type? _cachedArgsType;
    
    // ViewModelをキャッシュ（パフォーマンス向上）
    private ViewModels.Pages.ExplorerPageViewModel? _cachedExplorerPageViewModel;
    
    // 文字列定数（パフォーマンス向上）
    private const string HomeTag = "HOME";
    
    // 型をキャッシュ（パフォーマンス向上）
    private static readonly Type ExplorerPageType = typeof(Views.Pages.ExplorerPage);
    private static readonly Type ExplorerPageViewModelType = typeof(ViewModels.Pages.ExplorerPageViewModel);

    // 開閉状態
    private bool _isPaneOpenedOrClosedFromCode;
    private bool _closeAfterFileWorkRequested;
    private int _backgroundImageRevision;
    private Controls.FavoritesPopup? _favoritesPopup;
    private Views.Pages.ExplorerPage? _tabHistoryPage;
    private static readonly string[] CaptionButtonNames = ["PART_MinimizeButton", "PART_MaximizeButton", "PART_CloseButton"];

    #endregion

    #region プロパティ

    /// <summary>
    /// メインウィンドウのViewModelを取得します。
    /// 意図：XAML の Binding やナビゲーション・フッターメニュー等から、MainWindowViewModel の状態（グループ展開等）にアクセスする窓口。
    /// 必要性：DataContext に設定してバインド可能にし、MVVM に沿った View-ViewModel 分離を実現する。
    /// </summary>
    public MainWindowViewModel ViewModel { get; }

    #endregion

    #region コンストラクタ

    /// <summary>
    /// <see cref="MainWindow"/>クラスの新しいインスタンスを初期化します。
    /// 意図：DI で注入された ViewModel・NavigationService・WindowSettingsService 等を受け取り、SnackbarPresenter の設定や Loaded での初期化登録を行う。
    /// 必要性：具体的なウィンドウの復元やナビゲーションの初期化は Loaded に遅延し、起動直後の処理を軽くする。
    /// </summary>
    /// <param name="viewModel">メインウィンドウのViewModel</param>
    /// <param name="navigationViewPageProvider">ナビゲーションビューページプロバイダー</param>
    /// <param name="navigationService">ナビゲーションサービス</param>
    /// <param name="snackbarService">スナックバーサービス</param>
    /// <param name="windowSettingsService">ウィンドウ設定サービス</param>
    public MainWindow(
        MainWindowViewModel viewModel,
        INavigationViewPageProvider navigationViewPageProvider,
        INavigationService navigationService,
        ISnackbarService snackbarService,
        WindowSettingsService windowSettingsService
    )
    {
        InitializeComponent();
        WindowIdentity.Attach(this, RootGrid, windowSettingsService);
        // Connect inherited routed events with their WPF-UI delegate type;
        // XAML resolves events on the local subclass as RoutedEventHandler.
        RootNavigation.ItemInvoked += RootNavigation_ItemInvoked;
        RootNavigation.PaneClosed += RootNavigation_PaneClosed;
        RootNavigation.PaneOpened += RootNavigation_PaneOpened;
        InitializeNavigationOverlay();
        TitleBar.WndProcInvoked += TitleBar_WndProcInvoked;
        TitleBar.LayoutUpdated += (_, _) => UpdateTitleBarCommandLayout();
        DebugKeyEventTracer.Attach(this);

        ViewModel = viewModel;
        ViewModel.FavoritesRequested += ShowFavorites;
        Deactivated += (_, _) =>
        {
            if (_favoritesPopup != null) _favoritesPopup.IsOpen = false;
        };
        Closed += (_, _) => ViewModel.FavoritesRequested -= ShowFavorites;
        DataContext = this;
        _windowSettingsService = windowSettingsService;
        _navigationService = navigationService;
        _snackbarService = snackbarService;

        // 初回のテンプレート適用・描画より前に、保存された開閉状態を復元する。
        var navSettings = _windowSettingsService.GetSettings();
        _isPaneOpenedOrClosedFromCode = true;
        try
        {
            RootNavigation.IsPaneOpen = navSettings.IsNavigationPaneOpen;
            if (navSettings.IsNavigationPaneOpen)
            {
                ViewModel.ExpandAllGroups();
            }
            else
            {
                ViewModel.CollapseAllGroups();
            }
        }
        finally
        {
            _isPaneOpenedOrClosedFromCode = false;
        }

        // SnackbarServiceにPresenterを設定
        _snackbarService.SetSnackbarPresenter(SnackbarPresenter);

        ShowInTaskbar = true; // タスクバーに表示

        // すべての初期化処理を1つのLoadedイベントハンドラーに統合（起動時の高速化）
        void InitializeHandler(object? s, RoutedEventArgs e)
        {
            Loaded -= InitializeHandler; // 一度だけ実行されるように解除
            
            // RootNavigationの初期化（1回だけ取得して再利用）
            var nav = RootNavigation;
            if (nav != null)
            {
                SetPageService(navigationViewPageProvider);
                navigationService.SetNavigationControl(nav);
            }
            
            // ViewModelにNavigationServiceを設定
            viewModel.SetNavigationService(navigationService);
            
            // 背景画像を読み込む（起動を高速化するため遅延実行）
            _ = Dispatcher.BeginInvoke(DispatcherPriority.Background, new System.Action(() =>
            {
                _ = LoadBackgroundImageAsync();
            }));
            
            // コマンドライン引数で指定されたウィンドウ位置を設定
            var windowPosition = App.GetWindowPosition();
            if (windowPosition.HasValue)
            {
                Left = windowPosition.Value.X;
                Top = windowPosition.Value.Y;
                WindowStartupLocation = WindowStartupLocation.Manual;
            }
            
            // テーマカラー適用後にウィンドウを表示（チラつきを防ぐ）
            // UpdateLayout()を削除して起動を高速化（レイアウトは自動的に更新される）
            if (Visibility == Visibility.Hidden)
            {
                Visibility = Visibility.Visible;
                // ShowInTaskbarは既にコンストラクタで設定済み
            }
            
            // SystemThemeWatcherを遅延実行（起動を最速化）
            // テーマが"System"の場合のみ有効化（手動でテーマを設定している場合は無効化）
            // ウィンドウ位置とサイズの復元はShowWindow()で実行されるため、ここでは実行しない
            // デリゲートのメモリアロケーションを削減
            var window = this;
            var windowSettingsService = _windowSettingsService;
            _ = Dispatcher.BeginInvoke(DispatcherPriority.Background, new System.Action(() =>
            {
                // 保存されたテーマ設定を確認
                var settings = windowSettingsService.GetSettings();
                var theme = settings.Theme;
                
                // テーマが"System"の場合のみ、SystemThemeWatcherを有効化
                // "Light"または"Dark"に設定されている場合は、システムテーマの変更を無視する
                if (theme == "System" || string.IsNullOrEmpty(theme))
                {
                    SystemThemeWatcher.Watch(window);
                }
            }));
        }
        Loaded += InitializeHandler;
        
        // フッターメニュー項目のClickイベントを設定
        SetupFooterMenuItemHandlers();
        
        // ウィンドウ外へのタブドロップを処理するために、ウィンドウのDropイベントを処理
        this.Drop += MainWindow_Drop;
        
        // ウィンドウサイズ変更時に背景画像を更新（HalfSizeの場合）
        this.SizeChanged += MainWindow_SizeChanged;

        // タスクバー/ショートカットからの「再度起動」（実質: 既存ウィンドウの再アクティブ化）で
        // ホーム画面のドライブ情報などが古い/空のままになるケースがあるため、アクティブ化時に必要分だけ再読込する。
        this.Activated += MainWindow_Activated;
    }

    #endregion

    #region イベントハンドラー設定

    /// <summary>
    /// フッターメニュー項目のイベントハンドラーを設定します
    /// </summary>
    private void SetupFooterMenuItemHandlers()
    {
        // ViewModelのFooterMenuItemsからSettingsアイテムを取得
        var footerItems = ViewModel.FooterMenuItems;
        if (footerItems == null)
            return;
        
        foreach (var item in footerItems)
        {
            if (item is NavigationViewItem navItem && navItem.Tag is string tag && tag == "SETTINGS")
            {
                // 既存のClickイベントハンドラーを削除してから追加（重複を避けるため）
                navItem.Click -= SettingsMenuItem_Click;
                navItem.Click += SettingsMenuItem_Click;
            }
        }
    }

    #endregion

    #region メニューイベントハンドラー

    private void MainWindow_Activated(object? sender, EventArgs e)
    {
        try
        {
            ViewModel.OnMainWindowActivated();
        }
        catch
        {
            // アクティブ化通知でアプリが落ちないように握りつぶす
        }
    }

    /// <summary>
    /// Settingsメニュー項目がクリックされたときに呼び出されます
    /// </summary>
    private void SettingsMenuItem_Click(object sender, RoutedEventArgs e)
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
            var settingsViewModel = App.Services.GetService<ViewModels.Pages.SettingsViewModel>();
            if (settingsViewModel == null)
            {
                return;
            }
            
            
            // SettingsWindowを作成して表示
            var settingsWindow = new SettingsWindow(settingsViewModel)
            {
                Owner = this
            };
            
            // メッセージフックを無効化してSettingsWindowの閉じるボタンが正常に動作するようにする
            // メッセージフックが有効な状態だと、WindowChromeの処理に影響を与え、
            // 閉じるボタンが押せなくなる問題が発生する
            DisableMessageHook();
            try
            {
                settingsWindow.ShowDialog();
            }
            catch (Exception)
            {
                throw;
            }
            finally
            {
                // SettingsWindowが閉じた後、メッセージフックを再有効化
                // Dispatcherで実行して、確実に再有効化されるようにする
                Dispatcher.BeginInvoke(new System.Action(() =>
                {
                    EnableMessageHook();
                }), System.Windows.Threading.DispatcherPriority.Normal);
            }
            
        }
        catch (Exception)
        {
            throw;
        }
    }

    /// <summary>
    /// ウィンドウにドロップされたときに呼び出されます（タブがウィンドウ外にドロップされた場合の処理）
    /// </summary>
    /// <param name="sender">イベントの送信元</param>
    /// <param name="e">ドラッグイベント引数</param>
    private void MainWindow_Drop(object sender, DragEventArgs e)
    {
        // タブのドロップ処理はExplorerPageで処理されるため、ここでは何もしない
        // ウィンドウ外へのドロップは、ExplorerPageのTabItem_PreviewMouseMoveで処理される
    }

    #endregion

    #region INavigationWindow実装

    /// <summary>
    /// ナビゲーションコントロールを取得します。
    /// 意図：INavigationWindow の実装。外部（App.xaml.cs 等）が RootNavigation を取得して Navigate を呼べるようにする。
    /// 必要性：WPF UI の NavigationView と連携するため、INavigationView インターフェースで公開する。
    /// </summary>
    /// <returns>ナビゲーションビュー</returns>
    public INavigationView GetNavigation() => RootNavigation;

    /// <summary>
    /// 指定されたページタイプにナビゲートします。
    /// 意図：起動時に Explorer や Settings ページへ遷移するため。RootNavigation が未初期化の場合は Loaded で遅延実行する。
    /// 必要性：INavigationWindow の実装。起動直後は Loaded 前のため Navigate が失敗する場合があり、そのときは Loaded ハンドラで再試行する。
    /// </summary>
    /// <param name="pageType">ナビゲートするページのタイプ</param>
    /// <returns>ナビゲートに成功した場合はtrue、それ以外の場合はfalse</returns>
    public bool Navigate(Type pageType)
    {
        // ナビゲーションハンドラーを定義（重複を避けるため）
        void NavigateHandler(object? s, RoutedEventArgs e)
        {
            Loaded -= NavigateHandler; // 一度だけ実行されるように解除
            var nav = RootNavigation;
            if (nav != null && IsLoaded)
            {
                try
                {
                    nav.Navigate(pageType);
                }
                catch
                {
                    // ナビゲーションに失敗した場合は無視
                }
            }
        }
        
        var rootNav = RootNavigation;
        var isLoaded = IsLoaded;
        if (rootNav == null || !isLoaded)
        {
            // RootNavigationが初期化されていない、またはウィンドウが読み込まれていない場合は、Loadedイベントでナビゲート
            Loaded += NavigateHandler;
            return false;
        }
        
        try
        {
            return rootNav.Navigate(pageType);
        }
        catch
        {
            // ナビゲーションに失敗した場合は、Loadedイベントで再試行
            Loaded += NavigateHandler;
            return false;
        }
    }

    /// <summary>
    /// ページサービスを設定します。
    /// 意図：NavigationView がページタイプから View を生成するために INavigationViewPageProvider を渡す。RootNavigation 未初期化時は Loaded で遅延設定する。
    /// 必要性：WPF UI の PageService と連携するため、Loaded 前に呼ばれた場合は Loaded ハンドラで再設定する。
    /// </summary>
    /// <param name="navigationViewPageProvider">ナビゲーションビューページプロバイダー</param>
    public void SetPageService(INavigationViewPageProvider navigationViewPageProvider)
    {
        var rootNav = RootNavigation;
        if (rootNav != null)
        {
            rootNav.SetPageProviderService(navigationViewPageProvider);
        }
        else
        {
            // RootNavigationが初期化されていない場合は、Loadedイベントで設定
            // 一度だけ実行されるように、既に登録されているかチェック（簡易的な実装）
            void SetPageServiceHandler(object? s, RoutedEventArgs e)
            {
                Loaded -= SetPageServiceHandler; // 一度だけ実行されるように解除
                var nav = RootNavigation;
                if (nav != null)
                {
                    nav.SetPageProviderService(navigationViewPageProvider);
                }
            }
            Loaded += SetPageServiceHandler;
        }
    }

    /// <summary>
    /// ウィンドウを表示します。
    /// 意図：起動後に MainWindow を表示する。RestoreWindowSettings で保存済みの位置・サイズを復元してから Show する。
    /// 必要性：App.xaml.cs から呼ばれ、テーマ適用後にちらつきなく表示するため、事前に RestoreWindowSettings を実行する。
    /// </summary>
    public void ShowWindow()
    {
        // テーマ適用と同じタイミングでウィンドウ位置とサイズを復元
        var settings = _windowSettingsService.GetSettings();
        var isMaximized = settings.State == WindowState.Maximized;
        
        // ウィンドウ位置とサイズを復元
        RestoreWindowSettings();
        
        // テーマカラーは既にApp.xaml.csのOnStartupで適用されているため、
        // ここでは再適用しない（ちらつきを防ぐため）
        
        // ウィンドウを表示（LoadedイベントでVisibilityがVisibleに設定されるまで非表示のまま）
        // これにより、テーマカラーが適用されてから表示されるためチラつきを防ぐ
        Show();
        WindowState = isMaximized ? WindowState.Maximized : WindowState.Normal;
    }

    /// <summary>
    /// ウィンドウを閉じます。
    /// 意図：INavigationWindow の CloseWindow 実装。外部からウィンドウを閉じる窓口を提供する（例：タスクトレイからの終了）。
    /// 必要性：直接 Close() を呼ぶとインターフェース経由での統一的な呼び出しができないため、このメソッドで公開する。
    /// </summary>
    public void CloseWindow() => Close();

    #endregion

    #region ウィンドウイベント

    internal void CaptureRestartPlacement(WindowSettings settings)
    {
        var bounds = WindowState == WindowState.Normal ? new Rect(Left, Top, ActualWidth, ActualHeight) : RestoreBounds;
        if (!bounds.IsEmpty && bounds.Width > 0 && bounds.Height > 0)
        {
            settings.Left = bounds.Left;
            settings.Top = bounds.Top;
            settings.Width = bounds.Width;
            settings.Height = bounds.Height;
        }
        settings.State = WindowState;
        settings.IsNavigationPaneOpen = !_temporaryNavigationPane && RootNavigation.IsPaneOpen;
    }

    /// <summary>
    /// ウィンドウが閉じられようとしているときに呼び出されます
    /// </summary>
    /// <param name="e">キャンセルイベント引数</param>
    protected override void OnClosing(System.ComponentModel.CancelEventArgs e)
    {
        var history = App.Services.GetService(typeof(UndoRedoService)) as UndoRedoService;
        if (history?.IsExecuting == true || BackgroundFileWork.IsRunning)
        {
            e.Cancel = true;
            if (!_closeAfterFileWorkRequested)
            {
                _closeAfterFileWorkRequested = true;
                _ = CloseAfterFileWorkAsync(history);
            }
            base.OnClosing(e);
            return;
        }
        // ウィンドウサイズと位置、テーマを一度のGetSettings呼び出しで保存（最適化）
        try
        {
            var settings = _windowSettingsService.GetSettings();
            
            // ウィンドウサイズと位置を保存（プロパティアクセスを最適化）
            var width = Width;
            var height = Height;
            var left = Left;
            var top = Top;
            var state = WindowState;
            
            settings.Width = width;
            settings.Height = height;
            settings.Left = left;
            settings.Top = top;
            settings.State = state;
            
            // 現在のテーマを保存（switch式で高速化）
            var currentTheme = ApplicationThemeManager.GetAppTheme();
            settings.Theme = currentTheme switch
            {
                ApplicationTheme.Light => "Light",
                ApplicationTheme.Dark => "Dark",
                _ => "System"
            };

            // ナビゲーションペインの開閉状態を保存
            if (RootNavigation != null)
            {
                settings.IsNavigationPaneOpen = !_temporaryNavigationPane && RootNavigation.IsPaneOpen;
            }
            
            // タブ情報を保存（キャッシュされたViewModelを使用して高速化）
            try
            {
                // キャッシュされたViewModelを使用（なければ取得してキャッシュ）
                if (_cachedExplorerPageViewModel == null)
                {
                    _cachedExplorerPageViewModel = App.Services.GetService(ExplorerPageViewModelType) as ViewModels.Pages.ExplorerPageViewModel;
                }
                
                if (_cachedExplorerPageViewModel != null)
                {
                    _cachedExplorerPageViewModel.SaveTabSession(settings);
                }
            }
            catch
            {
                // タブ情報の取得に失敗した場合は無視
            }

            // クイックアクセス（最近使用したフォルダー）を保存
            try
            {
                // キャッシュされたViewModelを使用（なければ取得してキャッシュ）
                if (_cachedExplorerPageViewModel == null)
                {
                    _cachedExplorerPageViewModel = App.Services.GetService(ExplorerPageViewModelType) as ViewModels.Pages.ExplorerPageViewModel;
                }

                var explorerVm = _cachedExplorerPageViewModel;
                if (explorerVm != null)
                {
                    var maxCount = settings.QuickAccessRecentFoldersMaxCount;
                    if (maxCount < 1) maxCount = 1;
                    if (maxCount > 10) maxCount = 10;

                    // アクティブタブを優先してマージ（重複は統合、回数は加算、最終アクセスは最大）
                    var merged = new Dictionary<string, Services.QuickAccessFolderUsage>(StringComparer.OrdinalIgnoreCase);

                    void MergeFrom(ViewModels.Pages.ExplorerViewModel? vm)
                    {
                        if (vm == null)
                            return;

                        foreach (var u in vm.GetQuickAccessRecentFolderPathsSnapshot())
                        {
                            if (u == null || string.IsNullOrWhiteSpace(u.Path))
                                continue;

                            var path = u.Path.Trim();
                            if (merged.TryGetValue(path, out var existing))
                            {
                                // 回数は加算（溢れは抑制）
                                var sum = (long)existing.AccessCount + (long)u.AccessCount;
                                existing.AccessCount = sum >= int.MaxValue ? int.MaxValue : (int)sum;
                                if (u.LastAccessedUtcTicks > existing.LastAccessedUtcTicks)
                                    existing.LastAccessedUtcTicks = u.LastAccessedUtcTicks;
                            }
                            else
                            {
                                merged[path] = new Services.QuickAccessFolderUsage
                                {
                                    Path = path,
                                    AccessCount = u.AccessCount < 1 ? 1 : u.AccessCount,
                                    LastAccessedUtcTicks = u.LastAccessedUtcTicks
                                };
                            }
                        }
                    }

                    // 1) アクティブなペイン/タブ
                    if (explorerVm.IsSplitPaneEnabled)
                    {
                        var activePane = explorerVm.ActivePane;
                        if (activePane == 0)
                        {
                            MergeFrom(explorerVm.SelectedLeftPaneTab?.ViewModel);
                            MergeFrom(explorerVm.SelectedRightPaneTab?.ViewModel);
                        }
                        else if (activePane == 2)
                        {
                            MergeFrom(explorerVm.SelectedRightPaneTab?.ViewModel);
                            MergeFrom(explorerVm.SelectedLeftPaneTab?.ViewModel);
                        }
                        else
                        {
                            MergeFrom(explorerVm.SelectedLeftPaneTab?.ViewModel);
                            MergeFrom(explorerVm.SelectedRightPaneTab?.ViewModel);
                        }

                        // 2) 残りのタブもマージ（左→右）
                        foreach (var tab in explorerVm.LeftPaneTabs)
                        {
                            MergeFrom(tab.ViewModel);
                        }
                        foreach (var tab in explorerVm.RightPaneTabs)
                        {
                            MergeFrom(tab.ViewModel);
                        }
                    }
                    else
                    {
                        MergeFrom(explorerVm.SelectedTab?.ViewModel);
                        foreach (var tab in explorerVm.Tabs)
                        {
                            MergeFrom(tab.ViewModel);
                        }
                    }

                    // 最終的に上位maxCountのみ保存
                    var ordered = merged.Values
                        .OrderByDescending(x => x.AccessCount)
                        .ThenByDescending(x => x.LastAccessedUtcTicks)
                        .ThenBy(x => x.Path, StringComparer.OrdinalIgnoreCase)
                        .Take(maxCount)
                        .ToList();

                    settings.QuickAccessFolderUsages = ordered;
                    settings.QuickAccessRecentFolderPaths = ordered.Select(x => x.Path).ToList(); // 互換用
                }
            }
            catch
            {
                // クイックアクセス保存に失敗しても閉じる処理は続行
            }
            
            _windowSettingsService.SaveSettings(settings);
        }
        catch
        {
            // エラーハンドリング：保存に失敗してもウィンドウの閉じる処理は続行
        }
        
        base.OnClosing(e);
        if (!e.Cancel && (Application.Current as App)?.Resident?.TryHide() == true)
            e.Cancel = true;
    }

    /// <summary>
    /// ウィンドウが閉じられたときに呼び出されます
    /// </summary>
    /// <param name="e">イベント引数</param>
    protected override void OnClosed(EventArgs e)
    {
        CutClipboardState.Current.Dispose();
        (Application.Current as App)?.PrepareForExit();
        UiInteractionGate.SetActive(false);
        base.OnClosed(e);

        // Make sure that closing this window will begin the process of closing the application.
        // Application.Currentは常に存在するため、nullチェックを削除して高速化
        Application.Current.Shutdown();
    }

    private async Task CloseAfterFileWorkAsync(UndoRedoService? history)
    {
        try
        {
            // OnClosingが戻る前に再帰的なCloseを呼ばない。
            await Dispatcher.Yield(DispatcherPriority.Background);
            while (history?.IsExecuting == true || BackgroundFileWork.IsRunning)
                await Task.WhenAll(history?.CurrentOperation ?? Task.CompletedTask, BackgroundFileWork.WaitForCompletionAsync());
            Close();
        }
        finally { _closeAfterFileWorkRequested = false; }
    }

    #endregion

    #region ウィンドウ設定管理

    internal void AttachTitleBarCommandBar(Controls.CommandBar commandBar)
    {
        TitleBarCommandHost.Content = commandBar;
        UpdateTitleBarCommandLayout();
    }

    internal void DetachTitleBarCommandBar(Controls.CommandBar commandBar)
    {
        if (ReferenceEquals(TitleBarCommandHost.Content, commandBar))
            TitleBarCommandHost.Content = null;
    }

    internal void AttachTabHistoryPage(Views.Pages.ExplorerPage page)
    {
        _tabHistoryPage = page;
        TabHistoryButtons.DataContext = page.ViewModel;
    }

    internal void DetachTabHistoryPage(Views.Pages.ExplorerPage page)
    {
        if (!ReferenceEquals(_tabHistoryPage, page)) return;
        _tabHistoryPage = null;
        TabHistoryButtons.DataContext = null;
    }

    private void TabHistoryButton_Click(object sender, RoutedEventArgs e) =>
        _tabHistoryPage?.NavigateTabHistory(sender == TabHistoryBackButton ? -1 : 1);

    private void UpdateTitleBarCommandLayout()
    {
        if (!TitleBar.IsLoaded) return;

        // Measure the existing template; do not duplicate the WPF-UI caption buttons.
        double titleRight = 48;
        if (TitleBar.Header is FrameworkElement header)
            titleRight = header.TransformToAncestor(RootGrid).Transform(new Point(header.ActualWidth, 0)).X;
        double captionLeft = TitleBar.ActualWidth;
        foreach (string name in CaptionButtonNames)
        {
            if (TitleBar.Template.FindName(name, TitleBar) is FrameworkElement button && button.IsVisible)
                captionLeft = Math.Min(captionLeft, button.TransformToAncestor(RootGrid).Transform(new Point()).X);
        }
        const double gap = 6;
        double historyLeft = titleRight + gap;
        double historyRight = historyLeft + TabHistoryBackButton.Width + TabHistoryForwardButton.Width;
        var margin = new Thickness(historyLeft, 0, 0, 0);
        if (TabHistoryButtons.Margin != margin) TabHistoryButtons.Margin = margin;
        bool historyFits = historyRight <= captionLeft;
        TabHistoryButtons.Visibility = historyFits ? Visibility.Visible : Visibility.Hidden;
        if (TitleBarCommandHost.Content is Controls.CommandBar commandBar)
            commandBar.SetTitleBarBounds(historyFits ? historyRight : titleRight, Math.Max(0, TitleBar.ActualWidth - captionLeft));
    }

    private void TitleBar_WndProcInvoked(object? sender, HwndProcEventArgs e)
    {
        if (e.Message != 0x0084) return;
        long coordinates = e.LParam.ToInt64();
        var point = new Point((short)(coordinates & 0xffff), (short)((coordinates >> 16) & 0xffff));
        if ((TabHistoryButtons.IsVisible && new Rect(TabHistoryButtons.RenderSize).Contains(TabHistoryButtons.PointFromScreen(point))) ||
            (TitleBarCommandHost.Content is Controls.CommandBar commandBar && commandBar.IsInteractiveAt(point)))
        {
            // FluentWindow uses CaptionHeight=0; TitleBar supplies its own HTCAPTION.
            // Override only interactive controls, leaving resize borders and caption buttons to WPF-UI.
            e.ReturnValue = new IntPtr(1); // HTCLIENT
            e.Handled = true;
        }
    }

    /// <summary>
    /// 保存されたウィンドウ設定を復元します。
    /// 設定ファイルの読み込みに失敗した場合は、ウィンドウサイズ・位置の復元は行わず、
    /// XAMLのデフォルト値のままにする（ユーザーの前回のウィンドウサイズが初期化されるのを防ぐ）。
    /// </summary>
    private void RestoreWindowSettings()
    {
        const double minWidth = 800;
        const double minHeight = 600;
        MinWidth = minWidth;
        MinHeight = minHeight;
        if (!_windowSettingsService.HasPersistedWindowSettings)
        {
            WindowStartupLocation = WindowStartupLocation.CenterScreen;
            return;
        }
        MainWindowPlacement.Apply(this, _windowSettingsService.GetSettings(),
            new Rect(SystemParameters.VirtualScreenLeft, SystemParameters.VirtualScreenTop,
                SystemParameters.VirtualScreenWidth, SystemParameters.VirtualScreenHeight), minWidth, minHeight);
    }


    /// <summary>
    /// ナビゲーションコントロールを取得します（明示的なインターフェース実装）
    /// </summary>
    /// <returns>ナビゲーションビュー</returns>
    /// <exception cref="NotImplementedException">常にスローされます</exception>
    INavigationView INavigationWindow.GetNavigation()
    {
        throw new NotImplementedException();
    }

    /// <summary>
    /// サービスプロバイダーを設定します
    /// </summary>
    /// <param name="serviceProvider">サービスプロバイダー</param>
    /// <exception cref="NotImplementedException">常にスローされます</exception>
    public void SetServiceProvider(IServiceProvider serviceProvider)
    {
        throw new NotImplementedException();
    }

    /// <summary>
    /// ビジュアルツリー内の指定された型の子要素を検索します
    /// </summary>
    /// <typeparam name="T">検索する型</typeparam>
    /// <param name="parent">親要素</param>
    /// <returns>見つかった要素、見つからない場合はnull</returns>
    private static T? FindVisualChild<T>(System.Windows.DependencyObject parent) where T : System.Windows.DependencyObject
    {
        if (parent == null)
            return null;

        for (int i = 0; i < System.Windows.Media.VisualTreeHelper.GetChildrenCount(parent); i++)
        {
            var child = System.Windows.Media.VisualTreeHelper.GetChild(parent, i);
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

    #endregion

    #region スタイル管理

    /// <summary>
    /// タブとListViewのスタイルを無効化してDynamicResourceの再評価を強制します
    /// </summary>
    /// <param name="window">対象のウィンドウ</param>
    public static void InvalidateTabAndListViewStyles(System.Windows.Window window)
    {
        var explorerPage = FindVisualChild<Views.Pages.ExplorerPage>(window);
        if (explorerPage == null)
            return;

        // ExplorerPageのキャッシュをクリアしてから背景色を更新
        // リフレクションを使用してprivateフィールドとメソッドにアクセス
        var explorerPageType = typeof(Views.Pages.ExplorerPage);
        
        // キャッシュフィールドをクリア
        var cachedLeftListViewField = explorerPageType.GetField("_cachedLeftListView", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance);
        var cachedRightListViewField = explorerPageType.GetField("_cachedRightListView", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance);
        var cachedSinglePaneListViewField = explorerPageType.GetField("_cachedSinglePaneListView", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance);
        
        if (cachedLeftListViewField != null)
            cachedLeftListViewField.SetValue(explorerPage, null);
        if (cachedRightListViewField != null)
            cachedRightListViewField.SetValue(explorerPage, null);
        if (cachedSinglePaneListViewField != null)
            cachedSinglePaneListViewField.SetValue(explorerPage, null);
        
        // UpdateListViewBackgroundColorsメソッドを呼び出して背景色を更新
        var updateMethod = explorerPageType.GetMethod(
            "UpdateListViewBackgroundColors", 
            System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance);
        if (updateMethod != null)
        {
            updateMethod.Invoke(explorerPage, null);
        }

        // TabControlとListViewを一度の走査で見つける（高速化）
        System.Windows.Controls.TabControl? tabControl = null;
        System.Windows.Controls.ListView? listView = null;
        
        FindTabControlAndListView(explorerPage, ref tabControl, ref listView);

        // TabControl内のすべてのTabItemのスタイルを無効化
        if (tabControl != null)
        {
            // プロパティをキャッシュして高速化
            var templateProperty = System.Windows.Controls.Control.TemplateProperty;
            tabControl.InvalidateProperty(templateProperty);
            InvalidateTabItems(tabControl);
        }

        // ListView内のすべてのListViewItemのスタイルを無効化
        if (listView != null)
        {
            // プロパティをキャッシュして高速化
            var itemContainerStyleProperty = System.Windows.Controls.ItemsControl.ItemContainerStyleProperty;
            var backgroundProperty = System.Windows.Controls.Control.BackgroundProperty;
            var styleProperty = System.Windows.FrameworkElement.StyleProperty;
            
            // ListView自体のプロパティも無効化
            listView.InvalidateProperty(itemContainerStyleProperty);
            listView.InvalidateProperty(backgroundProperty);
            listView.InvalidateProperty(styleProperty);
            
            // ListViewItem のスタイルも無効化
            InvalidateListViewItems(listView);
            
            // 仮想化されたアイテムも含めて、すべてのアイテムを強制的に再描画
            var itemsSource = listView.Items;
            if (itemsSource != null)
            {
                itemsSource.Refresh();
            }
            
            // レイアウトを強制的に更新
            listView.UpdateLayout();
        }
    }

    #endregion

    #region スタイル無効化ヘルパー

    /// <summary>
    /// ビジュアルツリーを走査してTabControlとListViewを見つけます
    /// </summary>
    private static void FindTabControlAndListView(
        System.Windows.DependencyObject parent,
        ref System.Windows.Controls.TabControl? tabControl,
        ref System.Windows.Controls.ListView? listView)
    {
        if (parent == null)
            return;

        // 両方見つかった場合は早期終了（ループの最初でチェックして高速化）
        if (tabControl != null && listView != null)
            return;

        var childrenCount = System.Windows.Media.VisualTreeHelper.GetChildrenCount(parent);
        for (int i = 0; i < childrenCount; i++)
        {
            // 両方見つかった場合は早期終了
            if (tabControl != null && listView != null)
                return;

            var child = System.Windows.Media.VisualTreeHelper.GetChild(parent, i);
            
            // 型チェックを最適化（if-elseの方がswitch式よりわずかに高速）
            if (tabControl == null && child is System.Windows.Controls.TabControl tc)
            {
                tabControl = tc;
            }
            else if (listView == null && child is System.Windows.Controls.ListView lv)
            {
                listView = lv;
            }

            // 再帰的に検索
            FindTabControlAndListView(child, ref tabControl, ref listView);
        }
    }

    /// <summary>
    /// TabControl内のすべてのTabItemのスタイルを無効化します
    /// </summary>
    private static void InvalidateTabItems(System.Windows.Controls.TabControl tabControl)
    {
        // プロパティをキャッシュして高速化（静的フィールドアクセスを削減）
        var styleProperty = System.Windows.FrameworkElement.StyleProperty;
        var backgroundProperty = System.Windows.Controls.TabItem.BackgroundProperty;
        
        // VisualTreeHelperをキャッシュ（メソッド呼び出しを削減）
        var childrenCount = System.Windows.Media.VisualTreeHelper.GetChildrenCount(tabControl);
        for (int i = 0; i < childrenCount; i++)
        {
            var child = System.Windows.Media.VisualTreeHelper.GetChild(tabControl, i);
            if (child is System.Windows.Controls.TabItem tabItem)
            {
                tabItem.InvalidateProperty(styleProperty);
                tabItem.InvalidateProperty(backgroundProperty);
            }
            
            // FindVisualChildの代わりに直接走査（高速化）
            var childChildrenCount = System.Windows.Media.VisualTreeHelper.GetChildrenCount(child);
            for (int j = 0; j < childChildrenCount; j++)
            {
                var grandChild = System.Windows.Media.VisualTreeHelper.GetChild(child, j);
                if (grandChild is System.Windows.Controls.Primitives.TabPanel tabPanel)
                {
                    var panelChildrenCount = System.Windows.Media.VisualTreeHelper.GetChildrenCount(tabPanel);
                    for (int k = 0; k < panelChildrenCount; k++)
                    {
                        var tabItemChild = System.Windows.Media.VisualTreeHelper.GetChild(tabPanel, k);
                        if (tabItemChild is System.Windows.Controls.TabItem tabItem2)
                        {
                            tabItem2.InvalidateProperty(styleProperty);
                            tabItem2.InvalidateProperty(backgroundProperty);
                        }
                    }
                }
            }
        }
    }

    /// <summary>
    /// ListView内のすべてのListViewItemのスタイルを無効化します
    /// </summary>
    private static void InvalidateListViewItems(System.Windows.Controls.ListView listView)
    {
        // プロパティをキャッシュして高速化
        var styleProperty = System.Windows.FrameworkElement.StyleProperty;
        var backgroundProperty = System.Windows.Controls.Control.BackgroundProperty;
        
        var childrenCount = System.Windows.Media.VisualTreeHelper.GetChildrenCount(listView);
        for (int i = 0; i < childrenCount; i++)
        {
            var child = System.Windows.Media.VisualTreeHelper.GetChild(listView, i);
            if (child is System.Windows.Controls.ListViewItem listViewItem)
            {
                listViewItem.InvalidateProperty(styleProperty);
                listViewItem.InvalidateProperty(backgroundProperty);
            }
        }
    }

    #endregion

    #region ナビゲーションイベント

    private void ShowFavorites(NavigationViewItem anchor)
    {
        _favoritesPopup ??= new Controls.FavoritesPopup(ViewModel.Favorites,
            ViewModel.NavigateToFavorite, ViewModel.OpenFavoriteInNewTab);
        _favoritesPopup.ShowAt(anchor);
    }

    /// <summary>
    /// ナビゲーションビューのアイテムが選択されたときに呼び出されます
    /// </summary>
    /// <param name="sender">イベントの送信元</param>
    /// <param name="args">ナビゲーションイベント引数</param>
    private void RootNavigation_ItemInvoked(object sender, object args)
    {
        // デバッグ: メソッドが呼び出されたことを確認
        
        // NavigationViewItemがクリックされた場合の処理
        // リフレクションを使用してInvokedItemContainerプロパティにアクセス（キャッシュを使用）
        var argsType = args.GetType();
        
        // キャッシュされた型と一致しない場合は、プロパティを再取得（ReferenceEqualsで高速化）
        if (!ReferenceEquals(_cachedArgsType, argsType))
        {
            _cachedArgsType = argsType;
            _cachedInvokedItemContainerProperty = argsType.GetProperty("InvokedItemContainer");
        }
        
        if (_cachedInvokedItemContainerProperty == null)
        {
            return;
        }
        
        var invokedItem = _cachedInvokedItemContainerProperty.GetValue(args) as NavigationViewItem;

        if (invokedItem?.MenuItems.Count == 0) EndNavigationOverlay();
        
        if (invokedItem?.Tag is not string tag)
        {
            return;
        }
        
        // tag:xxx は ExplorerViewModel 側で“タグ付き一覧”として解釈する（ここでは通常のパスと同じ扱いでOK）

        // 設定メニューアイテムがクリックされた場合、設定ウィンドウを開く
        if (tag == "SETTINGS")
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

                // SettingsViewModelを取得（拡張メソッドを使用）
                var settingsViewModel = App.Services.GetService<ViewModels.Pages.SettingsViewModel>();
                if (settingsViewModel == null)
                {
                    return;
                }
                
                
                // SettingsWindowを作成して表示
                var settingsWindow = new SettingsWindow(settingsViewModel)
                {
                    Owner = this
                };
                
                // メッセージフックを無効化してSettingsWindowの閉じるボタンが正常に動作するようにする
                // メッセージフックが有効な状態だと、WindowChromeの処理に影響を与え、
                // 閉じるボタンが押せなくなる問題が発生する
                DisableMessageHook();
                try
                {
                    settingsWindow.ShowDialog();
                }
                catch (Exception)
                {
                    throw;
                }
                finally
                {
                    // SettingsWindowが閉じた後、メッセージフックを再有効化
                    // Dispatcherで実行して、確実に再有効化されるようにする
                    Dispatcher.BeginInvoke(new System.Action(() =>
                    {
                        EnableMessageHook();
                    }), System.Windows.Threading.DispatcherPriority.Normal);
                }
                
            }
            catch (Exception)
            {
                throw;
            }
            return;
        }
        
        // グループやプレースホルダーなどはナビゲート対象ではない
        if (tag.EndsWith("_GROUP", StringComparison.Ordinal) ||
            tag.EndsWith("_PLACEHOLDER", StringComparison.Ordinal) ||
            tag == "TAGS_EMPTY" ||
            tag == "PINNED_GROUP" ||
            tag == "DRIVES_GROUP" ||
            tag == "CLOUD_DRIVES_GROUP")
        {
            return;
        }

        // HOME は空文字（ホーム）として扱い、それ以外はそのままパス（tag: / shell: / 通常パス）として渡す
        var pathToNavigate = tag == HomeTag ? string.Empty : tag;
        ViewModel.NavigateToPathInActivePane(pathToNavigate);
    }

    /// <summary>
    /// NavigationViewのペインが開かれたときに呼び出されます
    /// </summary>
    /// <param name="sender">イベントの送信元（NavigationView）</param>
    /// <param name="args">イベント引数</param>
    private void RootNavigation_PaneOpened(NavigationView sender, RoutedEventArgs args)
    {
        // コードから開閉した場合は、ユーザーによる開閉ではないため何もしない
        if (_isPaneOpenedOrClosedFromCode || _navigationOverlay?.IsChanging == true)
        {
            return;
        }

        // すべてのグループを展開
        ViewModel.ExpandAllGroups();

        // 開閉状態を保存
        try
        {
            var settings = _windowSettingsService.GetSettings();
            settings.IsNavigationPaneOpen = true;
            _windowSettingsService.SaveSettings(settings);
        }
        catch { /* 保存に失敗しても無視 */ }
    }

    /// <summary>
    /// NavigationViewのペインが閉じられたときに呼び出されます
    /// </summary>
    /// <param name="sender">イベントの送信元（NavigationView）</param>
    /// <param name="args">イベント引数</param>
    private void RootNavigation_PaneClosed(NavigationView sender, RoutedEventArgs args)
    {
        if (_temporaryNavigationPane && !_isPaneOpenedOrClosedFromCode && _navigationOverlay?.IsChanging != true)
        {
            EndNavigationOverlay();
            return;
        }
        // コードから開閉した場合は、ユーザーによる開閉ではないため何もしない
        if (_isPaneOpenedOrClosedFromCode || _navigationOverlay?.IsChanging == true)
        {
            return;
        }

        ViewModel.CollapseAllGroups();

        // 開閉状態を保存
        try
        {
            var settings = _windowSettingsService.GetSettings();
            settings.IsNavigationPaneOpen = false;
            _windowSettingsService.SaveSettings(settings);
        }
        catch { /* 保存に失敗しても無視 */ }
    }

    #endregion

    #region キーイベント

    /// <summary>
    /// ウィンドウでキーが押されたときに呼び出されます
    /// </summary>
    /// <param name="sender">イベントの送信元</param>
    /// <param name="e">キーイベント引数</param>
    /// <summary>
    /// PreviewKeyDownイベントハンドラー（F5キーを処理）
    /// </summary>
    private void MainWindow_PreviewKeyDown(object sender, KeyEventArgs e)
    {
        //// F5キーでListViewを最新化（F5はここでしか掴めない https://github.com/lepoco/wpfui/discussions/1641）
        //if (e.Key == Key.F5)
        //{
        //    // テキストボックスやエディットコントロールにフォーカスがあるf場合は処理しない
        //    var source = e.OriginalSource;
        //    if (source is System.Windows.Controls.TextBox or
        //        System.Windows.Controls.RichTextBox)
        //    {
        //        return;
        //    }

        //    // ViewModelをキャッシュから取得（なければ取得してキャッシュ）
        //    if (_cachedExplorerPageViewModel == null)
        //    {
        //        _cachedExplorerPageViewModel = App.Services.GetService(ExplorerPageViewModelType) as ViewModels.Pages.ExplorerPageViewModel;
        //    }

        //    if (_cachedExplorerPageViewModel != null)
        //    {
        //        if (_cachedExplorerPageViewModel.IsSplitPaneEnabled)
        //        {
        //            // 分割ペインモードの場合、左右両方のペインをリフレッシュ
        //            var leftTab = _cachedExplorerPageViewModel.SelectedLeftPaneTab;
        //            var rightTab = _cachedExplorerPageViewModel.SelectedRightPaneTab;

        //            if (leftTab?.ViewModel != null)
        //            {
        //                leftTab.ViewModel.Refresh();
        //            }

        //            if (rightTab?.ViewModel != null)
        //            {
        //                rightTab.ViewModel.Refresh();
        //            }
        //        }
        //        else
        //        {
        //            // 通常モード
        //            var targetTab = _cachedExplorerPageViewModel.SelectedTab;
        //            if (targetTab?.ViewModel != null)
        //            {
        //                targetTab.ViewModel.Refresh();
        //            }
        //        }
        //    }
        //    e.Handled = true;
        //}
    }

    private async void MainWindow_KeyDown(object sender, KeyEventArgs e)
    {
        // Ctrl+Zが押された場合、Undo操作を実行
        if (e.Key == Key.Z && (Keyboard.Modifiers & ModifierKeys.Control) == ModifierKeys.Control)
        {
            // テキストボックスやエディットコントロールにフォーカスがある場合は処理しない
            var source = e.OriginalSource;
            if (source is System.Windows.Controls.TextBox or 
                System.Windows.Controls.RichTextBox)
            {
                return;
            }

            // UndoRedoServiceを取得
            var undoRedoService = App.Services.GetService(typeof(Services.UndoRedoService)) as Services.UndoRedoService;
            if (undoRedoService != null && undoRedoService.CanUndo)
            {
                try
                {
                    // ViewModelをキャッシュから取得（なければ取得してキャッシュ）
                    if (_cachedExplorerPageViewModel == null)
                    {
                        _cachedExplorerPageViewModel = App.Services.GetService(ExplorerPageViewModelType) as ViewModels.Pages.ExplorerPageViewModel;
                    }

                    // Undo操作を実行
                    e.Handled = true;
                    if (await undoRedoService.UndoAsync())
                    {
                        // 成功した場合、現在のタブをリフレッシュ
                        if (_cachedExplorerPageViewModel != null)
                        {
                            ViewModels.Pages.ExplorerViewModel? targetViewModel = null;
                            
                            if (_cachedExplorerPageViewModel.IsSplitPaneEnabled)
                            {
                                // アクティブなペインのタブを取得
                                var activePane = _cachedExplorerPageViewModel.ActivePane;
                                if (activePane == 0) // 左ペイン
                                {
                                    targetViewModel = _cachedExplorerPageViewModel.SelectedLeftPaneTab?.ViewModel;
                                }
                                else if (activePane == 2) // 右ペイン
                                {
                                    targetViewModel = _cachedExplorerPageViewModel.SelectedRightPaneTab?.ViewModel;
                                }
                                else
                                {
                                    // アクティブペインが設定されていない場合は、左ペインを優先
                                    targetViewModel = _cachedExplorerPageViewModel.SelectedLeftPaneTab?.ViewModel 
                                        ?? _cachedExplorerPageViewModel.SelectedRightPaneTab?.ViewModel;
                                }
                            }
                            else
                            {
                                // 通常モード
                                targetViewModel = _cachedExplorerPageViewModel.SelectedTab?.ViewModel;
                            }

                            //if (targetViewModel != null)
                            //{
                            //    targetViewModel.RefreshCommand.Execute(null);
                            //}
                        }
                        e.Handled = true;
                        return;
                    }
                }
                catch
                {
                    // Undo操作で例外が発生した場合は何もしない
                    e.Handled = true;
                    return;
                }
            }
        }

        // Ctrl+Yが押された場合、Redo操作を実行
        if (e.Key == Key.Y && (Keyboard.Modifiers & ModifierKeys.Control) == ModifierKeys.Control)
        {
            // テキストボックスやエディットコントロールにフォーカスがある場合は処理しない
            var source = e.OriginalSource;
            if (source is System.Windows.Controls.TextBox or 
                System.Windows.Controls.RichTextBox)
            {
                return;
            }

            // UndoRedoServiceを取得
            var undoRedoService = App.Services.GetService(typeof(Services.UndoRedoService)) as Services.UndoRedoService;
            if (undoRedoService != null && undoRedoService.CanRedo)
            {
                try
                {
                    // ViewModelをキャッシュから取得（なければ取得してキャッシュ）
                    if (_cachedExplorerPageViewModel == null)
                    {
                        _cachedExplorerPageViewModel = App.Services.GetService(ExplorerPageViewModelType) as ViewModels.Pages.ExplorerPageViewModel;
                    }

                    // Redo操作を実行
                    e.Handled = true;
                    if (await undoRedoService.RedoAsync())
                    {
                        // 成功した場合、現在のタブをリフレッシュ
                        if (_cachedExplorerPageViewModel != null)
                        {
                            ViewModels.Pages.ExplorerViewModel? targetViewModel = null;
                            
                            if (_cachedExplorerPageViewModel.IsSplitPaneEnabled)
                            {
                                // アクティブなペインのタブを取得
                                var activePane = _cachedExplorerPageViewModel.ActivePane;
                                if (activePane == 0) // 左ペイン
                                {
                                    targetViewModel = _cachedExplorerPageViewModel.SelectedLeftPaneTab?.ViewModel;
                                }
                                else if (activePane == 2) // 右ペイン
                                {
                                    targetViewModel = _cachedExplorerPageViewModel.SelectedRightPaneTab?.ViewModel;
                                }
                                else
                                {
                                    // アクティブペインが設定されていない場合は、左ペインを優先
                                    targetViewModel = _cachedExplorerPageViewModel.SelectedLeftPaneTab?.ViewModel 
                                        ?? _cachedExplorerPageViewModel.SelectedRightPaneTab?.ViewModel;
                                }
                            }
                            else
                            {
                                // 通常モード
                                targetViewModel = _cachedExplorerPageViewModel.SelectedTab?.ViewModel;
                            }

                            //if (targetViewModel != null)
                            //{
                            //    targetViewModel.RefreshCommand.Execute(null);
                            //}
                        }
                        e.Handled = true;
                        return;
                    }
                }
                catch
                {
                    // Redo操作で例外が発生した場合は何もしない
                    e.Handled = true;
                    return;
                }
            }
        }

        // バックスペースキーが押された場合、戻るボタンと同じ動作をする
        if (e.Key != Key.Back)
            return;

        // テキストボックスやエディットコントロールにフォーカスがある場合は処理しない（switch式で高速化）
        var source2 = e.OriginalSource;
        if (source2 is System.Windows.Controls.TextBox or 
            System.Windows.Controls.TextBlock or 
            System.Windows.Controls.RichTextBox)
        {
            return;
        }

        if (FindVisualChild<Views.Pages.ExplorerPage>(this) is { IsVisible: true } explorerPage &&
            explorerPage.TryNavigateBackFromWindow())
        {
            e.Handled = true;
            return;
        }

        // ViewModelをキャッシュから取得（なければ取得してキャッシュ）
        if (_cachedExplorerPageViewModel == null)
        {
            _cachedExplorerPageViewModel = App.Services.GetService(ExplorerPageViewModelType) as ViewModels.Pages.ExplorerPageViewModel;
        }

        var selectedTab = _cachedExplorerPageViewModel?.SelectedTab;
        if (selectedTab?.ViewModel != null)
        {
            selectedTab.ViewModel.NavigateToParentCommand.Execute(null);
            e.Handled = true;
        }
    }

    #endregion

    #region メッセージフック

    /// <summary>
    /// ソース初期化時にメッセージフックを追加
    /// </summary>
    protected override void OnSourceInitialized(EventArgs e)
    {
        base.OnSourceInitialized(e);
        _hwndSource = (HwndSource)PresentationSource.FromVisual(this);
        if (_hwndSource != null)
        {
            _wndProcHook = WndProc;
            _hwndSource.AddHook(_wndProcHook);
            CutClipboardState.Current.Attach(_hwndSource);
        }
    }

    /// <summary>
    /// メッセージフックを一時的に無効化します（WindowChromeの処理を妨げないようにするため）。
    /// 意図：ドラッグ・リサイズ等で WindowChrome が Win32 メッセージを処理する直前に、自前のフックを外して通過させる。
    /// 必要性：フックを有効のままにすると WindowChrome の処理と競合し、ドラッグやリサイズが正しく動かない場合がある。
    /// </summary>
    public void DisableMessageHook()
    {
        if (_hwndSource != null && _wndProcHook != null)
        {
            _hwndSource.RemoveHook(_wndProcHook);
        }
    }

    /// <summary>
    /// メッセージフックを再有効化します。
    /// 意図：DisableMessageHook で無効化した後、処理完了時に再びフックを有効にして、F5 やコンテキストメニュー等の自前処理を再開する。
    /// 必要性：一時無効化の対として呼び出さないと、その後 F5 等のショートカットが効かなくなる。
    /// </summary>
    public void EnableMessageHook()
    {
        if (_hwndSource != null && _wndProcHook != null)
        {
            _hwndSource.AddHook(_wndProcHook);
        }
    }

    /// <summary>
    /// ウィンドウメッセージを処理（IContextMenu3のメッセージフック用）
    /// </summary>
    private IntPtr WndProc(IntPtr hwnd, int msg, IntPtr wParam, IntPtr lParam, ref bool handled)
    {
        if (UiInteractionGate.ProcessWindowMessage(msg)) // WM_ENTERSIZEMOVE / WM_EXITSIZEMOVE
        {
            handled = false;
            return IntPtr.Zero;
        }
        // =========================
        // ① WindowChrome / WPF が必須なものは即スキップ
        // =========================
        switch (msg)
        {
            // 非クライアント領域のメッセージを即座にスキップ
            // これらのメッセージはWindowChromeが処理する必要があるため、
            // メッセージフックで何も処理せず、即座に返す
            case 0x0084: // WM_NCHITTEST - WindowChromeが頻繁に呼び出す（マウス移動時に毎回呼ばれる）
            case 0x00A1: // WM_NCLBUTTONDOWN
            case 0x00A2: // WM_NCLBUTTONUP
            case 0x00A4: // WM_NCRBUTTONDOWN
            case 0x00A5: // WM_NCRBUTTONUP
            case 0x00A0: // WM_NCMOUSEMOVE
            case 0x02A2: // WM_NCMOUSELEAVE
            case 0x0086: // WM_NCACTIVATE
            case 0x0112: // WM_SYSCOMMAND
            case 0x0010: // WM_CLOSE
            case 0x0012: // WM_QUIT
            case 0x0006: // WM_ACTIVATE
            case 0x001C: // WM_ACTIVATEAPP
                // 重要: handledをfalseにして、WindowChromeに処理を委譲する
                // メッセージフックで何も処理せず、即座に返すことで、WindowChromeの処理を妨げない
                // メニュー表示中でも、これらのメッセージはWindowChromeに完全に委譲する
                handled = false;
                return IntPtr.Zero;
        }

        // =========================
        // ② メニュー系メッセージだけ処理
        // =========================
        const int WM_INITMENUPOPUP = 0x0117;
        const int WM_UNINITMENUPOPUP = 0x0125;
        const int WM_MENUSELECT = 0x011F;
        const int WM_DRAWITEM = 0x002B;
        const int WM_MEASUREITEM = 0x002C;
        const int WM_MENUCHAR = 0x0120;

        if (msg == WM_INITMENUPOPUP ||
            msg == WM_UNINITMENUPOPUP ||
            msg == WM_MENUSELECT ||
            msg == WM_DRAWITEM ||
            msg == WM_MEASUREITEM ||
            msg == WM_MENUCHAR)
        {
            var bg = FilesContextMenuWrapper.GetCurrentBackgroundMenu();

            bool bgHandled = false;
            IntPtr bgResult = IntPtr.Zero;
            if (bg != null)
                bgResult = bg.ForwardMenuMessage(hwnd, msg, wParam, lParam, ref bgHandled);

            bool svcHandled = false;
            IntPtr svcResult = ShellContextMenuService
                .ProcessWindowMessage(hwnd, msg, wParam, lParam, ref svcHandled);

            // ★ WM_MENUCHAR だけは戻り値が必要
            if (msg == WM_MENUCHAR)
            {
                handled = bgHandled || svcHandled;

                if (bgHandled && bgResult != IntPtr.Zero) return bgResult;
                if (svcHandled && svcResult != IntPtr.Zero) return svcResult;
                return IntPtr.Zero;
            }

            // ★ それ以外は Explorer と同じく止めない
            handled = false;
            return IntPtr.Zero;
        }

        // =========================
        // ③ それ以外は完全スルー
        // =========================
        handled = false;
        return IntPtr.Zero;
    }


    private static bool IsSubMenuOf(User32.SafeHMENU root, IntPtr target)
    {
        if (root.IsInvalid) return false;

        IntPtr rootPtr = root.DangerousGetHandle();
        if (rootPtr == target) return true;

        int count = User32.GetMenuItemCount(root);
        for (uint i = 0; i < count; i++)
        {
            var mii = new User32.MENUITEMINFO
            {
                cbSize = (uint)Marshal.SizeOf<User32.MENUITEMINFO>(),
                fMask = User32.MenuItemInfoMask.MIIM_SUBMENU
            };
            if (!User32.GetMenuItemInfo(root, i, true, ref mii)) continue;

            if (mii.hSubMenu != Vanara.PInvoke.HMENU.NULL)
            {
                var sub = new User32.SafeHMENU((IntPtr)mii.hSubMenu, false);
                if (sub.DangerousGetHandle() == target) return true;
                if (IsSubMenuOf(sub, target)) return true;
            }
        }
        return false;
    }

    #endregion

    #region 背景画像管理

    /// <summary>
    /// 起動時に背景画像を読み込みます
    /// </summary>
    private async Task LoadBackgroundImageAsync()
    {
        var revision = ++_backgroundImageRevision;
        var settings = _windowSettingsService.GetSettings();
        if (!string.IsNullOrEmpty(settings.BackgroundImagePath))
        {
            var opacity = settings.BackgroundImageOpacity;
            var stretch = Enum.TryParse<BackgroundImageStretch>(settings.BackgroundImageStretch, out var s) ? s : BackgroundImageStretch.FitToWindow;
            var vAlign = Enum.TryParse<BackgroundImageAlignment>(settings.BackgroundImageVerticalAlignment, out var va) ? va : BackgroundImageAlignment.Center;
            var hAlign = Enum.TryParse<BackgroundImageAlignment>(settings.BackgroundImageHorizontalAlignment, out var ha) ? ha : BackgroundImageAlignment.Center;

            var imagePath = settings.BackgroundImagePath;
            var bitmap = await Task.Run(() => CreateFrozenBitmap(imagePath)).ConfigureAwait(false);
            if (bitmap == null)
            {
                return;
            }

            await Dispatcher.InvokeAsync(() =>
            {
                // 読み込み中に変更・解除された背景を古い設定で上書きしない。
                if (revision != _backgroundImageRevision)
                    return;

                ApplyBackgroundImageCore(bitmap, opacity, stretch, vAlign, hAlign);
            }, DispatcherPriority.Background);
        }
    }

    /// <summary>
    /// ウィンドウサイズ変更時に背景画像を更新します（HalfSizeの場合）
    /// </summary>
    private void MainWindow_SizeChanged(object sender, SizeChangedEventArgs e)
    {
        var settings = _windowSettingsService.GetSettings();
        if (!string.IsNullOrEmpty(settings.BackgroundImagePath))
        {
            var stretch = Enum.TryParse<BackgroundImageStretch>(settings.BackgroundImageStretch, out var s) ? s : BackgroundImageStretch.FitToWindow;
            if (stretch == BackgroundImageStretch.HalfSize)
            {
                var opacity = settings.BackgroundImageOpacity;
                var vAlign = Enum.TryParse<BackgroundImageAlignment>(settings.BackgroundImageVerticalAlignment, out var va) ? va : BackgroundImageAlignment.Center;
                var hAlign = Enum.TryParse<BackgroundImageAlignment>(settings.BackgroundImageHorizontalAlignment, out var ha) ? ha : BackgroundImageAlignment.Center;
                
                ApplyBackgroundImage(settings.BackgroundImagePath, opacity, stretch, vAlign, hAlign);
            }
        }

        // ナビゲーションペインの開閉状態は保存/復元で管理するため、
        // ウィンドウ幅による自動開閉は行わない（ユーザーの開閉状態を保持）
    }

    /// <summary>
    /// 背景画像を適用します
    /// </summary>
    /// <param name="imagePath">画像ファイルのパス</param>
    /// <param name="opacity">不透明度（0.0～1.0）</param>
    /// <param name="stretch">画像の調整方法</param>
    /// <param name="verticalAlignment">垂直方向の配置</param>
    /// <param name="horizontalAlignment">水平方向の配置</param>
    public void ApplyBackgroundImage(
        string? imagePath,
        double opacity,
        BackgroundImageStretch stretch,
        BackgroundImageAlignment verticalAlignment,
        BackgroundImageAlignment horizontalAlignment)
    {
        ++_backgroundImageRevision;
        var backgroundImageBrush = BackgroundImageBrush;
        var backgroundImageOverlayBrush = BackgroundImageOverlayBrush;
        
        if (backgroundImageBrush == null || backgroundImageOverlayBrush == null)
            return;

        if (string.IsNullOrEmpty(imagePath) || !File.Exists(imagePath))
        {
            // 画像が設定されていない、またはファイルが存在しない場合は背景をクリア
            backgroundImageBrush.ImageSource = null;
            backgroundImageOverlayBrush.ImageSource = null;
            backgroundImageOverlayBrush.Opacity = 0.0;
            return;
        }

        try
        {
            var bitmap = CreateFrozenBitmap(imagePath);
            if (bitmap == null)
            {
                backgroundImageBrush.ImageSource = null;
                backgroundImageOverlayBrush.ImageSource = null;
                backgroundImageOverlayBrush.Opacity = 0.0;
                return;
            }

            ApplyBackgroundImageCore(bitmap, opacity, stretch, verticalAlignment, horizontalAlignment);
        }
        catch
        {
            // 画像の読み込みに失敗した場合は背景をクリア
            backgroundImageBrush.ImageSource = null;
            backgroundImageOverlayBrush.ImageSource = null;
            backgroundImageOverlayBrush.Opacity = 0.0;
        }
    }

    private static BitmapImage? CreateFrozenBitmap(string imagePath)
    {
        try
        {
            if (string.IsNullOrEmpty(imagePath) || !File.Exists(imagePath))
            {
                return null;
            }

            using var stream = new FileStream(imagePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
            var bitmap = new BitmapImage();
            bitmap.BeginInit();
            bitmap.CacheOption = BitmapCacheOption.OnLoad;
            bitmap.StreamSource = stream;
            bitmap.EndInit();
            bitmap.Freeze();
            return bitmap;
        }
        catch
        {
            return null;
        }
    }

    private void ApplyBackgroundImageCore(
        BitmapImage bitmap,
        double opacity,
        BackgroundImageStretch stretch,
        BackgroundImageAlignment verticalAlignment,
        BackgroundImageAlignment horizontalAlignment)
    {
        var backgroundImageBrush = BackgroundImageBrush;
        var backgroundImageOverlayBrush = BackgroundImageOverlayBrush;

        if (backgroundImageBrush == null || backgroundImageOverlayBrush == null)
            return;

        // Stretchプロパティを計算
        var stretchValue = stretch switch
        {
            BackgroundImageStretch.FitToWindow => Stretch.Uniform,
            BackgroundImageStretch.Fill => Stretch.UniformToFill,
            BackgroundImageStretch.Tile => Stretch.None,
            BackgroundImageStretch.None => Stretch.None,
            BackgroundImageStretch.HalfSize => Stretch.Uniform,
            _ => Stretch.Uniform
        };

        // AlignmentXプロパティを計算（水平方向）
        var alignmentX = horizontalAlignment switch
        {
            BackgroundImageAlignment.Start => AlignmentX.Left,
            BackgroundImageAlignment.Center => AlignmentX.Center,
            BackgroundImageAlignment.End => AlignmentX.Right,
            _ => AlignmentX.Center
        };

        // AlignmentYプロパティを計算（垂直方向）
        var alignmentY = verticalAlignment switch
        {
            BackgroundImageAlignment.Start => AlignmentY.Top,
            BackgroundImageAlignment.Center => AlignmentY.Center,
            BackgroundImageAlignment.End => AlignmentY.Bottom,
            _ => AlignmentY.Center
        };

        // TileModeを計算
        var tileMode = stretch == BackgroundImageStretch.Tile ? TileMode.Tile : TileMode.None;

        // 両レイヤーに不透明度を反映し、0では背景画像を完全に隠す。
        opacity = double.IsFinite(opacity) ? Math.Clamp(opacity, 0.0, 1.0) : 1.0;
        backgroundImageBrush.Opacity = opacity;
        backgroundImageBrush.ImageSource = bitmap;
        backgroundImageBrush.Stretch = stretchValue;
        backgroundImageBrush.AlignmentX = alignmentX;
        backgroundImageBrush.AlignmentY = alignmentY;
        backgroundImageBrush.TileMode = tileMode;

        // HalfSizeの場合、ViewportとViewboxUnitsを設定してサイズを制御
        if (stretch == BackgroundImageStretch.HalfSize)
        {
            var windowWidth = ActualWidth > 0 ? ActualWidth : Width;
            var windowHeight = ActualHeight > 0 ? ActualHeight : Height;
            var targetHeight = windowHeight / 2.0;

            // 画像のアスペクト比を取得
            var imageAspectRatio = bitmap.PixelWidth > 0 && bitmap.PixelHeight > 0
                ? (double)bitmap.PixelWidth / bitmap.PixelHeight
                : 1.0;

            // アスペクト比を維持した幅を計算
            var targetWidth = targetHeight * imageAspectRatio;

            // 配置に応じてViewportの位置を計算
            double viewportX = 0;
            double viewportY = 0;

            // 水平方向の配置
            switch (horizontalAlignment)
            {
                case BackgroundImageAlignment.Start:
                    viewportX = 0;
                    break;
                case BackgroundImageAlignment.Center:
                    viewportX = (windowWidth - targetWidth) / 2.0;
                    break;
                case BackgroundImageAlignment.End:
                    viewportX = windowWidth - targetWidth;
                    break;
            }

            // 垂直方向の配置
            switch (verticalAlignment)
            {
                case BackgroundImageAlignment.Start:
                    viewportY = 0;
                    break;
                case BackgroundImageAlignment.Center:
                    viewportY = (windowHeight - targetHeight) / 2.0;
                    break;
                case BackgroundImageAlignment.End:
                    viewportY = windowHeight - targetHeight;
                    break;
            }

            // ViewportUnitsをAbsoluteに設定して、絶対サイズで表示
            backgroundImageBrush.ViewportUnits = BrushMappingMode.Absolute;
            backgroundImageBrush.Viewport = new Rect(viewportX, viewportY, targetWidth, targetHeight);
            backgroundImageBrush.ViewboxUnits = BrushMappingMode.Absolute;
            backgroundImageBrush.Viewbox = new Rect(0, 0, bitmap.PixelWidth, bitmap.PixelHeight);
        }
        else
        {
            // 通常の場合はViewportとViewboxをリセット
            backgroundImageBrush.ViewportUnits = BrushMappingMode.RelativeToBoundingBox;
            backgroundImageBrush.Viewport = new Rect(0, 0, 1, 1);
            backgroundImageBrush.ViewboxUnits = BrushMappingMode.RelativeToBoundingBox;
            backgroundImageBrush.Viewbox = new Rect(0, 0, 1, 1);
        }

        // 最上層のオーバーレイ画像を設定（アルファブレンド透過用）
        backgroundImageOverlayBrush.Opacity = opacity;
        backgroundImageOverlayBrush.ImageSource = bitmap;
        backgroundImageOverlayBrush.Stretch = stretchValue;
        backgroundImageOverlayBrush.AlignmentX = alignmentX;
        backgroundImageOverlayBrush.AlignmentY = alignmentY;
        backgroundImageOverlayBrush.TileMode = tileMode;

        // HalfSizeの場合、ViewportとViewboxUnitsを設定してサイズを制御
        if (stretch == BackgroundImageStretch.HalfSize)
        {
            var windowWidth = ActualWidth > 0 ? ActualWidth : Width;
            var windowHeight = ActualHeight > 0 ? ActualHeight : Height;
            var targetHeight = windowHeight / 2.0;

            // 画像のアスペクト比を取得
            var imageAspectRatio = bitmap.PixelWidth > 0 && bitmap.PixelHeight > 0
                ? (double)bitmap.PixelWidth / bitmap.PixelHeight
                : 1.0;

            // アスペクト比を維持した幅を計算
            var targetWidth = targetHeight * imageAspectRatio;

            // 配置に応じてViewportの位置を計算
            double viewportX = 0;
            double viewportY = 0;

            // 水平方向の配置
            switch (horizontalAlignment)
            {
                case BackgroundImageAlignment.Start:
                    viewportX = 0;
                    break;
                case BackgroundImageAlignment.Center:
                    viewportX = (windowWidth - targetWidth) / 2.0;
                    break;
                case BackgroundImageAlignment.End:
                    viewportX = windowWidth - targetWidth;
                    break;
            }

            // 垂直方向の配置
            switch (verticalAlignment)
            {
                case BackgroundImageAlignment.Start:
                    viewportY = 0;
                    break;
                case BackgroundImageAlignment.Center:
                    viewportY = (windowHeight - targetHeight) / 2.0;
                    break;
                case BackgroundImageAlignment.End:
                    viewportY = windowHeight - targetHeight;
                    break;
            }

            // ViewportUnitsをAbsoluteに設定して、絶対サイズで表示
            backgroundImageOverlayBrush.ViewportUnits = BrushMappingMode.Absolute;
            backgroundImageOverlayBrush.Viewport = new Rect(viewportX, viewportY, targetWidth, targetHeight);
            backgroundImageOverlayBrush.ViewboxUnits = BrushMappingMode.Absolute;
            backgroundImageOverlayBrush.Viewbox = new Rect(0, 0, bitmap.PixelWidth, bitmap.PixelHeight);
        }
        else
        {
            // 通常の場合はViewportとViewboxをリセット
            backgroundImageOverlayBrush.ViewportUnits = BrushMappingMode.RelativeToBoundingBox;
            backgroundImageOverlayBrush.Viewport = new Rect(0, 0, 1, 1);
            backgroundImageOverlayBrush.ViewboxUnits = BrushMappingMode.RelativeToBoundingBox;
            backgroundImageOverlayBrush.Viewbox = new Rect(0, 0, 1, 1);
        }
    }

    #endregion

}

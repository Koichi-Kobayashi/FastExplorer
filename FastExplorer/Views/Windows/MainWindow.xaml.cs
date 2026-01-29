using FastExplorer.Controls;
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
/// メインウィンドウを表すクラス
/// </summary>
public partial class MainWindow : INavigationWindow
{
    #region フィールド

    private readonly WindowSettingsService _windowSettingsService;
    private readonly INavigationService _navigationService;
    private HwndSource? _hwndSource;
    private HwndSourceHook? _wndProcHook; // メッセージフックの参照を保持
    
    // リフレクション結果をキャッシュ（パフォーマンス向上）
    private static PropertyInfo? _cachedInvokedItemContainerProperty;
    private static Type? _cachedArgsType;
    
    // ViewModelをキャッシュ（パフォーマンス向上）
    private ViewModels.Pages.ExplorerPageViewModel? _cachedExplorerPageViewModel;
    
    // 文字列定数（パフォーマンス向上）
    private const string HomeTag = "HOME";
    
    // 画面サイズをキャッシュ（パフォーマンス向上）
    private static double? _cachedScreenWidth;
    private static double? _cachedScreenHeight;
    
    // 型をキャッシュ（パフォーマンス向上）
    private static readonly Type ExplorerPageType = typeof(Views.Pages.ExplorerPage);
    private static readonly Type ExplorerPageViewModelType = typeof(ViewModels.Pages.ExplorerPageViewModel);

    // 開閉状態
    private bool _isPaneOpenedOrClosedFromCode;

    // CommandBarService
    private readonly CommandBarService? _commandBarService;

    #endregion

    #region プロパティ

    /// <summary>
    /// メインウィンドウのViewModelを取得します
    /// </summary>
    public MainWindowViewModel ViewModel { get; }

    #endregion

    #region コンストラクタ

    /// <summary>
    /// <see cref="MainWindow"/>クラスの新しいインスタンスを初期化します
    /// </summary>
    /// <param name="viewModel">メインウィンドウのViewModel</param>
    /// <param name="navigationViewPageProvider">ナビゲーションビューページプロバイダー</param>
    /// <param name="navigationService">ナビゲーションサービス</param>
    /// <param name="windowSettingsService">ウィンドウ設定サービス</param>
    public MainWindow(
        MainWindowViewModel viewModel,
        INavigationViewPageProvider navigationViewPageProvider,
        INavigationService navigationService,
        WindowSettingsService windowSettingsService
    )
    {
        InitializeComponent();
        DebugKeyEventTracer.Attach(this);

        ViewModel = viewModel;
        DataContext = this;
        _windowSettingsService = windowSettingsService;
        _navigationService = navigationService;

        // CommandBarServiceを初期化
        var fileSystemService = App.Services.GetService(typeof(FileSystemService)) as FileSystemService;
        if (fileSystemService != null)
        {
            _commandBarService = new CommandBarService(fileSystemService);
            CommandBarControl.SetCommandBarService(_commandBarService);
            // イベントを購読
            _commandBarService.NavigationRequested += CommandBarService_NavigationRequested;
            _commandBarService.NewTabRequested += CommandBarService_NewTabRequested;
            _commandBarService.RefreshRequested += CommandBarService_RefreshRequested;
            _commandBarService.ViewModeChangeRequested += CommandBarService_ViewModeChangeRequested;
            _commandBarService.SortChangeRequested += CommandBarService_SortChangeRequested;
            _commandBarService.FilterRequested += CommandBarService_FilterRequested;
            _commandBarService.SelectionRequested += CommandBarService_SelectionRequested;
            _commandBarService.ToggleHiddenRequested += CommandBarService_ToggleHiddenRequested;
        }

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
                LoadBackgroundImage();
            }));
            
            // テーマカラーはApp.xaml.csのApplyThemeColorOnStartupで適用されるため、
            // ここではタブとListViewのスタイルを無効化するだけ（起動時のテーマ復元を確実にするため）
            // タブとListViewの選択中の色を更新するため、スタイルを無効化してDynamicResourceの再評価を強制
            // ContentRenderedイベントで実行（確実にExplorerPageが読み込まれた後）
            void ContentRenderedHandler(object? s, EventArgs e)
            {
                ContentRendered -= ContentRenderedHandler;
                // 遅延実行して起動を高速化（静的メソッド参照を使用してメモリアロケーションを削減）
                var window = this;
                _ = Dispatcher.BeginInvoke(DispatcherPriority.Background, new System.Action(() =>
                {
                    InvalidateTabAndListViewStyles(window);
                    
                    // コマンドバーの初期化
                    InitializeCommandBarBindings();
                }));
            }
            ContentRendered += ContentRenderedHandler;
            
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
    /// ナビゲーションコントロールを取得します
    /// </summary>
    /// <returns>ナビゲーションビュー</returns>
    public INavigationView GetNavigation() => RootNavigation;

    /// <summary>
    /// 指定されたページタイプにナビゲートします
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
    /// ページサービスを設定します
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
    /// ウィンドウを表示します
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
    /// ウィンドウを閉じます
    /// </summary>
    public void CloseWindow() => Close();

    #endregion

    #region ウィンドウイベント

    /// <summary>
    /// ウィンドウが閉じられようとしているときに呼び出されます
    /// </summary>
    /// <param name="e">キャンセルイベント引数</param>
    protected override void OnClosing(System.ComponentModel.CancelEventArgs e)
    {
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
                    if (_cachedExplorerPageViewModel.IsSplitPaneEnabled)
                    {
                        // 分割ペインモードの場合、左右のペインのタブ情報をそれぞれ保存
                        var leftPaneTabs = _cachedExplorerPageViewModel.LeftPaneTabs;
                        var leftPaneTabPaths = new System.Collections.Generic.List<string>(leftPaneTabs.Count);
                        foreach (var tab in leftPaneTabs)
                        {
                            leftPaneTabPaths.Add(tab.CurrentPath ?? string.Empty);
                        }
                        settings.LeftPaneTabPaths = leftPaneTabPaths;

                        var rightPaneTabs = _cachedExplorerPageViewModel.RightPaneTabs;
                        var rightPaneTabPaths = new System.Collections.Generic.List<string>(rightPaneTabs.Count);
                        foreach (var tab in rightPaneTabs)
                        {
                            rightPaneTabPaths.Add(tab.CurrentPath ?? string.Empty);
                        }
                        settings.RightPaneTabPaths = rightPaneTabPaths;
                    }
                    else
                    {
                        // 通常モードの場合、従来通り
                        var tabs = _cachedExplorerPageViewModel.Tabs;
                        var tabPaths = new System.Collections.Generic.List<string>(tabs.Count);
                        foreach (var tab in tabs)
                        {
                            // CurrentPathが空の場合はホームなので、空文字列として保存
                            tabPaths.Add(tab.CurrentPath ?? string.Empty);
                        }
                        settings.TabPaths = tabPaths;
                    }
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
    }

    /// <summary>
    /// ウィンドウが閉じられたときに呼び出されます
    /// </summary>
    /// <param name="e">イベント引数</param>
    protected override void OnClosed(EventArgs e)
    {
        base.OnClosed(e);

        // Make sure that closing this window will begin the process of closing the application.
        // Application.Currentは常に存在するため、nullチェックを削除して高速化
        Application.Current.Shutdown();
    }

    #endregion

    #region ウィンドウ設定管理

    /// <summary>
    /// 保存されたウィンドウ設定を復元します
    /// </summary>
    private void RestoreWindowSettings()
    {
        var settings = _windowSettingsService.GetSettings();
        
        // 最小サイズを設定（保存された値が小さすぎる場合に備えて）
        const double minWidth = 800;
        const double minHeight = 600;
        MinWidth = minWidth;
        MinHeight = minHeight;

        // ウィンドウサイズを復元
        var width = settings.Width;
        var height = settings.Height;
        if (width >= minWidth && height >= minHeight)
        {
            Width = width;
            Height = height;
        }

        // ウィンドウ位置を復元（有効な値の場合のみ）
        var left = settings.Left;
        var top = settings.Top;
        
        // 早期リターンで不要な処理をスキップ（高速化）
        if (double.IsNaN(left) || double.IsNaN(top))
        {
            WindowStartupLocation = WindowStartupLocation.CenterScreen;
            return;
        }
        
        // 画面の範囲内にあることを確認（キャッシュを使用）
        if (!_cachedScreenWidth.HasValue || !_cachedScreenHeight.HasValue)
        {
            _cachedScreenWidth = SystemParameters.PrimaryScreenWidth;
            _cachedScreenHeight = SystemParameters.PrimaryScreenHeight;
        }
        
        var screenWidth = _cachedScreenWidth.Value;
        var screenHeight = _cachedScreenHeight.Value;
        
        if (left >= 0 && left < screenWidth && top >= 0 && top < screenHeight)
        {
            Left = left;
            Top = top;
            WindowStartupLocation = WindowStartupLocation.Manual;
        }
        else
        {
            WindowStartupLocation = WindowStartupLocation.CenterScreen;
        }

        // ウィンドウ状態を復元（起動時は復元しない）
        // ShowWindow()でNormalに設定されるため、ここでは復元しない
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
        if (_isPaneOpenedOrClosedFromCode)
        {
            return;
        }

        // すべてのグループを展開
        ViewModel.ExpandAllGroups();
    }

    /// <summary>
    /// NavigationViewのペインが閉じられたときに呼び出されます
    /// </summary>
    /// <param name="sender">イベントの送信元（NavigationView）</param>
    /// <param name="args">イベント引数</param>
    private void RootNavigation_PaneClosed(NavigationView sender, RoutedEventArgs args)
    {
        // コードから開閉した場合は、ユーザーによる開閉ではないため何もしない
        if (_isPaneOpenedOrClosedFromCode)
        {
            return;
        }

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

    private void MainWindow_KeyDown(object sender, KeyEventArgs e)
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
                    if (undoRedoService.Undo())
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
                    if (undoRedoService.Redo())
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
        }
    }

    /// <summary>
    /// メッセージフックを一時的に無効化します（WindowChromeの処理を妨げないようにするため）
    /// </summary>
    public void DisableMessageHook()
    {
        if (_hwndSource != null && _wndProcHook != null)
        {
            _hwndSource.RemoveHook(_wndProcHook);
        }
    }

    /// <summary>
    /// メッセージフックを再有効化します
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
    private void LoadBackgroundImage()
    {
        var settings = _windowSettingsService.GetSettings();
        if (!string.IsNullOrEmpty(settings.BackgroundImagePath))
        {
            var opacity = settings.BackgroundImageOpacity;
            var stretch = Enum.TryParse<BackgroundImageStretch>(settings.BackgroundImageStretch, out var s) ? s : BackgroundImageStretch.FitToWindow;
            var vAlign = Enum.TryParse<BackgroundImageAlignment>(settings.BackgroundImageVerticalAlignment, out var va) ? va : BackgroundImageAlignment.Center;
            var hAlign = Enum.TryParse<BackgroundImageAlignment>(settings.BackgroundImageHorizontalAlignment, out var ha) ? ha : BackgroundImageAlignment.Center;
            
            ApplyBackgroundImage(settings.BackgroundImagePath, opacity, stretch, vAlign, hAlign);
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

        // ウィンドウ幅に応じてナビゲーションペインを自動的に開閉
        var shouldOpenPane = e.NewSize.Width > 1200;
        _isPaneOpenedOrClosedFromCode = true;
        RootNavigation.SetCurrentValue(NavigationView.IsPaneOpenProperty, shouldOpenPane);
        _isPaneOpenedOrClosedFromCode = false;
        
        // ペインを開いた場合、すべてのグループを展開
        if (shouldOpenPane)
        {
            ViewModel.ExpandAllGroups();
        }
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
            // 画像を読み込む
            var bitmap = new BitmapImage();
            bitmap.BeginInit();
            bitmap.UriSource = new Uri(imagePath, UriKind.Absolute);
            bitmap.CacheOption = BitmapCacheOption.OnLoad;
            bitmap.EndInit();
            bitmap.Freeze();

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

            // 最下層の背景画像を設定（完全な不透明度で表示）
            backgroundImageBrush.ImageSource = bitmap;
            backgroundImageBrush.Opacity = 1.0;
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
            backgroundImageOverlayBrush.ImageSource = bitmap;
            backgroundImageOverlayBrush.Opacity = opacity;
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
        catch
        {
            // 画像の読み込みに失敗した場合は背景をクリア
            backgroundImageBrush.ImageSource = null;
            backgroundImageOverlayBrush.ImageSource = null;
            backgroundImageOverlayBrush.Opacity = 0.0;
        }
    }

    #endregion

    #region コマンドバー イベントハンドラ

    /// <summary>
    /// コマンドバーのバインディングを初期化します
    /// </summary>
    private void InitializeCommandBarBindings()
    {
        if (_cachedExplorerPageViewModel == null)
        {
            _cachedExplorerPageViewModel = App.Services.GetService(ExplorerPageViewModelType) as ViewModels.Pages.ExplorerPageViewModel;
        }

        if (_cachedExplorerPageViewModel == null) return;

        // 初期値を設定
        UpdateCommandBarCurrentPath();

        // ViewModelの変更を監視
        _cachedExplorerPageViewModel.PropertyChanged += (s, e) =>
        {
            if (e.PropertyName == nameof(ViewModels.Pages.ExplorerPageViewModel.IsSplitPaneEnabled) ||
                e.PropertyName == nameof(ViewModels.Pages.ExplorerPageViewModel.SelectedLeftPaneTab) ||
                e.PropertyName == nameof(ViewModels.Pages.ExplorerPageViewModel.SelectedRightPaneTab) ||
                e.PropertyName == nameof(ViewModels.Pages.ExplorerPageViewModel.SelectedTab) ||
                e.PropertyName == nameof(ViewModels.Pages.ExplorerPageViewModel.ActivePane))
            {
                Dispatcher.BeginInvoke(DispatcherPriority.Background, new System.Action(() =>
                {
                    UpdateCommandBarCurrentPath();
                }));
            }
        };

        // 各タブのViewModelのCurrentPath変更も監視
        SubscribeToTabViewModelChanges();
    }

    /// <summary>
    /// タブのViewModelの変更を監視します
    /// </summary>
    private void SubscribeToTabViewModelChanges()
    {
        if (_cachedExplorerPageViewModel == null) return;

        // 選択タブのViewModelのPropertyChangedを監視
        void SubscribeToTab(ExplorerTab? tab)
        {
            if (tab?.ViewModel == null) return;
            tab.ViewModel.PropertyChanged += (s, e) =>
            {
                if (e.PropertyName == nameof(ViewModels.Pages.ExplorerViewModel.CurrentPath))
                {
                    Dispatcher.BeginInvoke(DispatcherPriority.Background, new System.Action(() =>
                    {
                        UpdateCommandBarCurrentPath();
                    }));
                }
            };
        }

        // 現在の選択タブを購読
        if (_cachedExplorerPageViewModel.IsSplitPaneEnabled)
        {
            SubscribeToTab(_cachedExplorerPageViewModel.SelectedLeftPaneTab);
            SubscribeToTab(_cachedExplorerPageViewModel.SelectedRightPaneTab);
        }
        else
        {
            SubscribeToTab(_cachedExplorerPageViewModel.SelectedTab);
        }

        // タブ変更時に再購読
        _cachedExplorerPageViewModel.PropertyChanged += (s, e) =>
        {
            if (e.PropertyName == nameof(ViewModels.Pages.ExplorerPageViewModel.SelectedLeftPaneTab) ||
                e.PropertyName == nameof(ViewModels.Pages.ExplorerPageViewModel.SelectedRightPaneTab) ||
                e.PropertyName == nameof(ViewModels.Pages.ExplorerPageViewModel.SelectedTab))
            {
                if (_cachedExplorerPageViewModel.IsSplitPaneEnabled)
                {
                    SubscribeToTab(_cachedExplorerPageViewModel.SelectedLeftPaneTab);
                    SubscribeToTab(_cachedExplorerPageViewModel.SelectedRightPaneTab);
                }
                else
                {
                    SubscribeToTab(_cachedExplorerPageViewModel.SelectedTab);
                }
            }
        };
    }

    /// <summary>
    /// コマンドバーでコマンドが実行されたときに呼び出されます
    /// </summary>
    private void CommandBarControl_CommandExecuted(object? sender, CommandExecutedEventArgs e)
    {
        // 結果に応じて通知を表示（必要であれば）
        if (!e.Result.Success && !string.IsNullOrEmpty(e.Result.ErrorMessage))
        {
            // エラーメッセージを表示（簡易実装：デバッグ出力）
            System.Diagnostics.Debug.WriteLine($"Command Error: {e.Result.ErrorMessage}");
        }
    }

    /// <summary>
    /// コマンドバーでターゲットペインが変更されたときに呼び出されます
    /// </summary>
    private void CommandBarControl_TargetPaneChanged(object? sender, int targetPane)
    {
        // ViewModelを取得
        if (_cachedExplorerPageViewModel == null)
        {
            _cachedExplorerPageViewModel = App.Services.GetService(ExplorerPageViewModelType) as ViewModels.Pages.ExplorerPageViewModel;
        }

        if (_cachedExplorerPageViewModel != null)
        {
            // ターゲットペインを更新
            _cachedExplorerPageViewModel.ActivePane = targetPane;
        }

        // コマンドバーのCurrentPathを更新
        UpdateCommandBarCurrentPath();
    }

    /// <summary>
    /// コマンドバーのCurrentPathとIsSplitPaneEnabledを更新します
    /// </summary>
    private void UpdateCommandBarCurrentPath()
    {
        if (_cachedExplorerPageViewModel == null)
        {
            _cachedExplorerPageViewModel = App.Services.GetService(ExplorerPageViewModelType) as ViewModels.Pages.ExplorerPageViewModel;
        }

        if (_cachedExplorerPageViewModel == null) return;

        var targetPane = CommandBarControl.TargetPane;

        // IsSplitPaneEnabledを更新
        CommandBarControl.IsSplitPaneEnabled = _cachedExplorerPageViewModel.IsSplitPaneEnabled;

        string currentPath;
        if (_cachedExplorerPageViewModel.IsSplitPaneEnabled)
        {
            currentPath = targetPane == 0
                ? _cachedExplorerPageViewModel.SelectedLeftPaneTab?.ViewModel?.CurrentPath ?? string.Empty
                : _cachedExplorerPageViewModel.SelectedRightPaneTab?.ViewModel?.CurrentPath ?? string.Empty;
        }
        else
        {
            currentPath = _cachedExplorerPageViewModel.SelectedTab?.ViewModel?.CurrentPath ?? string.Empty;
        }

        CommandBarControl.CurrentPath = currentPath;
    }

    /// <summary>
    /// CommandBarServiceからのナビゲーション要求を処理します
    /// </summary>
    private void CommandBarService_NavigationRequested(string path, int targetPane)
    {
        ViewModels.Pages.ExplorerViewModel? targetViewModel = GetTargetViewModel(targetPane);
        if (targetViewModel != null)
        {
            _ = targetViewModel.NavigateToDirectoryAsync(path);
        }
    }

    /// <summary>
    /// CommandBarServiceからの新しいタブ要求を処理します
    /// </summary>
    private void CommandBarService_NewTabRequested(string path, int targetPane)
    {
        if (_cachedExplorerPageViewModel == null)
        {
            _cachedExplorerPageViewModel = App.Services.GetService(ExplorerPageViewModelType) as ViewModels.Pages.ExplorerPageViewModel;
        }

        if (_cachedExplorerPageViewModel == null) return;

        // CreateTabInternalを使用してタブを作成し、適切なコレクションに追加
        var newTab = _cachedExplorerPageViewModel.CreateTabInternal(path);

        if (_cachedExplorerPageViewModel.IsSplitPaneEnabled)
        {
            if (targetPane == 0)
            {
                _cachedExplorerPageViewModel.LeftPaneTabs.Add(newTab);
                _cachedExplorerPageViewModel.SelectedLeftPaneTab = newTab;
            }
            else
            {
                _cachedExplorerPageViewModel.RightPaneTabs.Add(newTab);
                _cachedExplorerPageViewModel.SelectedRightPaneTab = newTab;
            }
        }
        else
        {
            _cachedExplorerPageViewModel.Tabs.Add(newTab);
            _cachedExplorerPageViewModel.SelectedTab = newTab;
        }
    }

    /// <summary>
    /// CommandBarServiceからの更新要求を処理します
    /// </summary>
    private void CommandBarService_RefreshRequested(int targetPane)
    {
        ViewModels.Pages.ExplorerViewModel? targetViewModel = GetTargetViewModel(targetPane);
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
        ViewModels.Pages.ExplorerViewModel? targetViewModel = GetTargetViewModel(targetPane);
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
        ViewModels.Pages.ExplorerViewModel? targetViewModel = GetTargetViewModel(targetPane);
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
        ViewModels.Pages.ExplorerViewModel? targetViewModel = GetTargetViewModel(targetPane);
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
        ViewModels.Pages.ExplorerViewModel? targetViewModel = GetTargetViewModel(targetPane);
        if (targetViewModel == null) return;

        // パターンマッチング（簡易実装）
        // 全選択の場合
        if (pattern == "*")
        {
            // 全アイテムを選択状態にするためにビューを操作する必要がある
            // ここでは簡易的にデバッグ出力
            System.Diagnostics.Debug.WriteLine($"Select all requested for pane: {targetPane}");
            return;
        }

        System.Diagnostics.Debug.WriteLine($"Select pattern '{pattern}' requested for pane: {targetPane}");
    }

    /// <summary>
    /// CommandBarServiceからの隠しファイル表示トグル要求を処理します
    /// </summary>
    private void CommandBarService_ToggleHiddenRequested(int targetPane)
    {
        // TODO: 隠しファイル表示のトグル機能を実装
        System.Diagnostics.Debug.WriteLine("ToggleHidden requested for pane: " + targetPane);
    }

    /// <summary>
    /// ターゲットペインに対応するViewModelを取得します
    /// </summary>
    private ViewModels.Pages.ExplorerViewModel? GetTargetViewModel(int targetPane)
    {
        if (_cachedExplorerPageViewModel == null)
        {
            _cachedExplorerPageViewModel = App.Services.GetService(ExplorerPageViewModelType) as ViewModels.Pages.ExplorerPageViewModel;
        }

        if (_cachedExplorerPageViewModel == null) return null;

        if (_cachedExplorerPageViewModel.IsSplitPaneEnabled)
        {
            return targetPane == 0
                ? _cachedExplorerPageViewModel.SelectedLeftPaneTab?.ViewModel
                : _cachedExplorerPageViewModel.SelectedRightPaneTab?.ViewModel;
        }
        else
        {
            return _cachedExplorerPageViewModel.SelectedTab?.ViewModel;
        }
    }

    #endregion

}

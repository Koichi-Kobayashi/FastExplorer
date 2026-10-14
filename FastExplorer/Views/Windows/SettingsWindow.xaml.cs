using System.Reflection;
using System.Windows.Controls;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages.SettingsPage;
using Wpf.Ui.Appearance;
using Wpf.Ui.Controls;

namespace FastExplorer.Views.Windows
{
    /// <summary>
    /// 設定ウィンドウを表すクラス
    /// </summary>
    public partial class SettingsWindow : FluentWindow
    {
        /// <summary>
        /// 設定ページのViewModelを取得します
        /// </summary>
        public SettingsViewModel ViewModel { get; }

        private readonly Dictionary<Type, UserControl> _pageCache = new();
        private readonly Dictionary<string, Type> _tagToPageTypeMap = new()
        {
            { "General", typeof(GeneralSettingsPage) },
            { "Appearance", typeof(AppearanceSettingsPage) },
            { "Tags", typeof(TagsSettingsPage) },
            { "Other", typeof(OtherSettingsPage) },
            { "About", typeof(AboutSettingsPage) }
        };
        
        // ページ作成用のデリゲートキャッシュ（リフレクションを避けるため）
        private readonly Dictionary<Type, Func<UserControl>> _pageFactories = new();

        /// <summary>
        /// <see cref="SettingsWindow"/>クラスの新しいインスタンスを初期化します
        /// </summary>
        /// <param name="viewModel">設定ページのViewModel</param>
        private bool _openTags;
        public SettingsWindow(SettingsViewModel viewModel, bool openTags = false)
        {
            _openTags = openTags;
            ViewModel = viewModel;
            DataContext = this;

            InitializeComponent();
            FastExplorer.Helpers.DialogEscape.Attach(this, Close);
            
            // ページファクトリーを事前に初期化（リフレクションを避けるため）
            InitializePageFactories();
            
            // TitleBarの×ボタンイベントを処理
            TitleBar.CloseClicked += TitleBar_CloseClicked;
            
            // ウィンドウ読み込み時にViewModelを初期化
            Loaded += OnWindowLoaded;
            
            // ウィンドウを閉じる時にViewModelのクリーンナップ
            Closing += OnWindowClosing;

            // ウィンドウが閉じられた後にクリーンナップ
            Closed += OnWindowClosed;
        }

        /// <summary>
        /// ページファクトリーを初期化します（リフレクションを避けるため）
        /// </summary>
        private void InitializePageFactories()
        {
            _pageFactories[typeof(GeneralSettingsPage)] = () => new GeneralSettingsPage(ViewModel);
            _pageFactories[typeof(AppearanceSettingsPage)] = () => new AppearanceSettingsPage(ViewModel);
            _pageFactories[typeof(TagsSettingsPage)] = () => new TagsSettingsPage();
            _pageFactories[typeof(OtherSettingsPage)] = () => new OtherSettingsPage(ViewModel);
            _pageFactories[typeof(AboutSettingsPage)] = () => new AboutSettingsPage(ViewModel);
        }

        /// <summary>
        /// ウィンドウが読み込まれたときに呼び出されます
        /// </summary>
        private async void OnWindowLoaded(object sender, RoutedEventArgs e)
        {
            // イベントハンドラーを一度だけ登録するため、即座に解除
            Loaded -= OnWindowLoaded;
            
            try
            {
                // メッセージフックを無効化してSettingsWindowの閉じるボタンが正常に動作するようにする
                // メッセージフックが有効な状態だと、WindowChromeの処理に影響を与え、
                // 閉じるボタンが押せなくなる問題が発生する
                if (Owner is MainWindow mainWindow)
                {
                    mainWindow.DisableMessageHook();
                }
                
                await ViewModel.OnNavigatedToAsync();
                
                // システムテーマの監視を設定
                SystemThemeWatcher.Watch(this);
                
                // NavigationViewItemにクリックイベントを追加（フォールバック）
                // これにより、NavigationViewのItemInvokedイベントが発生しない場合でもページを切り替えられる
                GeneralNavItem.PreviewMouseLeftButtonDown += (s, args) =>
                {
                    SetActiveNavigationItem(GeneralNavItem);
                    NavigateToPage(typeof(GeneralSettingsPage));
                };
                AppearanceNavItem.PreviewMouseLeftButtonDown += (s, args) =>
                {
                    SetActiveNavigationItem(AppearanceNavItem);
                    NavigateToPage(typeof(AppearanceSettingsPage));
                };
                TagsNavItem.PreviewMouseLeftButtonDown += (s, args) =>
                {
                    SetActiveNavigationItem(TagsNavItem);
                    NavigateToPage(typeof(TagsSettingsPage));
                };
                OtherNavItem.PreviewMouseLeftButtonDown += (s, args) =>
                {
                    SetActiveNavigationItem(OtherNavItem);
                    NavigateToPage(typeof(OtherSettingsPage));
                };
                AboutNavItem.PreviewMouseLeftButtonDown += (s, args) =>
                {
                    SetActiveNavigationItem(AboutNavItem);
                    NavigateToPage(typeof(AboutSettingsPage));
                };

                // デフォルトで全般ページを表示し、GeneralNavItemのIsActiveをtrueに設定
                if (_openTags) ShowTagsPage();
                else
                {
                    SetActiveNavigationItem(GeneralNavItem);
                    NavigateToPage(typeof(GeneralSettingsPage));
                }
            }
            catch (Exception)
            {
                throw;
            }
        }

        /// <summary>
        /// ウィンドウを閉じる時に呼び出されます
        /// </summary>
        private void OnWindowClosing(object? sender, System.ComponentModel.CancelEventArgs e)
        {
            // 非同期処理はfire-and-forgetで実行（ウィンドウを閉じる処理をブロックしない）
            _ = ViewModel.OnNavigatedFromAsync();
            
            // SettingsWindowが閉じられる前に、メッセージフックを再有効化
            // これにより、閉じるボタンが正常に動作するようになる
            if (Owner is MainWindow mainWindow)
            {
                mainWindow.EnableMessageHook();
            }
        }

        /// <summary>
        /// ウィンドウが閉じられた後に呼び出されます
        /// </summary>
        private void OnWindowClosed(object? sender, EventArgs e)
        {
            // イベントハンドラーを解除してメモリリークを防ぐ
            TitleBar.CloseClicked -= TitleBar_CloseClicked;
            
            // ページキャッシュをクリア
            _pageCache.Clear();
            _pageFactories.Clear();
        }

        /// <summary>
        /// TitleBarの×ボタンがクリックされたときに呼び出されます
        /// </summary>
        private void TitleBar_CloseClicked(object? sender, RoutedEventArgs e)
        {
            // イベントを処理済みとしてマーク
            e.Handled = true;
            
            // 閉じる処理はClosingイベントで行うため、ここでは単純に閉じる
            // 非同期処理はClosingイベントでfire-and-forgetで実行される
            Close();
        }

        /// <summary>
        /// アクティブなNavigationViewItemを設定します
        /// </summary>
        /// <param name="activeItem">アクティブにするNavigationViewItem</param>
        internal void ShowTagsPage()
        {
            _openTags = true;
            SetActiveNavigationItem(TagsNavItem);
            NavigateToPage(typeof(TagsSettingsPage));
        }

        private void SetActiveNavigationItem(NavigationViewItem activeItem)
        {
            // すべてのNavigationViewItemのIsActiveをfalseに設定
            if (SettingsNavigationView != null)
            {
                foreach (var item in SettingsNavigationView.MenuItems)
                {
                    if (item is NavigationViewItem navItem)
                    {
                        navItem.IsActive = false;
                    }
                }
            }

            // 指定されたNavigationViewItemのIsActiveをtrueに設定
            if (activeItem != null)
            {
                activeItem.IsActive = true;
            }
        }

        /// <summary>
        /// 指定されたページタイプにナビゲートします
        /// </summary>
        /// <param name="pageType">ナビゲート先のページタイプ</param>
        private void NavigateToPage(Type pageType)
        {
            try
            {
                // ページインスタンスをキャッシュから取得、または新規作成
                if (!_pageCache.TryGetValue(pageType, out var page))
                {
                    // ファクトリーを使用してページを作成（リフレクションを避ける）
                    if (_pageFactories.TryGetValue(pageType, out var factory))
                    {
                        page = factory();
                    }
                    else if (pageType == typeof(TagsSettingsPage))
                    {
                        page = new TagsSettingsPage();
                    }
                    else
                    {
                        // フォールバック: デフォルトページを作成
                        page = new GeneralSettingsPage(ViewModel);
                    }
                    _pageCache[pageType] = page;
                }
                SettingsContentFrame.Navigate(page);
            }
            catch (Exception)
            {
                throw;
            }
        }
    }
}

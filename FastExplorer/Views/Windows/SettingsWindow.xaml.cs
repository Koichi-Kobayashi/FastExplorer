using System;
using System.Collections.Generic;
using System.Reflection;
using System.Windows;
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

        private Type? _cachedArgsType;
        private PropertyInfo? _cachedInvokedItemContainerProperty;
        private readonly Dictionary<Type, UserControl> _pageCache = new();
        private readonly Dictionary<string, Type> _tagToPageTypeMap = new()
        {
            { "General", typeof(GeneralSettingsPage) },
            { "Appearance", typeof(AppearanceSettingsPage) },
            { "About", typeof(AboutSettingsPage) }
        };
        
        // ページ作成用のデリゲートキャッシュ（リフレクションを避けるため）
        private readonly Dictionary<Type, Func<UserControl>> _pageFactories = new();

        /// <summary>
        /// <see cref="SettingsWindow"/>クラスの新しいインスタンスを初期化します
        /// </summary>
        /// <param name="viewModel">設定ページのViewModel</param>
        public SettingsWindow(SettingsViewModel viewModel)
        {
            ViewModel = viewModel;
            DataContext = this;

            InitializeComponent();
            
            // ページファクトリーを事前に初期化（リフレクションを避けるため）
            InitializePageFactories();
            
            // TitleBarの×ボタンイベントを処理
            TitleBar.CloseClicked += TitleBar_CloseClicked;
            
            // ウィンドウ読み込み時にViewModelを初期化
            Loaded += OnWindowLoaded;
            
            // ウィンドウを閉じる時にViewModelのクリーンアップ
            Closing += OnWindowClosing;

            // ウィンドウが閉じられた後にクリーンアップ
            Closed += OnWindowClosed;
        }

        /// <summary>
        /// ページファクトリーを初期化します（リフレクションを避けるため）
        /// </summary>
        private void InitializePageFactories()
        {
            _pageFactories[typeof(GeneralSettingsPage)] = () => new GeneralSettingsPage(ViewModel);
            _pageFactories[typeof(AppearanceSettingsPage)] = () => new AppearanceSettingsPage(ViewModel);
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
                await ViewModel.OnNavigatedToAsync();
                
                // システムテーマの監視を設定
                SystemThemeWatcher.Watch(this);
                
                // NavigationViewのイベントを明示的に接続（XAMLで指定されているが、念のため）
                SettingsNavigationView.ItemInvoked += NavigationView_ItemInvoked;
                
                // NavigationViewItemにクリックイベントを追加（フォールバック）
                // これにより、NavigationViewのItemInvokedイベントが発生しない場合でもページを切り替えられる
                GeneralNavItem.PreviewMouseLeftButtonDown += (s, args) => NavigateToPage(typeof(GeneralSettingsPage));
                AppearanceNavItem.PreviewMouseLeftButtonDown += (s, args) => NavigateToPage(typeof(AppearanceSettingsPage));
                AboutNavItem.PreviewMouseLeftButtonDown += (s, args) => NavigateToPage(typeof(AboutSettingsPage));
                
                // デフォルトで全般ページを表示
                NavigateToPage(typeof(GeneralSettingsPage));
            }
            catch (Exception ex)
            {
                // エラーが発生してもウィンドウは表示する
#if DEBUG
                System.Diagnostics.Debug.WriteLine($"Error in SettingsWindow Loaded event: {ex.Message}");
                System.Diagnostics.Debug.WriteLine($"Stack trace: {ex.StackTrace}");
#endif
            }
        }

        /// <summary>
        /// ウィンドウを閉じる時に呼び出されます
        /// </summary>
        private void OnWindowClosing(object? sender, System.ComponentModel.CancelEventArgs e)
        {
            // 非同期処理はfire-and-forgetで実行（ウィンドウを閉じる処理をブロックしない）
            _ = ViewModel.OnNavigatedFromAsync();
        }

        /// <summary>
        /// ウィンドウが閉じられた後に呼び出されます
        /// </summary>
        private void OnWindowClosed(object? sender, EventArgs e)
        {
            // イベントハンドラーを解除してメモリリークを防ぐ
            TitleBar.CloseClicked -= TitleBar_CloseClicked;
            SettingsNavigationView.ItemInvoked -= NavigationView_ItemInvoked;
            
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
        /// NavigationViewのアイテムが選択されたときに呼び出されます
        /// </summary>
        /// <param name="sender">イベントの送信元</param>
        /// <param name="args">ナビゲーション選択変更イベント引数</param>
        private void NavigationView_ItemInvoked(object sender, object args)
        {
            // リフレクションを使用してInvokedItemContainerプロパティにアクセス
            var argsType = args?.GetType();
            if (argsType == null)
            {
                return;
            }
            
            // キャッシュされた型と一致しない場合は、プロパティを再取得
            if (_cachedArgsType != argsType)
            {
                _cachedArgsType = argsType;
                _cachedInvokedItemContainerProperty = argsType.GetProperty("InvokedItemContainer", BindingFlags.Public | BindingFlags.Instance);
            }
            
            if (_cachedInvokedItemContainerProperty == null)
            {
                return;
            }
            
            var invokedItem = _cachedInvokedItemContainerProperty.GetValue(args) as NavigationViewItem;
            
            if (invokedItem?.Tag is not string tag || !_tagToPageTypeMap.TryGetValue(tag, out var pageType))
            {
                // デフォルトページにナビゲート
                pageType = typeof(GeneralSettingsPage);
            }

            NavigateToPage(pageType);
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
                    else
                    {
                        // フォールバック: デフォルトページを作成
                        page = new GeneralSettingsPage(ViewModel);
                    }
                    _pageCache[pageType] = page;
                }
                
                SettingsContentFrame.Navigate(page);
            }
            catch (Exception ex)
            {
                // エラー時はデフォルトページにフォールバック
                if (pageType != typeof(GeneralSettingsPage))
                {
                    NavigateToPage(typeof(GeneralSettingsPage));
                }
            }
        }
    }
}

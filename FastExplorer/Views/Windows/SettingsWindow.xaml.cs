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

        /// <summary>
        /// <see cref="SettingsWindow"/>クラスの新しいインスタンスを初期化します
        /// </summary>
        /// <param name="viewModel">設定ページのViewModel</param>
        public SettingsWindow(SettingsViewModel viewModel)
        {
            ViewModel = viewModel;
            DataContext = this;

            InitializeComponent();
            
            // TitleBarの×ボタンイベントを処理
            TitleBar.CloseClicked += TitleBar_CloseClicked;
            
            // ウィンドウ読み込み時にViewModelを初期化
            Loaded += async (s, e) =>
            {
                try
                {
                    await ViewModel.OnNavigatedToAsync();
                    
                    // システムテーマの監視を設定
                    SystemThemeWatcher.Watch(this);
                    
                    // NavigationViewのイベントを明示的に接続（XAMLで指定されているが、念のため）
                    SettingsNavigationView.ItemInvoked += NavigationView_ItemInvoked;
                    
                    // NavigationViewItemにクリックイベントを追加（フォールバック）
                    // これにより、NavigationViewのItemInvokedイベントが発生しない場合でもページを切り替えられる
                    GeneralNavItem.PreviewMouseLeftButtonDown += (s, e) =>
                    {
#if DEBUG
                        System.Diagnostics.Debug.WriteLine("GeneralNavItem PreviewMouseLeftButtonDown");
#endif
                        NavigateToPage(typeof(GeneralSettingsPage));
                    };
                    AppearanceNavItem.PreviewMouseLeftButtonDown += (s, e) =>
                    {
#if DEBUG
                        System.Diagnostics.Debug.WriteLine("AppearanceNavItem PreviewMouseLeftButtonDown");
#endif
                        NavigateToPage(typeof(AppearanceSettingsPage));
                    };
                    AboutNavItem.PreviewMouseLeftButtonDown += (s, e) =>
                    {
#if DEBUG
                        System.Diagnostics.Debug.WriteLine("AboutNavItem PreviewMouseLeftButtonDown");
#endif
                        NavigateToPage(typeof(AboutSettingsPage));
                    };
                    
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
            };
            
            // ウィンドウを閉じる時にViewModelのクリーンアップ
            Closing += (s, e) =>
            {
                // 非同期処理はfire-and-forgetで実行（ウィンドウを閉じる処理をブロックしない）
                _ = ViewModel.OnNavigatedFromAsync();
            };

            // ウィンドウが閉じられた後にクリーンアップ
            Closed += (s, e) =>
            {
                // イベントハンドラーを解除してメモリリークを防ぐ
                TitleBar.CloseClicked -= TitleBar_CloseClicked;
                SettingsNavigationView.ItemInvoked -= NavigationView_ItemInvoked;
                
                // ページキャッシュをクリア
                _pageCache.Clear();
            };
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
#if DEBUG
            System.Diagnostics.Debug.WriteLine($"NavigationView_ItemInvoked called. Args type: {args?.GetType().Name}");
#endif
            
            // リフレクションを使用してInvokedItemContainerプロパティにアクセス
            var argsType = args?.GetType();
            if (argsType == null)
            {
#if DEBUG
                System.Diagnostics.Debug.WriteLine("Args is null");
#endif
                return;
            }
            
            // キャッシュされた型と一致しない場合は、プロパティを再取得
            if (!ReferenceEquals(_cachedArgsType, argsType))
            {
                _cachedArgsType = argsType;
                _cachedInvokedItemContainerProperty = argsType.GetProperty("InvokedItemContainer", BindingFlags.Public | BindingFlags.Instance);
                
#if DEBUG
                System.Diagnostics.Debug.WriteLine($"Cached property: {_cachedInvokedItemContainerProperty?.Name}");
#endif
            }
            
            if (_cachedInvokedItemContainerProperty == null)
            {
#if DEBUG
                System.Diagnostics.Debug.WriteLine("InvokedItemContainer property not found");
#endif
                return;
            }
            
            var invokedItem = _cachedInvokedItemContainerProperty.GetValue(args) as NavigationViewItem;
            
#if DEBUG
            System.Diagnostics.Debug.WriteLine($"InvokedItem: {invokedItem?.GetType().Name}, Tag: {invokedItem?.Tag}");
#endif
            
            if (invokedItem?.Tag is not string tag || !_tagToPageTypeMap.TryGetValue(tag, out var pageType))
            {
#if DEBUG
                System.Diagnostics.Debug.WriteLine($"Tag '{invokedItem?.Tag}' not found in map, using default");
#endif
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
#if DEBUG
                System.Diagnostics.Debug.WriteLine($"NavigateToPage called with type: {pageType.Name}");
#endif
                
                // ページインスタンスをキャッシュから取得、または新規作成
                if (!_pageCache.TryGetValue(pageType, out var page))
                {
                    page = pageType switch
                    {
                        var t when t == typeof(GeneralSettingsPage) => new GeneralSettingsPage(ViewModel),
                        var t when t == typeof(AppearanceSettingsPage) => new AppearanceSettingsPage(ViewModel),
                        var t when t == typeof(AboutSettingsPage) => new AboutSettingsPage(ViewModel),
                        _ => new GeneralSettingsPage(ViewModel) // フォールバック
                    };
                    _pageCache[pageType] = page;
#if DEBUG
                    System.Diagnostics.Debug.WriteLine($"Created new page instance: {pageType.Name}");
#endif
                }
                else
                {
#if DEBUG
                    System.Diagnostics.Debug.WriteLine($"Using cached page instance: {pageType.Name}");
#endif
                }
                
                SettingsContentFrame.Navigate(page);
#if DEBUG
                System.Diagnostics.Debug.WriteLine($"Navigation completed to: {pageType.Name}");
#endif
            }
            catch (Exception ex)
            {
#if DEBUG
                System.Diagnostics.Debug.WriteLine($"SettingsWindow: Error during navigation: {ex.Message}");
                System.Diagnostics.Debug.WriteLine($"SettingsWindow: Stack trace: {ex.StackTrace}");
#endif
                // エラー時はデフォルトページにフォールバック
                if (pageType != typeof(GeneralSettingsPage))
                {
                    NavigateToPage(typeof(GeneralSettingsPage));
                }
            }
        }
    }
}

using FastExplorer.Controls;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.Views.Pages;
using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Media;
using System.Xml.Linq;
using Microsoft.Win32;
using Wpf.Ui.Abstractions.Controls;
using Wpf.Ui.Appearance;
using Wpf.Ui.Controls;
using FastExplorer.Helpers.Converter;

namespace FastExplorer.ViewModels.Pages
{
    /// <summary>
    /// 設定ページのViewModel
    /// </summary>
    public partial class SettingsViewModel : ObservableObject, INavigationAware
    {
        #region フィールド

        private bool _isInitialized = false;
        private bool _isLoadingSettings = false; // 設定を読み込み中かどうか
        private bool _isNavigatingFrom = false; // ナビゲーション離脱処理中かどうか
        private readonly WindowSettingsService _windowSettingsService;
        
        // 型をキャッシュ（パフォーマンス向上）
        private static readonly Type ExplorerPageViewModelType = typeof(ExplorerPageViewModel);
        
        // リフレクション結果をキャッシュ（パフォーマンス向上）
        private static readonly string ThemesDictionaryTypeName = "ThemesDictionary";
        private static System.Reflection.PropertyInfo? _cachedThemeProperty;

        // アセンブリのバージョンをキャッシュ（パフォーマンス向上）
        private static string? _cachedAssemblyVersion;

        #endregion

        #region コンストラクタ

        /// <summary>
        /// <see cref="SettingsViewModel"/>クラスの新しいインスタンスを初期化します
        /// </summary>
        /// <param name="windowSettingsService">ウィンドウ設定サービス</param>
        public SettingsViewModel(WindowSettingsService windowSettingsService)
        {
            _windowSettingsService = windowSettingsService;
        }

        #endregion

        #region プロパティ

        /// <summary>
        /// アプリケーションのバージョンを取得または設定します
        /// </summary>
        [ObservableProperty]
        private string _appVersion = String.Empty;

        /// <summary>
        /// Cursorのバージョンを取得または設定します
        /// </summary>
        [ObservableProperty]
        private string _cursorVersion = String.Empty;

        /// <summary>
        /// WPF-UIのバージョンを取得または設定します
        /// </summary>
        [ObservableProperty]
        private string _wpfUiVersion = String.Empty;

        /// <summary>
        /// 現在のテーマを取得または設定します
        /// </summary>
        [ObservableProperty]
        private ApplicationTheme _currentTheme = ApplicationTheme.Unknown;

        /// <summary>
        /// テーマカラーのコレクションを取得または設定します
        /// </summary>
        [ObservableProperty]
        private ObservableCollection<ThemeColor> _themeColors = new();

        /// <summary>
        /// 現在選択されているテーマカラーを取得または設定します
        /// </summary>
        [ObservableProperty]
        private ThemeColor? _selectedThemeColor;

        /// <summary>
        /// 選択中のテーマカラーのブラシを取得または設定します（設定ウィンドウのアクセント用）
        /// </summary>
        [ObservableProperty]
        private System.Windows.Media.SolidColorBrush _selectedAccentBrush = new System.Windows.Media.SolidColorBrush(System.Windows.Media.Color.FromRgb(0, 120, 212)); // デフォルトの青色

        /// <summary>
        /// 選択中のテーマカラーの薄いブラシを取得または設定します（背景用）
        /// </summary>
        [ObservableProperty]
        private System.Windows.Media.SolidColorBrush _selectedAccentLightBrush = new System.Windows.Media.SolidColorBrush(System.Windows.Media.Color.FromArgb(40, 0, 120, 212)); // デフォルトの薄い青色（透明度40）

        /// <summary>
        /// 分割ペインが有効かどうかを取得または設定します
        /// </summary>
        [ObservableProperty]
        private bool _isSplitPaneEnabled;

        /// <summary>
        /// 背景画像のファイルパスを取得または設定します
        /// </summary>
        [ObservableProperty]
        private string? _backgroundImagePath;

        /// <summary>
        /// 背景画像の不透明度を取得または設定します（0.0～1.0）
        /// </summary>
        [ObservableProperty]
        private double _backgroundImageOpacity = 1.0;

        /// <summary>
        /// 背景画像の調整方法を取得または設定します
        /// </summary>
        [ObservableProperty]
        private BackgroundImageStretch _backgroundImageStretch = BackgroundImageStretch.FitToWindow;

        /// <summary>
        /// 背景画像の垂直方向の配置を取得または設定します
        /// </summary>
        [ObservableProperty]
        private BackgroundImageAlignment _backgroundImageVerticalAlignment = BackgroundImageAlignment.Center;

        /// <summary>
        /// 背景画像の水平方向の配置を取得または設定します
        /// </summary>
        [ObservableProperty]
        private BackgroundImageAlignment _backgroundImageHorizontalAlignment = BackgroundImageAlignment.Center;

        /// <summary>
        /// 利用可能な言語のコレクションを取得または設定します
        /// </summary>
        [ObservableProperty]
        private ObservableCollection<LanguageItem> _availableLanguages = new();

        /// <summary>
        /// 選択された言語を取得または設定します
        /// </summary>
        [ObservableProperty]
        private LanguageItem? _selectedLanguage;

        /// <summary>
        /// 右クリックメニューのタイプを取得または設定します
        /// </summary>
        [ObservableProperty]
        private Services.ContextMenuType _contextMenuType = Services.ContextMenuType.OSStandard;

        /// <summary>
        /// FastExplorerの右クリックメニューを使用するかどうかを取得または設定します（後方互換性のため）
        /// このプロパティは、ContextMenuTypeに基づいて自動的に計算されます
        /// </summary>
        [ObservableProperty]
        private bool _useFastExplorerContextMenu = false;

        /// <summary>
        /// 日付形式のタイプを取得または設定します
        /// </summary>
        [ObservableProperty]
        private Services.DateFormatType _dateFormat = Services.DateFormatType.App;

        #endregion

        #region ナビゲーション

        /// <summary>
        /// ページにナビゲートされたときに呼び出されます
        /// </summary>
        /// <returns>完了を表すタスク</returns>
        public Task OnNavigatedToAsync()
        {
            if (!_isInitialized)
            {
                InitializeViewModel();
            }
            else
            {
                // 既に初期化済みの場合でも、言語設定を再読み込み
                InitializeLanguages();
                
                // 現在のテーマを更新
                CurrentTheme = ApplicationThemeManager.GetAppTheme();
                // 選択中のテーマカラーも更新
                UpdateSelectedThemeColor();
                
                // 背景画像の設定を再読み込み（設定画面を開くたびに最新の設定を反映）
                _isLoadingSettings = true; // 設定読み込み中フラグを設定
                try
                {
                    var settings = _windowSettingsService.GetSettings();
                    
                    // 右クリックメニューの設定を読み込む
                    // ContextMenuTypeを先に読み込む（UseFastExplorerContextMenuを読み込むと、OnUseFastExplorerContextMenuChangedが呼ばれてContextMenuTypeがリセットされるため）
                    _isLoadingSettings = true; // 一時的にフラグを設定して、OnUseFastExplorerContextMenuChangedでの更新を防ぐ
                    try
                    {
                        var menuType = settings.ContextMenuType;
                        System.Diagnostics.Debug.WriteLine($"SettingsViewModel: Loading ContextMenuType from settings: {menuType} ({(int)menuType})");
                        // ThemedShellは削除されたため、OSStandardに変換
                        if (menuType == Services.ContextMenuType.ThemedShell)
                        {
                            System.Diagnostics.Debug.WriteLine("SettingsViewModel: ThemedShell is deprecated, converting to OSStandard");
                            menuType = Services.ContextMenuType.OSStandard;
                            // 設定ファイルにも保存
                            settings.ContextMenuType = menuType;
                            _windowSettingsService.SaveSettings(settings);
                        }
                        ContextMenuType = menuType;
                        System.Diagnostics.Debug.WriteLine($"SettingsViewModel: ContextMenuType loaded: {ContextMenuType} ({(int)ContextMenuType})");
                        // UseFastExplorerContextMenuは後方互換性のため読み込むが、ContextMenuTypeが既に設定されている場合は更新しない
                        // UseFastExplorerContextMenuプロパティは、ContextMenuTypeに基づいて自動的に計算されるため、明示的に設定する必要はない
                        // ただし、古い設定ファイルとの互換性のため、プロパティの値を同期する
                        var computedUseFastExplorer = settings.UseFastExplorerContextMenu;
                        // ContextMenuTypeが正しく設定されている場合は、UseFastExplorerContextMenuは無視する
                    }
                    finally
                    {
                        _isLoadingSettings = false;
                    }
                    
                    // 日付形式の設定を読み込む
                    DateFormat = settings.DateFormat;
                    // DateFormatHelperも更新
                    Helpers.DateFormatHelper.CurrentDateFormat = DateFormat;
                    
                    // プロパティを設定（値が変更された場合のみ変更通知を発火）
                    var newPath = settings.BackgroundImagePath;
                    if (BackgroundImagePath != newPath)
                    {
                        BackgroundImagePath = newPath;
                    }
                    
                    var newOpacity = settings.BackgroundImageOpacity;
                    if (newOpacity <= 0)
                    {
                        newOpacity = 1.0; // デフォルト値
                    }
                    if (Math.Abs(BackgroundImageOpacity - newOpacity) > 0.001)
                    {
                        BackgroundImageOpacity = newOpacity;
                    }
                    
                    // enumプロパティを更新（値が変更された場合のみ変更通知を発火）
                    BackgroundImageStretch stretchValue;
                    if (!string.IsNullOrEmpty(settings.BackgroundImageStretch) && Enum.TryParse<BackgroundImageStretch>(settings.BackgroundImageStretch, out stretchValue))
                    {
                        if (BackgroundImageStretch != stretchValue)
                        {
                            BackgroundImageStretch = stretchValue;
                        }
                    }
                    else
                    {
                        stretchValue = BackgroundImageStretch.FitToWindow;
                        if (BackgroundImageStretch != stretchValue)
                        {
                            BackgroundImageStretch = stretchValue;
                        }
                    }
                    
                    BackgroundImageAlignment vAlignValue;
                    if (!string.IsNullOrEmpty(settings.BackgroundImageVerticalAlignment) && Enum.TryParse<BackgroundImageAlignment>(settings.BackgroundImageVerticalAlignment, out vAlignValue))
                    {
                        if (BackgroundImageVerticalAlignment != vAlignValue)
                        {
                            BackgroundImageVerticalAlignment = vAlignValue;
                        }
                    }
                    else
                    {
                        vAlignValue = BackgroundImageAlignment.Center;
                        if (BackgroundImageVerticalAlignment != vAlignValue)
                        {
                            BackgroundImageVerticalAlignment = vAlignValue;
                        }
                    }
                    
                    BackgroundImageAlignment hAlignValue;
                    if (!string.IsNullOrEmpty(settings.BackgroundImageHorizontalAlignment) && Enum.TryParse<BackgroundImageAlignment>(settings.BackgroundImageHorizontalAlignment, out hAlignValue))
                    {
                        if (BackgroundImageHorizontalAlignment != hAlignValue)
                        {
                            BackgroundImageHorizontalAlignment = hAlignValue;
                        }
                    }
                    else
                    {
                        hAlignValue = BackgroundImageAlignment.Center;
                        if (BackgroundImageHorizontalAlignment != hAlignValue)
                        {
                            BackgroundImageHorizontalAlignment = hAlignValue;
                        }
                    }
                }
                finally
                {
                    _isLoadingSettings = false; // 設定読み込み完了
                }
            }

            return Task.CompletedTask;
        }

        /// <summary>
        /// ページから離れるときに呼び出されます
        /// </summary>
        /// <returns>完了を表すタスク</returns>
        public Task OnNavigatedFromAsync()
        {
            // 重複呼び出しを防ぐ
            if (_isNavigatingFrom)
            {
                return Task.CompletedTask;
            }

            _isNavigatingFrom = true;
            try
            {
                // 分割ペインの設定を保存
                var settings = _windowSettingsService.GetSettings();
                settings.IsSplitPaneEnabled = IsSplitPaneEnabled;
                
                // 右クリックメニューの設定を保存
                settings.ContextMenuType = ContextMenuType;
                // UseFastExplorerContextMenuは、ContextMenuTypeに基づいて自動的に計算されるため、明示的に設定する必要はない
                // ただし、古い設定ファイルとの互換性のため、UseFastExplorerContextMenuプロパティは残している
                
                // 日付形式の設定を保存
                settings.DateFormat = DateFormat;
                
                // DataGridの設定を保存
                // 背景画像の設定を保存
                settings.BackgroundImagePath = BackgroundImagePath;
                settings.BackgroundImageOpacity = BackgroundImageOpacity;
                settings.BackgroundImageStretch = BackgroundImageStretch.ToString();
                settings.BackgroundImageVerticalAlignment = BackgroundImageVerticalAlignment.ToString();
                settings.BackgroundImageHorizontalAlignment = BackgroundImageHorizontalAlignment.ToString();
                
                // 言語設定を保存
                if (SelectedLanguage != null)
                {
                    settings.LanguageCode = SelectedLanguage.Code;
                }
                
                _windowSettingsService.SaveSettings(settings);
            }
            finally
            {
                _isNavigatingFrom = false;
            }
            return Task.CompletedTask;
        }

        #endregion

        #region プロパティ変更ハンドラー

        /// <summary>
        /// IsSplitPaneEnabledが変更されたときに呼び出されます
        /// </summary>
        partial void OnIsSplitPaneEnabledChanged(bool value)
        {
            // 設定を即座に保存
            var settings = _windowSettingsService.GetSettings();
            settings.IsSplitPaneEnabled = value;
            _windowSettingsService.SaveSettings(settings);
            
            // ExplorerPageViewModelを更新（無限ループを防ぐため、値が異なる場合のみ更新）
            // 型をキャッシュ（パフォーマンス向上）
            var explorerPageViewModel = App.Services.GetService(ExplorerPageViewModelType) as ExplorerPageViewModel;
            if (explorerPageViewModel != null && explorerPageViewModel.IsSplitPaneEnabled != value)
            {
                explorerPageViewModel.IsSplitPaneEnabled = value;
            }
        }

        /// <summary>
        /// ContextMenuTypeが変更されたときに呼び出されます
        /// </summary>
        partial void OnContextMenuTypeChanged(Services.ContextMenuType value)
        {
            // 設定読み込み中は、設定を保存しない（無限ループを防ぐため）
            if (_isLoadingSettings)
            {
                System.Diagnostics.Debug.WriteLine($"SettingsViewModel: ContextMenuType changed to {value} ({(int)value}) - skipping save (loading settings)");
                return;
            }
            
            // 設定を即座に保存
            System.Diagnostics.Debug.WriteLine($"SettingsViewModel: ContextMenuType changed to {value} ({(int)value})");
            var settings = _windowSettingsService.GetSettings();
            var oldValue = settings.ContextMenuType;
            settings.ContextMenuType = value;
            _windowSettingsService.SaveSettings(settings);
            
            // 保存後の値を確認
            var savedSettings = _windowSettingsService.GetSettings();
            System.Diagnostics.Debug.WriteLine($"SettingsViewModel: ContextMenuType saved: {savedSettings.ContextMenuType} ({(int)savedSettings.ContextMenuType})");
            System.Diagnostics.Debug.WriteLine($"SettingsViewModel: Old value was: {oldValue} ({(int)oldValue}), New value is: {value} ({(int)value})");
            
            // キャッシュを無効化（パフォーマンス改善のため）
            try
            {
                FastExplorer.ShellContextMenu.FilesContextMenuWrapper.InvalidateContextMenuTypeCache();
                System.Diagnostics.Debug.WriteLine($"SettingsViewModel: ContextMenuType cache invalidated successfully");
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"SettingsViewModel: Error invalidating cache: {ex.Message}");
            }
        }

        /// <summary>
        /// UseFastExplorerContextMenuが変更されたときに呼び出されます（後方互換性のため）
        /// </summary>
        partial void OnUseFastExplorerContextMenuChanged(bool value)
        {
            // 設定読み込み中は、ContextMenuTypeを更新しない（無限ループを防ぐため）
            if (_isLoadingSettings)
            {
                return;
            }
            
            // ContextMenuTypeがCustomの場合は変更しない（CustomはUseFastExplorerContextMenuの範囲外）
            if (ContextMenuType == Services.ContextMenuType.Custom)
            {
                System.Diagnostics.Debug.WriteLine($"SettingsViewModel: UseFastExplorerContextMenu changed to {value}, but ContextMenuType is Custom, skipping update");
                return;
            }
            
            // ContextMenuTypeを更新（ThemedShellは削除されたため、Customのみをサポート）
            System.Diagnostics.Debug.WriteLine($"SettingsViewModel: UseFastExplorerContextMenu changed to {value}, updating ContextMenuType");
            ContextMenuType = value ? Services.ContextMenuType.Custom : Services.ContextMenuType.OSStandard;
        }

        /// <summary>
        /// DateFormatが変更されたときに呼び出されます
        /// </summary>
        partial void OnDateFormatChanged(Services.DateFormatType value)
        {
            // 設定読み込み中は、設定を保存しない（無限ループを防ぐため）
            if (_isLoadingSettings)
            {
                return;
            }
            
            // 設定を即座に保存
            var settings = _windowSettingsService.GetSettings();
            settings.DateFormat = value;
            _windowSettingsService.SaveSettings(settings);
            
            // DateFormatHelperを更新
            Helpers.DateFormatHelper.CurrentDateFormat = value;
        }

        /// <summary>
        /// <summary>
        /// 背景画像の設定が変更されたときに呼び出されます
        /// </summary>
        partial void OnBackgroundImagePathChanged(string? value)
        {
            if (!_isLoadingSettings)
            {
                SaveBackgroundImageSettings();
                ApplyBackgroundImage();
            }
        }

        /// <summary>
        /// 背景画像の不透明度が変更されたときに呼び出されます
        /// </summary>
        partial void OnBackgroundImageOpacityChanged(double value)
        {
            if (!_isLoadingSettings)
            {
                SaveBackgroundImageSettings();
                ApplyBackgroundImage();
            }
        }

        /// <summary>
        /// 背景画像の調整方法が変更されたときに呼び出されます
        /// </summary>
        partial void OnBackgroundImageStretchChanged(BackgroundImageStretch value)
        {
            OnPropertyChanged(nameof(BackgroundImageStretchString));
            if (!_isLoadingSettings)
            {
                SaveBackgroundImageSettings();
                ApplyBackgroundImage();
            }
        }

        /// <summary>
        /// 背景画像の垂直方向の配置が変更されたときに呼び出されます
        /// </summary>
        partial void OnBackgroundImageVerticalAlignmentChanged(BackgroundImageAlignment value)
        {
            OnPropertyChanged(nameof(BackgroundImageVerticalAlignmentString));
            if (!_isLoadingSettings)
            {
                SaveBackgroundImageSettings();
                ApplyBackgroundImage();
            }
        }

        /// <summary>
        /// 背景画像の水平方向の配置が変更されたときに呼び出されます
        /// </summary>
        partial void OnBackgroundImageHorizontalAlignmentChanged(BackgroundImageAlignment value)
        {
            OnPropertyChanged(nameof(BackgroundImageHorizontalAlignmentString));
            if (!_isLoadingSettings)
            {
                SaveBackgroundImageSettings();
                ApplyBackgroundImage();
            }
        }

        /// <summary>
        /// 選択された言語が変更されたときに呼び出されます
        /// </summary>
        partial void OnSelectedLanguageChanged(LanguageItem? value)
        {
            if (value != null && !_isLoadingSettings && !_isNavigatingFrom)
            {
                System.Diagnostics.Debug.WriteLine($"OnSelectedLanguageChanged called: {value.Code} - {value.Name}");
                
                // 現在の言語コードを取得（変更前）
                var currentLanguageCode = LocalizationHelper.CurrentLanguageCode;
                
                // 言語が実際に変更されたかどうかを確認
                if (currentLanguageCode == value.Code)
                {
                    System.Diagnostics.Debug.WriteLine("Language code is the same, skipping");
                    return;
                }
                
                // 設定を保存
                var settings = _windowSettingsService.GetSettings();
                settings.LanguageCode = value.Code;
                _windowSettingsService.SaveSettings(settings);

                // メッセージボックスを表示して、アプリを再起動するように促す
                Application.Current.Dispatcher.BeginInvoke(new System.Action(async () =>
                {
                    try
                    {
                        // 設定ウィンドウを取得
                        Views.Windows.SettingsWindow? settingsWindow = null;
                        foreach (Window window in Application.Current.Windows)
                        {
                            if (window is Views.Windows.SettingsWindow sw && sw.IsLoaded && sw.IsVisible)
                            {
                                settingsWindow = sw;
                                break;
                            }
                        }

                        // 再起動確認メッセージボックスを表示
                        var messageBox = new Wpf.Ui.Controls.MessageBox
                        {
                            Title = LocalizationHelper.GetString("LanguageChangedTitle"),
                            Content = LocalizationHelper.GetString("RestartNowQuestion"),
                            PrimaryButtonText = LocalizationHelper.GetString("Yes"),
                            CloseButtonText = LocalizationHelper.GetString("No")
                        };

                        if (settingsWindow != null)
                        {
                            messageBox.Owner = settingsWindow;
                        }

                        var result = await messageBox.ShowDialogAsync();
                        
                        // Yesが選択された場合はアプリケーションを再起動
                        if (result == Wpf.Ui.Controls.MessageBoxResult.Primary)
                        {
                            RestartApplication();
                        }
                    }
                    catch (Exception ex)
                    {
                        System.Diagnostics.Debug.WriteLine($"メッセージボックス表示エラー: {ex.Message}");
                        System.Diagnostics.Debug.WriteLine($"Stack trace: {ex.StackTrace}");
                    }
                }), System.Windows.Threading.DispatcherPriority.Normal);
            }
            else
            {
                System.Diagnostics.Debug.WriteLine($"OnSelectedLanguageChanged skipped: value={value?.Code}, _isLoadingSettings={_isLoadingSettings}, _isNavigatingFrom={_isNavigatingFrom}");
            }
        }

        /// <summary>
        /// ExplorerPage内の要素を更新します（ListView内の要素も含む）
        /// </summary>
        /// <param name="explorerPage">ExplorerPage</param>
        private static void UpdateExplorerPageElements(Views.Pages.ExplorerPage explorerPage)
        {
            try
            {
                // ExplorerPage内のすべての要素を更新
                // ListViewをスキップせずに、ListViewの親要素から更新する
                UpdateLocalizedElementsInExplorerPage(explorerPage);
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"ExplorerPage要素更新エラー: {ex.Message}");
            }
        }

        /// <summary>
        /// ExplorerPage内の要素を更新します（ListView内の要素も含む）
        /// </summary>
        /// <param name="element">開始要素</param>
        private static void UpdateLocalizedElementsInExplorerPage(System.Windows.DependencyObject element)
        {
            if (element == null)
                return;

            // ListView内の要素も更新するため、ListViewをスキップしない
            // ただし、ListViewItemはスキップ（リスト項目が消えるのを防ぐ）

            // TextBlockの場合、Textプロパティを更新
            if (element is System.Windows.Controls.TextBlock textBlock)
            {
                var textBinding = System.Windows.Data.BindingOperations.GetBinding(textBlock, System.Windows.Controls.TextBlock.TextProperty);
                if (textBinding == null)
                {
                    var currentText = textBlock.Text;
                    if (!string.IsNullOrEmpty(currentText))
                    {
                        // ToolTipも更新
                        if (textBlock.ToolTip is string toolTipText)
                        {
                            UpdateTextBlockToolTip(textBlock, toolTipText);
                        }
                    }
                }
            }

            // Buttonの場合、ContentとToolTipを更新
            if (element is System.Windows.Controls.Button button)
            {
                var contentBinding = System.Windows.Data.BindingOperations.GetBinding(button, System.Windows.Controls.Button.ContentProperty);
                if (contentBinding == null && button.Content is string contentText)
                {
                    UpdateButtonByContent(button, contentText);
                }
                if (button.ToolTip is string toolTipText)
                {
                    UpdateButtonToolTip(button, toolTipText);
                }
            }

            // Wpf.Ui.Controls.Buttonの場合も更新
            if (element is Wpf.Ui.Controls.Button uiButton)
            {
                if (uiButton.ToolTip is string toolTipText)
                {
                    UpdateButtonToolTip(uiButton, toolTipText);
                }
            }

            // ListViewItemはスキップ（リスト項目が消えるのを防ぐ）
            if (element is System.Windows.Controls.ListViewItem)
            {
                return;
            }

            // 子要素を再帰的に処理
            var childrenCount = System.Windows.Media.VisualTreeHelper.GetChildrenCount(element);
            for (int i = 0; i < childrenCount; i++)
            {
                var child = System.Windows.Media.VisualTreeHelper.GetChild(element, i);
                UpdateLocalizedElementsInExplorerPage(child);
            }
        }

        /// <summary>
        /// テキストからキーを推測してTextBlockのToolTipを更新します
        /// </summary>
        private static void UpdateTextBlockToolTip(System.Windows.Controls.TextBlock textBlock, string toolTipText)
        {
            string? key = null;
            if (toolTipText == "パスを編集" || toolTipText == "Edit path")
                key = "EditPath";
            else if (toolTipText == "戻る" || toolTipText == "Go back")
                key = "GoBack";
            else if (toolTipText == "更新" || toolTipText == "Refresh")
                key = "Refresh";
            else if (toolTipText == "お気に入りに追加" || toolTipText == "Add to favorites")
                key = "AddToFavorites";
            else if (toolTipText == "パスをクリップボードにコピー" || toolTipText == "Copy path to clipboard")
                key = "CopyPathToClipboard";

            if (key != null)
            {
                textBlock.ToolTip = LocalizationHelper.GetString(key, toolTipText);
            }
        }

        /// <summary>
        /// コンテンツからキーを推測してButtonを更新します
        /// </summary>
        private static void UpdateButtonByContent(System.Windows.Controls.Button button, string contentText)
        {
            string? key = null;
            if (contentText == "戻る" || contentText == "Go back")
                key = "GoBack";
            else if (contentText == "更新" || contentText == "Refresh")
                key = "Refresh";

            if (key != null)
            {
                button.Content = LocalizationHelper.GetString(key, contentText);
            }
        }

        /// <summary>
        /// ToolTipからキーを推測してButtonのToolTipを更新します
        /// </summary>
        private static void UpdateButtonToolTip(System.Windows.Controls.Button button, string toolTipText)
        {
            string? key = null;
            if (toolTipText == "パスを編集" || toolTipText == "Edit path")
                key = "EditPath";
            else if (toolTipText == "戻る" || toolTipText == "Go back")
                key = "GoBack";
            else if (toolTipText == "更新" || toolTipText == "Refresh")
                key = "Refresh";
            else if (toolTipText == "お気に入りに追加" || toolTipText == "Add to favorites")
                key = "AddToFavorites";
            else if (toolTipText == "パスをクリップボードにコピー" || toolTipText == "Copy path to clipboard")
                key = "CopyPathToClipboard";

            if (key != null)
            {
                button.ToolTip = LocalizationHelper.GetString(key, toolTipText);
            }
        }

        /// <summary>
        /// ToolTipからキーを推測してWpf.Ui.Controls.ButtonのToolTipを更新します
        /// </summary>
        private static void UpdateButtonToolTip(Wpf.Ui.Controls.Button button, string toolTipText)
        {
            string? key = null;
            if (toolTipText == "パスを編集" || toolTipText == "Edit path")
                key = "EditPath";
            else if (toolTipText == "戻る" || toolTipText == "Go back")
                key = "GoBack";
            else if (toolTipText == "更新" || toolTipText == "Refresh")
                key = "Refresh";
            else if (toolTipText == "お気に入りに追加" || toolTipText == "Add to favorites")
                key = "AddToFavorites";
            else if (toolTipText == "パスをクリップボードにコピー" || toolTipText == "Copy path to clipboard")
                key = "CopyPathToClipboard";

            if (key != null)
            {
                button.ToolTip = LocalizationHelper.GetString(key, toolTipText);
            }
        }

        /// <summary>
        /// ビジュアルツリーから指定された型のすべての子要素を検索します
        /// </summary>
        private static System.Collections.Generic.IEnumerable<T> FindVisualChildren<T>(System.Windows.DependencyObject parent) where T : System.Windows.DependencyObject
        {
            if (parent == null)
                yield break;

            for (int i = 0; i < System.Windows.Media.VisualTreeHelper.GetChildrenCount(parent); i++)
            {
                var child = System.Windows.Media.VisualTreeHelper.GetChild(parent, i);
                if (child is T t)
                {
                    yield return t;
                }

                foreach (var childOfChild in FindVisualChildren<T>(child))
                {
                    yield return childOfChild;
                }
            }
        }

        /// <summary>
        /// 設定ページのテキストを更新します
        /// </summary>
        /// <param name="settingsWindow">設定ウィンドウ</param>
        private static void UpdateSettingsPageTexts(Views.Windows.SettingsWindow settingsWindow)
        {
            try
            {
                // すべてのTextBlockを検索して更新
                UpdateTextBlocksRecursive(settingsWindow);
                
                // すべてのComboBoxItemを検索して更新
                UpdateComboBoxItemsRecursive(settingsWindow);
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"設定ページテキスト更新エラー: {ex.Message}");
            }
        }

        /// <summary>
        /// 再帰的にTextBlockを検索して更新します
        /// </summary>
        /// <param name="element">開始要素</param>
        private static void UpdateTextBlocksRecursive(System.Windows.DependencyObject element)
        {
            if (element == null)
                return;

            // 重要なUI要素（TabControl、ListViewなど）は完全にスキップ
            if (element is System.Windows.Controls.TabControl || 
                element is System.Windows.Controls.ListView ||
                element is System.Windows.Controls.ListViewItem ||
                element is System.Windows.Controls.TabItem ||
                element is System.Windows.Controls.Primitives.TabPanel ||
                element is System.Windows.Controls.GridView ||
                element is System.Windows.Controls.GridViewColumn ||
                element is System.Windows.Controls.GridViewColumnHeader)
            {
                return;
            }

            // TextBlockの場合、Textプロパティを更新
            if (element is System.Windows.Controls.TextBlock textBlock)
            {
                // バインディングがない場合（MarkupExtensionを使用している場合）、明示的に更新
                var textBinding = System.Windows.Data.BindingOperations.GetBinding(textBlock, System.Windows.Controls.TextBlock.TextProperty);
                if (textBinding == null)
                {
                    // 現在のテキストからキーを推測して更新
                    var currentText = textBlock.Text;
                    if (!string.IsNullOrEmpty(currentText))
                    {
                        UpdateTextBlockByText(textBlock, currentText);
                    }
                }
                else
                {
                    // バインディングがある場合でも、MarkupExtensionの場合は再評価が必要
                    // Textプロパティを無効化して再評価を強制
                    textBlock.InvalidateProperty(System.Windows.Controls.TextBlock.TextProperty);
                }
            }

            // 子要素を再帰的に処理
            var childrenCount = System.Windows.Media.VisualTreeHelper.GetChildrenCount(element);
            for (int i = 0; i < childrenCount; i++)
            {
                var child = System.Windows.Media.VisualTreeHelper.GetChild(element, i);
                UpdateTextBlocksRecursive(child);
            }
        }

        /// <summary>
        /// テキストからキーを推測してTextBlockを更新します
        /// </summary>
        /// <param name="textBlock">TextBlock</param>
        /// <param name="currentText">現在のテキスト</param>
        private static void UpdateTextBlockByText(System.Windows.Controls.TextBlock textBlock, string currentText)
        {
            // 日本語のテキストからキーを推測
            string? key = null;
            if (currentText == "全般" || currentText == "General")
                key = "General";
            else if (currentText == "言語" || currentText == "Language")
                key = "Language";
            else if (currentText == "日付の形式" || currentText == "Date format")
                key = "DateFormat";
            else if (currentText == "例: 5秒前, 2020年12月31日" || 
                     currentText == "Example: 5 seconds ago, December 31, 2020" ||
                     currentText.StartsWith("例:") || 
                     currentText.StartsWith("Example:"))
                key = "DateFormatExample";
            else if (currentText == "外観" || currentText == "Appearance")
                key = "Appearance";
            else if (currentText == "レイアウト" || currentText == "Layout")
                key = "Layout";
            else if (currentText == "操作" || currentText == "Operation")
                key = "Operation";
            else if (currentText == "タグ" || currentText == "Tags")
                key = "Tags";
            else if (currentText == "開発者向けツール" || currentText == "Developer Tools")
                key = "DeveloperTools";
            else if (currentText == "高度な設定" || currentText == "Advanced Settings")
                key = "AdvancedSettings";
            else if (currentText == "FastExplorer について" || currentText == "About FastExplorer")
                key = "AboutApplication";

            if (key != null)
            {
                textBlock.Text = LocalizationHelper.GetString(key, currentText);
            }
        }

        /// <summary>
        /// 再帰的にComboBoxItemを検索して更新します
        /// </summary>
        /// <param name="element">開始要素</param>
        private static void UpdateComboBoxItemsRecursive(System.Windows.DependencyObject element)
        {
            if (element == null)
                return;

            // ComboBoxItemの場合、Contentプロパティを更新
            if (element is System.Windows.Controls.ComboBoxItem comboBoxItem)
            {
                var contentBinding = System.Windows.Data.BindingOperations.GetBinding(comboBoxItem, System.Windows.Controls.ComboBoxItem.ContentProperty);
                if (contentBinding == null)
                {
                    var currentContent = comboBoxItem.Content?.ToString();
                    if (currentContent != null)
                    {
                        UpdateComboBoxItemByContent(comboBoxItem, currentContent);
                    }
                }
            }

            // 子要素を再帰的に処理
            var childrenCount = System.Windows.Media.VisualTreeHelper.GetChildrenCount(element);
            for (int i = 0; i < childrenCount; i++)
            {
                var child = System.Windows.Media.VisualTreeHelper.GetChild(element, i);
                UpdateComboBoxItemsRecursive(child);
            }
        }

        /// <summary>
        /// コンテンツからキーを推測してComboBoxItemを更新します
        /// </summary>
        /// <param name="comboBoxItem">ComboBoxItem</param>
        /// <param name="currentContent">現在のコンテンツ</param>
        private static void UpdateComboBoxItemByContent(System.Windows.Controls.ComboBoxItem comboBoxItem, string currentContent)
        {
            string? key = null;
            if (currentContent == "アプリ" || currentContent == "App")
                key = "App";

            if (key != null)
            {
                comboBoxItem.Content = LocalizationHelper.GetString(key, currentContent);
            }
        }

        /// <summary>
        /// ウィンドウ内のLocalizationHelperExtensionを使用している要素を更新します
        /// </summary>
        /// <param name="element">開始要素</param>
        private static void UpdateLocalizedElements(System.Windows.DependencyObject element)
        {
            if (element == null)
                return;

            // GridViewColumnのHeaderを更新（ListViewの列ヘッダー）
            if (element is System.Windows.Controls.GridViewColumn gridViewColumn)
            {
                if (gridViewColumn.Header is string headerText)
                {
                    // 列ヘッダーのテキストからキーを推測して更新
                    string? key = null;
                    if (headerText == "名前" || headerText == "Name")
                        key = "Name";
                    else if (headerText == "サイズ" || headerText == "Size")
                        key = "Size";
                    else if (headerText == "種類" || headerText == "Type")
                        key = "Type";
                    else if (headerText == "更新日時" || headerText == "Last Modified")
                        key = "LastModified";

                    if (key != null)
                    {
                        gridViewColumn.Header = LocalizationHelper.GetString(key, headerText);
                    }
                }
                // GridViewColumnは子要素を持たないため、ここで終了
                return;
            }

            // 重要なUI要素（TabControl、ListViewなど）は完全にスキップ（子要素も処理しない）
            if (element is System.Windows.Controls.TabControl || 
                element is System.Windows.Controls.ListView ||
                element is System.Windows.Controls.ListViewItem ||
                element is System.Windows.Controls.TabItem ||
                element is System.Windows.Controls.Primitives.TabPanel ||
                element is System.Windows.Controls.GridView ||
                element is System.Windows.Controls.GridViewColumnHeader)
            {
                // これらの要素は完全にスキップ（タブやListViewが消えるのを防ぐ）
                // ただし、GridViewColumnは上で処理済み
                return;
            }

            // TextBlockの場合、Textプロパティを更新
            if (element is System.Windows.Controls.TextBlock textBlock)
            {
                // TextプロパティがLocalizationHelperExtensionで設定されている場合、明示的に再設定する
                var textBinding = System.Windows.Data.BindingOperations.GetBinding(textBlock, System.Windows.Controls.TextBlock.TextProperty);
                if (textBinding == null)
                {
                    // バインディングがない場合、MarkupExtensionを再評価するためにプロパティを明示的に再設定
                    var currentText = textBlock.Text;
                    // 一時的に空にしてから、無効化することで再評価を強制
                    textBlock.Text = string.Empty;
                    textBlock.InvalidateProperty(System.Windows.Controls.TextBlock.TextProperty);
                    // 元の値に戻す（MarkupExtensionが再評価される）
                    textBlock.Text = currentText;
                }
            }
            // ContentControlの場合、Contentプロパティを更新
            else if (element is System.Windows.Controls.ContentControl contentControl && !(element is System.Windows.Controls.TabItem))
            {
                var contentBinding = System.Windows.Data.BindingOperations.GetBinding(contentControl, System.Windows.Controls.ContentControl.ContentProperty);
                if (contentBinding == null)
                {
                    // バインディングがない場合、MarkupExtensionを再評価するためにプロパティを明示的に再設定
                    var currentContent = contentControl.Content;
                    contentControl.Content = null;
                    contentControl.InvalidateProperty(System.Windows.Controls.ContentControl.ContentProperty);
                    contentControl.Content = currentContent;
                }
            }
            // Buttonの場合、Contentプロパティを更新
            else if (element is System.Windows.Controls.Button button)
            {
                var contentBinding = System.Windows.Data.BindingOperations.GetBinding(button, System.Windows.Controls.Button.ContentProperty);
                if (contentBinding == null)
                {
                    var currentContent = button.Content;
                    button.Content = null;
                    button.InvalidateProperty(System.Windows.Controls.Button.ContentProperty);
                    button.Content = currentContent;
                }
            }

            // 子要素を再帰的に処理
            var childrenCount = System.Windows.Media.VisualTreeHelper.GetChildrenCount(element);
            for (int i = 0; i < childrenCount; i++)
            {
                var child = System.Windows.Media.VisualTreeHelper.GetChild(element, i);
                UpdateLocalizedElements(child);
            }
        }

        /// <summary>
        /// 背景画像の調整方法を文字列から設定します（ComboBox用）
        /// </summary>
        public string BackgroundImageStretchString
        {
            get => BackgroundImageStretch.ToString();
            set
            {
                if (Enum.TryParse<BackgroundImageStretch>(value, out var stretch))
                {
                    BackgroundImageStretch = stretch;
                    OnPropertyChanged(nameof(BackgroundImageStretchString));
                }
            }
        }

        /// <summary>
        /// 背景画像の垂直方向の配置を文字列から設定します（ComboBox用）
        /// </summary>
        public string BackgroundImageVerticalAlignmentString
        {
            get => BackgroundImageVerticalAlignment.ToString();
            set
            {
                if (Enum.TryParse<BackgroundImageAlignment>(value, out var alignment))
                {
                    BackgroundImageVerticalAlignment = alignment;
                    OnPropertyChanged(nameof(BackgroundImageVerticalAlignmentString));
                }
            }
        }

        /// <summary>
        /// 背景画像の水平方向の配置を文字列から設定します（ComboBox用）
        /// </summary>
        public string BackgroundImageHorizontalAlignmentString
        {
            get => BackgroundImageHorizontalAlignment.ToString();
            set
            {
                if (Enum.TryParse<BackgroundImageAlignment>(value, out var alignment))
                {
                    BackgroundImageHorizontalAlignment = alignment;
                    OnPropertyChanged(nameof(BackgroundImageHorizontalAlignmentString));
                }
            }
        }

        /// <summary>
        /// 背景画像の設定を保存します
        /// </summary>
        private void SaveBackgroundImageSettings()
        {
            var settings = _windowSettingsService.GetSettings();
            settings.BackgroundImagePath = BackgroundImagePath;
            settings.BackgroundImageOpacity = BackgroundImageOpacity;
            settings.BackgroundImageStretch = BackgroundImageStretch.ToString();
            settings.BackgroundImageVerticalAlignment = BackgroundImageVerticalAlignment.ToString();
            settings.BackgroundImageHorizontalAlignment = BackgroundImageHorizontalAlignment.ToString();
            _windowSettingsService.SaveSettings(settings);
        }

        /// <summary>
        /// 背景画像を適用します
        /// </summary>
        private void ApplyBackgroundImage()
        {
            Application.Current.Dispatcher.BeginInvoke(new System.Action(() =>
            {
                foreach (Window window in Application.Current.Windows)
                {
                    if (window is Views.Windows.MainWindow mainWindow)
                    {
                        mainWindow.ApplyBackgroundImage(BackgroundImagePath, BackgroundImageOpacity, BackgroundImageStretch, BackgroundImageVerticalAlignment, BackgroundImageHorizontalAlignment);
                    }
                }
            }), System.Windows.Threading.DispatcherPriority.Render);
        }

        #endregion

        #region 初期化

        /// <summary>
        /// ViewModelを初期化します
        /// </summary>
        private void InitializeViewModel()
        {
            CurrentTheme = ApplicationThemeManager.GetAppTheme();
            AppVersion = $"{LocalizationHelper.GetString("Version")} - {GetAssemblyVersion()}";
            CursorVersion = "2.2.43";
            WpfUiVersion = "4.1.0";

            // テーマカラーリストを初期化
            InitializeThemeColors();

            // 言語リストを初期化
            InitializeLanguages();

            // 分割ペインの設定を読み込む
            var settings = _windowSettingsService.GetSettings();
            IsSplitPaneEnabled = settings.IsSplitPaneEnabled;
            
            // 右クリックメニューの設定を読み込む
            // ContextMenuTypeを直接読み込む（UseFastExplorerContextMenuを読み込むと、OnUseFastExplorerContextMenuChangedが呼ばれてContextMenuTypeがリセットされるため）
            _isLoadingSettings = true; // 設定読み込み中フラグを設定
            try
            {
                var menuType = settings.ContextMenuType;
                System.Diagnostics.Debug.WriteLine($"SettingsViewModel: InitializeViewModel - Loading ContextMenuType from settings: {menuType} ({(int)menuType})");
                // ThemedShellは削除されたため、OSStandardに変換
                if (menuType == Services.ContextMenuType.ThemedShell)
                {
                    System.Diagnostics.Debug.WriteLine("SettingsViewModel: InitializeViewModel - ThemedShell is deprecated, converting to OSStandard");
                    menuType = Services.ContextMenuType.OSStandard;
                    // 設定ファイルにも保存
                    settings.ContextMenuType = menuType;
                    _windowSettingsService.SaveSettings(settings);
                }
                ContextMenuType = menuType;
                System.Diagnostics.Debug.WriteLine($"SettingsViewModel: InitializeViewModel - ContextMenuType loaded: {ContextMenuType} ({(int)ContextMenuType})");
            }
            finally
            {
                _isLoadingSettings = false;
            }
            
            // 日付形式の設定を読み込む
            DateFormat = settings.DateFormat;
            // DateFormatHelperも更新
            Helpers.DateFormatHelper.CurrentDateFormat = DateFormat;
            
            // DataGridの設定を読み込む
            // 背景画像の設定を読み込む
            _isLoadingSettings = true; // 設定読み込み中フラグを設定
            try
            {
                BackgroundImagePath = settings.BackgroundImagePath;
                // 不透明度を読み込む（0以下の場合はデフォルト値1.0を使用）
                var opacity = settings.BackgroundImageOpacity;
                if (opacity <= 0)
                {
                    opacity = 1.0;
                }
                BackgroundImageOpacity = opacity;
                
                // enumプロパティを更新し、文字列プロパティの変更通知も発火
                if (!string.IsNullOrEmpty(settings.BackgroundImageStretch) && Enum.TryParse<BackgroundImageStretch>(settings.BackgroundImageStretch, out var stretch))
                {
                    BackgroundImageStretch = stretch;
                }
                else
                {
                    BackgroundImageStretch = BackgroundImageStretch.FitToWindow;
                }
                OnPropertyChanged(nameof(BackgroundImageStretchString));
                
                if (!string.IsNullOrEmpty(settings.BackgroundImageVerticalAlignment) && Enum.TryParse<BackgroundImageAlignment>(settings.BackgroundImageVerticalAlignment, out var vAlign))
                {
                    BackgroundImageVerticalAlignment = vAlign;
                }
                else
                {
                    BackgroundImageVerticalAlignment = BackgroundImageAlignment.Center;
                }
                OnPropertyChanged(nameof(BackgroundImageVerticalAlignmentString));
                
                if (!string.IsNullOrEmpty(settings.BackgroundImageHorizontalAlignment) && Enum.TryParse<BackgroundImageAlignment>(settings.BackgroundImageHorizontalAlignment, out var hAlign))
                {
                    BackgroundImageHorizontalAlignment = hAlign;
                }
                else
                {
                    BackgroundImageHorizontalAlignment = BackgroundImageAlignment.Center;
                }
                OnPropertyChanged(nameof(BackgroundImageHorizontalAlignmentString));
            }
            finally
            {
                _isLoadingSettings = false; // 設定読み込み完了
            }
            
            // 現在選択されているテーマカラーを設定
            UpdateSelectedThemeColor();

            _isInitialized = true;
        }

        #endregion

        #region 言語設定

        /// <summary>
        /// テーマカラーリストを初期化します
        /// </summary>
        private void InitializeThemeColors()
        {
            ThemeColors.Clear();

            // ThemeColorクラスから定義済みのテーマカラーを取得
            var colors = Models.ThemeColor.GetDefaultThemeColors();

            foreach (var color in colors)
            {
                ThemeColors.Add(color);
            }
        }
        
        /// <summary>
        /// 言語リストを初期化します
        /// </summary>
        private void InitializeLanguages()
        {
            // 無限ループを防ぐため、_isLoadingSettingsフラグを設定
            _isLoadingSettings = true;
            try
            {
                AvailableLanguages.Clear();

                // 利用可能な言語を追加
                // 言語名称は直接読み込む（CurrentLanguageCodeを変更しない）
                var jaName = LoadLanguageName("ja-JP", LocalizationHelper.GetString("LanguageName"));
                var jaLanguage = new LanguageItem("ja-JP", jaName);
                System.Diagnostics.Debug.WriteLine($"日本語の言語名称: {jaName}");
                AvailableLanguages.Add(jaLanguage);

                var enName = LoadLanguageName("en-US", "English");
                var enLanguage = new LanguageItem("en-US", enName);
                System.Diagnostics.Debug.WriteLine($"英語の言語名称: {enName}");
                AvailableLanguages.Add(enLanguage);

                var zhHansName = LoadLanguageName("zh-Hans", "简体中文");
                var zhHansLanguage = new LanguageItem("zh-Hans", zhHansName);
                System.Diagnostics.Debug.WriteLine($"中国語（簡体字）の言語名称: {zhHansName}");
                AvailableLanguages.Add(zhHansLanguage);

                var esName = LoadLanguageName("es-ES", "Español");
                var esLanguage = new LanguageItem("es-ES", esName);
                System.Diagnostics.Debug.WriteLine($"スペイン語の言語名称: {esName}");
                AvailableLanguages.Add(esLanguage);

                var deName = LoadLanguageName("de-DE", "Deutsch");
                var deLanguage = new LanguageItem("de-DE", deName);
                System.Diagnostics.Debug.WriteLine($"ドイツ語の言語名称: {deName}");
                AvailableLanguages.Add(deLanguage);

                var frName = LoadLanguageName("fr-FR", "Français");
                var frLanguage = new LanguageItem("fr-FR", frName);
                System.Diagnostics.Debug.WriteLine($"フランス語の言語名称: {frName}");
                AvailableLanguages.Add(frLanguage);

                var koName = LoadLanguageName("ko-KR", "한국어");
                var koLanguage = new LanguageItem("ko-KR", koName);
                System.Diagnostics.Debug.WriteLine($"韓国語の言語名称: {koName}");
                AvailableLanguages.Add(koLanguage);

                var hiName = LoadLanguageName("hi-IN", "हिन्दी");
                var hiLanguage = new LanguageItem("hi-IN", hiName);
                System.Diagnostics.Debug.WriteLine($"ヒンディー語の言語名称: {hiName}");
                AvailableLanguages.Add(hiLanguage);

                System.Diagnostics.Debug.WriteLine($"利用可能な言語数: {AvailableLanguages.Count}");
                foreach (var lang in AvailableLanguages)
                {
                    System.Diagnostics.Debug.WriteLine($"  - {lang.Code}: {lang.Name}");
                }

                // 現在の言語を設定から読み込んで選択
                var settings = _windowSettingsService.GetSettings();
                var currentLanguageCode = settings.LanguageCode ?? "ja-JP";
                var selectedLang = AvailableLanguages.FirstOrDefault(l => l.Code == currentLanguageCode) ?? AvailableLanguages.First();
                
                // SelectedLanguageを設定する（_isLoadingSettingsがtrueの間はOnSelectedLanguageChangedが実行されない）
                SelectedLanguage = selectedLang;
                System.Diagnostics.Debug.WriteLine($"選択された言語: {SelectedLanguage?.Code} - {SelectedLanguage?.Name}");
            }
            finally
            {
                _isLoadingSettings = false;
            }
        }

        /// <summary>
        /// 指定された言語コードの言語名称を読み込みます（CurrentLanguageCodeを変更せずに）
        /// </summary>
        /// <param name="languageCode">言語コード（例: "ja-JP", "en-US"）</param>
        /// <param name="defaultName">デフォルト名称</param>
        /// <returns>言語名称</returns>
        private string LoadLanguageName(string languageCode, string defaultName)
        {
            try
            {
                var assembly = System.Reflection.Assembly.GetExecutingAssembly();
                var assemblyLocation = assembly.Location;
                var assemblyDirectory = Path.GetDirectoryName(assemblyLocation);
                if (string.IsNullOrEmpty(assemblyDirectory))
                {
                    assemblyDirectory = AppDomain.CurrentDomain.BaseDirectory;
                }

                // まず指定された言語の.reswファイルを試す
                var reswFilePath = Path.Combine(assemblyDirectory, "Strings", languageCode, "Resources.resw");
                
                if (File.Exists(reswFilePath))
                {
                    var languageDict = LoadFromReswFile(reswFilePath);
                    if (languageDict != null && languageDict.TryGetValue("LanguageName", out var name) && !string.IsNullOrEmpty(name))
                    {
                        System.Diagnostics.Debug.WriteLine($"ResWファイルから言語名称を読み込みました ({languageCode}): {name}");
                        return name;
                    }
                }

                // .reswファイルが見つからない場合は英語を試す
                if (languageCode != "en-US")
                {
                    var englishReswFilePath = Path.Combine(assemblyDirectory, "Strings", "en-US", "Resources.resw");
                    
                    if (File.Exists(englishReswFilePath))
                    {
                        var languageDict = LoadFromReswFile(englishReswFilePath);
                        if (languageDict != null && languageDict.TryGetValue("LanguageName", out var name) && !string.IsNullOrEmpty(name))
                        {
                            System.Diagnostics.Debug.WriteLine($"言語ファイルが見つからないため、英語の言語名称を使用します: {languageCode}");
                            return name;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"言語名称の読み込みエラー ({languageCode}): {ex.Message}");
                System.Diagnostics.Debug.WriteLine($"スタックトレース: {ex.StackTrace}");
            }

            System.Diagnostics.Debug.WriteLine($"デフォルト名称を使用します ({languageCode}): {defaultName}");
            return defaultName;
        }

        /// <summary>
        /// .reswファイルからリソースを読み込みます
        /// </summary>
        /// <param name="reswFilePath">.reswファイルのパス</param>
        /// <returns>リソースの辞書</returns>
        private Dictionary<string, string>? LoadFromReswFile(string reswFilePath)
        {
            try
            {
                var result = new Dictionary<string, string>();
                var doc = XDocument.Load(reswFilePath);
                var root = doc.Root;
                if (root == null)
                {
                    return null;
                }

                // XNamespaceを定義
                XNamespace ns = "";

                // data要素を取得
                var dataElements = root.Elements(ns + "data");
                
                foreach (var dataElement in dataElements)
                {
                    var nameAttribute = dataElement.Attribute("name");
                    if (nameAttribute == null)
                    {
                        continue;
                    }

                    var key = nameAttribute.Value;
                    var valueElement = dataElement.Element(ns + "value");
                    if (valueElement != null)
                    {
                        var value = valueElement.Value;
                        // XMLエスケープを解除
                        value = UnescapeXml(value);
                        result[key] = value;
                    }
                }

                return result;
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"ResWファイルの読み込みエラー: {ex.Message}");
                return null;
            }
        }

        /// <summary>
        /// XMLエスケープを解除します
        /// </summary>
        /// <param name="text">エスケープされたテキスト</param>
        /// <returns>エスケープ解除されたテキスト</returns>
        private static string UnescapeXml(string text)
        {
            if (string.IsNullOrEmpty(text))
            {
                return text;
            }

            // XMLエンティティをデコード
            text = text.Replace("&amp;", "&");
            text = text.Replace("&lt;", "<");
            text = text.Replace("&gt;", ">");
            text = text.Replace("&quot;", "\"");
            text = text.Replace("&apos;", "'");
            // XMLの改行エンティティを実際の改行に変換
            text = text.Replace("&#xA;", "\n");
            text = text.Replace("&#xD;", "\r");
            
            return text;
        }

        #endregion

        #region テーマカラー管理

        /// <summary>
        /// 現在選択されているテーマカラーを更新します
        /// </summary>
        private void UpdateSelectedThemeColor()
        {
            var settings = _windowSettingsService.GetSettings();
            var themeColorCode = settings.ThemeColorCode;
            
            if (!string.IsNullOrEmpty(themeColorCode))
            {
                // 保存されているテーマカラーと一致するものを選択
                SelectedThemeColor = ThemeColors.FirstOrDefault(tc => tc.ColorCode == themeColorCode);
                
                // アクセントブラシを更新
                if (SelectedThemeColor != null && SelectedThemeColor.Color is System.Windows.Media.SolidColorBrush brush)
                {
                    SelectedAccentBrush = brush;
                    // 薄いブラシも作成（透明度40）
                    var color = brush.Color;
                    SelectedAccentLightBrush = new System.Windows.Media.SolidColorBrush(System.Windows.Media.Color.FromArgb(40, color.R, color.G, color.B));
                }
                else
                {
                    // デフォルトの青色を設定
                    SelectedAccentBrush = new System.Windows.Media.SolidColorBrush(System.Windows.Media.Color.FromRgb(0, 120, 212));
                    SelectedAccentLightBrush = new System.Windows.Media.SolidColorBrush(System.Windows.Media.Color.FromArgb(40, 0, 120, 212));
                }
            }
            else
            {
                SelectedThemeColor = null;
                // デフォルトの青色を設定
                SelectedAccentBrush = new System.Windows.Media.SolidColorBrush(System.Windows.Media.Color.FromRgb(0, 120, 212));
                SelectedAccentLightBrush = new System.Windows.Media.SolidColorBrush(System.Windows.Media.Color.FromArgb(40, 0, 120, 212));
            }
        }

        /// <summary>
        /// 実行中のアセンブリのバージョンを取得します
        /// </summary>
        /// <returns>アセンブリのバージョン文字列</returns>
        private string GetAssemblyVersion()
        {
            // パフォーマンス最適化：アセンブリバージョンは変更されないのでキャッシュ
            // 実行中のアセンブリ（FastExplorer.exe）のバージョン情報を取得
            return _cachedAssemblyVersion ??= 
                System.Reflection.Assembly.GetExecutingAssembly().GetName().Version?.ToString() ?? String.Empty;
        }

        #endregion

        #region テーマ管理

        /// <summary>
        /// テーマを変更します
        /// </summary>
        /// <param name="parameter">テーマパラメータ（"theme_light"またはその他）</param>
        [RelayCommand]
        private void OnChangeTheme(string parameter)
        {
            ApplicationTheme newTheme;
            switch (parameter)
            {
                case "theme_light":
                    if (CurrentTheme == ApplicationTheme.Light)
                        break;

                    newTheme = ApplicationTheme.Light;
                    ApplyTheme(newTheme);
                    break;

                default:
                    if (CurrentTheme == ApplicationTheme.Dark)
                        break;

                    newTheme = ApplicationTheme.Dark;
                    ApplyTheme(newTheme);
                    break;
            }
        }
        
        /// <summary>
        /// テーマを適用します（起動時と同じロジック）
        /// </summary>
        private void ApplyTheme(ApplicationTheme theme)
        {
            try
            {
                // ThemesDictionaryのThemeプロパティを先に更新（ApplicationThemeManager.Apply()の前に）
                if (System.Windows.Application.Current.Resources is System.Windows.ResourceDictionary mainDictionary)
                {
                    var mergedDictionaries = mainDictionary.MergedDictionaries;
                    // LINQクエリを直接ループに置き換え（メモリ割り当てを削減）
                    System.Windows.ResourceDictionary? themesDict = null;
                    foreach (var dict in mergedDictionaries)
                    {
                        if (dict is System.Windows.ResourceDictionary rd && rd.GetType().Name == ThemesDictionaryTypeName)
                        {
                            themesDict = rd;
                            break;
                        }
                    }
                    
                    if (themesDict != null)
                    {
                        // リフレクション結果をキャッシュ（パフォーマンス向上）
                        if (_cachedThemeProperty == null)
                        {
                            _cachedThemeProperty = themesDict.GetType().GetProperty("Theme");
                        }
                        var themeProperty = _cachedThemeProperty;
                        if (themeProperty != null)
                        {
                            var themeType = themeProperty.PropertyType;
                            // ApplicationTheme.Unknownの場合は、システムテーマを取得
                            if (theme == ApplicationTheme.Unknown)
                            {
                                var systemTheme = ApplicationThemeManager.GetSystemTheme();
                                var themeValue = Enum.Parse(themeType, systemTheme == SystemTheme.Dark ? "Dark" : "Light");
                                themeProperty.SetValue(themesDict, themeValue);
                            }
                            else
                            {
                                var themeValue = Enum.Parse(themeType, theme == ApplicationTheme.Dark ? "Dark" : "Light");
                                themeProperty.SetValue(themesDict, themeValue);
                            }
                        }
                    }
                }

                // テーマを適用
                ApplicationThemeManager.Apply(theme);
                CurrentTheme = theme;

                // テーマ設定を保存
                SaveTheme(theme);
                
                // MainWindowのSystemThemeWatcherを更新
                // テーマが"System"の場合のみ有効化、それ以外は無効化
                UpdateMainWindowSystemThemeWatcher(theme);
                
                // テーマに応じてテーマカラーを適用またはリセット
                if (theme == ApplicationTheme.Light)
                {
                    // ライトモードの場合は、保存されたテーマカラーを適用
                    var settings = _windowSettingsService.GetSettings();
                    var themeColorCode = settings.ThemeColorCode;
                    if (!string.IsNullOrEmpty(themeColorCode))
                    {
                        App.ApplyThemeColorFromSettings(settings);
                        
                        // 選択状態を更新
                        UpdateSelectedThemeColor();
                        
                        // MainWindowの背景色を再適用
                        var mainColor = FastColorConverter.ParseHexColor(themeColorCode);
                        var secondaryColorCode = settings.ThemeSecondaryColorCode;
                        if (!string.IsNullOrEmpty(secondaryColorCode))
                        {
                            var secondaryColor = FastColorConverter.ParseHexColor(secondaryColorCode);
                            var mainBrush = new SolidColorBrush(mainColor);
                            var secondaryBrush = new SolidColorBrush(secondaryColor);
                            
                            Application.Current.Dispatcher.BeginInvoke(new System.Action(() =>
                            {
                                foreach (Window window in Application.Current.Windows)
                                {
                                    if (window is Views.Windows.MainWindow mainWindow)
                                    {
                                        mainWindow.Background = mainBrush;
                                        var navigationView = FindVisualChild<Wpf.Ui.Controls.NavigationView>(mainWindow);
                                        if (navigationView != null)
                                        {
                                            navigationView.Background = secondaryBrush;
                                        }
                                    }
                                }
                            }), System.Windows.Threading.DispatcherPriority.Background);
                        }
                    }
                }
                else if (theme == ApplicationTheme.Dark)
                {
                    // ダークモードの場合は、デフォルトのダークテーマカラーにリセット
                    App.ResetToDefaultDarkThemeColors();
                    // ダークモードでは選択状態を保持（視覚的な選択は表示するが、適用はしない）
                }
                else
                {
                    // システムテーマ（Unknown）の場合は、システムのテーマに応じて処理
                    var systemTheme = ApplicationThemeManager.GetSystemTheme();
                    if (systemTheme == SystemTheme.Light)
                    {
                        var settings = _windowSettingsService.GetSettings();
                        var themeColorCode = settings.ThemeColorCode;
                        if (!string.IsNullOrEmpty(themeColorCode))
                        {
                            App.ApplyThemeColorFromSettings(settings);
                            UpdateSelectedThemeColor();
                        }
                    }
                    else
                    {
                        // システムがダークモードの場合は、デフォルトのダークテーマカラーにリセット
                        App.ResetToDefaultDarkThemeColors();
                    }
                }
                
                // リソースディクショナリーも即座に更新（起動時と同じ）
                App.UpdateThemeResourcesInternal();
                
                // UpdateThemeResourcesInternal内でリソースの無効化が実行されるが、
                // 確実にリソースが更新されるように、追加でリソースを無効化
                // Loaded優先度で実行して、UpdateThemeResourcesInternalの処理の後に実行されるようにする
                System.Windows.Application.Current.Dispatcher.BeginInvoke(new System.Action(() =>
                {
                    // すべてのウィンドウのリソースを強制的に再評価
                    var windows = Application.Current.Windows;
                    var windowCount = windows.Count;
                    for (int i = 0; i < windowCount; i++)
                    {
                        var window = windows[i];
                        if (window == null)
                            continue;
                            
                        // ウィンドウのForegroundプロパティを無効化してDynamicResourceを再評価
                        window.InvalidateProperty(Window.ForegroundProperty);
                        
                        // ウィンドウのリソースを無効化（再帰的にすべてのコントロールを処理）
                        App.InvalidateResourcesRecursive(window);
                        
                        // レイアウトを更新（一度だけ）
                        window.UpdateLayout();
                        
                        // MainWindowのスタイルを更新
                        if (window is Views.Windows.MainWindow mainWindow)
                        {
                            Views.Windows.MainWindow.InvalidateTabAndListViewStyles(mainWindow);
                        }
                        // SettingsWindowの背景色をクリア
                        else if (window is Views.Windows.SettingsWindow settingsWindow)
                        {
                            // 背景色をクリアして、DynamicResourceを使用するように戻す
                            settingsWindow.ClearValue(Window.BackgroundProperty);
                        }
                    }
                    
                    // すべてのThemedSvgIconインスタンスを更新
                    ThemedSvgIcon.RefreshAllInstances();
                }), System.Windows.Threading.DispatcherPriority.Loaded);
            }
            catch
            {
                // エラーハンドリング：デフォルトのテーマ（システムテーマ）を使用
                ApplicationThemeManager.Apply(ApplicationTheme.Unknown);
            }
        }

        /// <summary>
        /// テーマ設定を保存します
        /// </summary>
        /// <param name="theme">保存するテーマ</param>
        private void SaveTheme(ApplicationTheme theme)
        {
            var settings = _windowSettingsService.GetSettings();
            settings.Theme = theme switch
            {
                ApplicationTheme.Light => "Light",
                ApplicationTheme.Dark => "Dark",
                _ => "System" // ApplicationTheme.Unknownの場合は"System"として保存
            };
            _windowSettingsService.SaveSettings(settings);
        }

        /// <summary>
        /// MainWindowのSystemThemeWatcherを更新します
        /// </summary>
        /// <param name="theme">現在のテーマ</param>
        private void UpdateMainWindowSystemThemeWatcher(ApplicationTheme theme)
        {
            // MainWindowを取得
            foreach (Window window in System.Windows.Application.Current.Windows)
            {
                if (window is Views.Windows.MainWindow mainWindow)
                {
                    // テーマが"System"（Unknown）の場合のみ、SystemThemeWatcherを有効化
                    // "Light"または"Dark"に設定されている場合は、システムテーマの変更を無視する
                    if (theme == ApplicationTheme.Unknown)
                    {
                        // 既に監視されている場合は何もしない（重複を避ける）
                        // SystemThemeWatcherは内部的に重複チェックを行うため、安全に呼び出せる
                        SystemThemeWatcher.Watch(mainWindow);
                    }
                    else
                    {
                        // 手動でテーマを設定している場合は、SystemThemeWatcherを無効化
                        SystemThemeWatcher.UnWatch(mainWindow);
                    }
                    break;
                }
            }
        }


        #endregion

        #region テーマカラー選択

        /// <summary>
        /// テーマカラーを選択します
        /// </summary>
        /// <param name="themeColor">選択されたテーマカラー</param>
        [RelayCommand]
        private void SelectThemeColor(ThemeColor? themeColor)
        {
            if (themeColor == null)
                return;

            try
            {
                // 現在のテーマがライトモードでない場合は、ライトモードに変更してからテーマカラーを適用
                var currentTheme = ApplicationThemeManager.GetAppTheme();
                if (currentTheme != ApplicationTheme.Light)
                {
                    // ダークモードの場合は、ライトモードに変更してからテーマカラーを適用
                    ApplyTheme(ApplicationTheme.Light);
                }

                // 選択されたテーマカラーを更新
                SelectedThemeColor = themeColor;
                
                // アクセントブラシを更新（設定ウィンドウのUI用）
                if (themeColor.Color is System.Windows.Media.SolidColorBrush brush)
                {
                    SelectedAccentBrush = brush;
                    // 薄いブラシも作成（透明度40）
                    var color = brush.Color;
                    SelectedAccentLightBrush = new System.Windows.Media.SolidColorBrush(System.Windows.Media.Color.FromArgb(40, color.R, color.G, color.B));
                }
                
                // テーマカラーを保存
                var settings2 = _windowSettingsService.GetSettings();
                settings2.ThemeColorName = themeColor.Name;
                settings2.ThemeColorCode = themeColor.ColorCode;
                settings2.ThemeSecondaryColorCode = themeColor.SecondaryColorCode;
                settings2.ThemeThirdColorCode = themeColor.ThirdColorCode;
                _windowSettingsService.SaveSettings(settings2);

                // 色計算を1回だけ実行（高速なカスタム変換を使用）
                var mainColor = FastColorConverter.ParseHexColor(themeColor.ColorCode);
                var secondaryColor = FastColorConverter.ParseHexColor(themeColor.SecondaryColorCode);
                var mainBrush = new SolidColorBrush(mainColor);
                var secondaryBrush = new SolidColorBrush(secondaryColor);
                // 輝度計算を最適化（定数を事前計算）
                var luminance = (0.299 * mainColor.R + 0.587 * mainColor.G + 0.114 * mainColor.B) * 0.00392156862745098; // 1/255を事前計算
                var statusBarTextColor = luminance > 0.5 ? Colors.Black : Colors.White;
                var statusBarTextBrush = new SolidColorBrush(statusBarTextColor);

                // リソースを更新（計算済みの色を渡して重複計算を回避）
                App.ApplyThemeColorFromSettings(settings2, (mainColor, secondaryColor));

                // MainWindowの背景色を直接更新（SettingsWindowには適用しない）
                // 優先度をBackgroundに変更して、UIの応答性を維持
                Application.Current.Dispatcher.BeginInvoke(new System.Action(() =>
                {
                    // MainWindowのみを対象にする
                    foreach (Window window in Application.Current.Windows)
                    {
                        // SettingsWindowは除外
                        if (window is Views.Windows.MainWindow mainWindow)
                        {
                            // ウィンドウの背景色を直接設定
                            mainWindow.Background = mainBrush;

                            // ウィンドウ内のNavigationViewの背景色も更新
                            var navigationView = FindVisualChild<Wpf.Ui.Controls.NavigationView>(mainWindow);
                            if (navigationView != null)
                            {
                                navigationView.Background = secondaryBrush;
                            }

                            // ウィンドウのリソースを無効化
                            mainWindow.InvalidateProperty(System.Windows.FrameworkElement.StyleProperty);
                            mainWindow.InvalidateProperty(System.Windows.Controls.Control.BackgroundProperty);

                            // タブとListViewの選択中の色を更新するため、スタイルを無効化してDynamicResourceの再評価を強制
                            Views.Windows.MainWindow.InvalidateTabAndListViewStyles(mainWindow);
                        }
                    }
                }), System.Windows.Threading.DispatcherPriority.Background);
            }
            catch (Exception)
            {
            }
        }

        #endregion

        #region 背景画像管理

        /// <summary>
        /// 背景画像を参照するコマンド
        /// </summary>
        [RelayCommand]
        private void BrowseBackgroundImage()
        {
            var openFileDialog = new OpenFileDialog
            {
                Filter = "画像ファイル|*.png;*.jpg;*.jpeg;*.bmp;*.gif;*.tiff;*.webp|すべてのファイル|*.*",
                Title = LocalizationHelper.GetString("SelectBackgroundImage")
            };

            if (openFileDialog.ShowDialog() == true)
            {
                BackgroundImagePath = openFileDialog.FileName;
            }
        }

        /// <summary>
        /// 背景画像をクリアするコマンド
        /// </summary>
        [RelayCommand]
        private void ClearBackgroundImage()
        {
            BackgroundImagePath = null;
        }

        #endregion

        #region ビジュアルツリー操作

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

            // パフォーマンス最適化：GetChildrenCountを一度だけ呼び出す
            var childrenCount = System.Windows.Media.VisualTreeHelper.GetChildrenCount(parent);
            for (int i = 0; i < childrenCount; i++)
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

        /// <summary>
        /// ビジュアルツリー内の指定された名前と型の子要素を検索します
        /// </summary>
        /// <typeparam name="T">検索する型</typeparam>
        /// <param name="parent">親要素</param>
        /// <param name="name">要素の名前</param>
        /// <returns>見つかった要素、見つからない場合はnull</returns>
        private static T? FindVisualChildByName<T>(System.Windows.DependencyObject parent, string name) where T : System.Windows.FrameworkElement
        {
            if (parent == null)
                return null;

            // パフォーマンス最適化：GetChildrenCountを一度だけ呼び出す
            var childrenCount = System.Windows.Media.VisualTreeHelper.GetChildrenCount(parent);
            for (int i = 0; i < childrenCount; i++)
            {
                var child = System.Windows.Media.VisualTreeHelper.GetChild(parent, i);
                if (child is T t && t.Name == name)
                {
                    return t;
                }

                var childOfChild = FindVisualChildByName<T>(child, name);
                if (childOfChild != null)
                {
                    return childOfChild;
                }
            }

            return null;
        }

        /// <summary>
        /// 再帰的に要素内のすべてのDependencyObjectのリソースを無効化します
        /// </summary>
        /// <param name="element">開始要素</param>
        private static void InvalidateResourcesRecursive(System.Windows.DependencyObject element)
        {
            if (element == null)
                return;

            // FrameworkElementの場合、Styleプロパティを無効化
            if (element is System.Windows.FrameworkElement frameworkElement)
            {
                frameworkElement.InvalidateProperty(System.Windows.FrameworkElement.StyleProperty);
            }

            // パフォーマンス最適化：GetChildrenCountを一度だけ呼び出す
            var childrenCount = System.Windows.Media.VisualTreeHelper.GetChildrenCount(element);
            for (int i = 0; i < childrenCount; i++)
            {
                var child = System.Windows.Media.VisualTreeHelper.GetChild(element, i);
                InvalidateResourcesRecursive(child);
            }
        }

        #endregion

        #region アプリケーション再起動

        /// <summary>
        /// アプリケーションを再起動します
        /// </summary>
        private void RestartApplication()
        {
            try
            {
                // 実行ファイルパスを取得（.NET 6以降のEnvironment.ProcessPathを使用、フォールバックあり）
                string? exePath = null;
                
                // .NET 6以降の場合
                if (Environment.ProcessPath != null)
                {
                    exePath = Environment.ProcessPath;
                }
                // フォールバック: アセンブリの場所から取得
                else
                {
                    var assemblyLocation = System.Reflection.Assembly.GetExecutingAssembly().Location;
                    if (!string.IsNullOrEmpty(assemblyLocation))
                    {
                        exePath = assemblyLocation;
                    }
                    // さらにフォールバック: プロセスのメインモジュールから取得
                    else
                    {
                        exePath = System.Diagnostics.Process.GetCurrentProcess().MainModule?.FileName;
                    }
                }

                if (!string.IsNullOrEmpty(exePath) && System.IO.File.Exists(exePath))
                {
                    // 新しいプロセスを起動してから現在のプロセスを終了
                    System.Diagnostics.Process.Start(exePath);
                    Application.Current.Shutdown();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"アプリケーション再起動エラー: {ex.Message}");
            }
        }

        #endregion
    }
}

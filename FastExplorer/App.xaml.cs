using FastExplorer.Data;
using FastExplorer.Helpers;
using FastExplorer.Helpers.Converter;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.ViewModels.Windows;
using FastExplorer.Views.Pages;
using FastExplorer.Views.Windows;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;
using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Media;
using System.Windows.Threading;
using Wpf.Ui;
using Wpf.Ui.Appearance;
using Wpf.Ui.Controls;
using Wpf.Ui.DependencyInjection;
using Wpf.Ui.Markup;
using FastExplorer.Logging;

namespace FastExplorer
{
    /// <summary>
    /// App.xamlの相互作用ロジック。
    /// 意図：アプリのエントリポイント。DI（IHost）・テーマ・ウィンドウ設定の読み込み・起動/終了の処理を担当する。
    /// 必要性：ConfigureServices で各サービスを登録し、OnStartup でウィンドウ設定を読み込んでから MainWindow を表示する。テーマは起動時に適用してちらつきを防ぐ。
    /// </summary>
    public partial class App
    {
        private ResourceDictionary? _darkThemeResources = null;

        // The.NET Generic Host provides dependency injection, configuration, logging, and other services.
        // https://docs.microsoft.com/dotnet/core/extensions/generic-host
        // https://docs.microsoft.com/dotnet/core/extensions/dependency-injection
        // https://docs.microsoft.com/dotnet/core/extensions/configuration
        // https://docs.microsoft.com/dotnet/core/extensions/logging
        private static readonly IHost _host = Host
            .CreateDefaultBuilder()
            .ConfigureAppConfiguration(c => 
            { 
                var basePath = Path.GetDirectoryName(AppContext.BaseDirectory);
                if (basePath != null && basePath.Length > 0)
                {
                    c.SetBasePath(basePath);
                }
            })
            .ConfigureLogging(logging =>
            {
                // 例外時のみファイル出力する方針のため、最小構成にする
                logging.ClearProviders();
                logging.SetMinimumLevel(LogLevel.Error);

                // MSIX/Program Files 配下など、BaseDirectory は書き込み不可になり得るため、
                // ユーザーごとの LocalAppData 配下へ出力する。
                var logDir = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "FastExplorer",
                    "logs");
                logging.AddProvider(new RollingFileLoggerProvider(new RollingFileLoggerOptions
                {
                    LogDirectoryPath = logDir,
                    FilePrefix = "FastExplorer",
                    MinimumLevel = LogLevel.Error,
                    MaxFileBytes = 100L * 1024L * 1024L,
                    RetentionDays = 7
                }));
            })
            .ConfigureServices((context, services) =>
            {
                services.AddNavigationViewPageProvider();

                services.AddHostedService<ApplicationHostService>();

                // Theme manipulation
                services.AddSingleton<IThemeService, ThemeService>();

                // TaskBar manipulation
                services.AddSingleton<ITaskBarService, TaskBarService>();

                // Service containing navigation, same as INavigationWindow... but without window
                services.AddSingleton<INavigationService, NavigationService>();

                // Snackbar service
                services.AddSingleton<ISnackbarService, SnackbarService>();

                // Main window with navigation
                services.AddSingleton<INavigationWindow, MainWindow>();
                services.AddSingleton<MainWindowViewModel>(sp =>
                {
                    var favoriteService = sp.GetRequiredService<Services.FavoriteService>();
                    var fileSystemService = sp.GetRequiredService<Services.FileSystemService>();
                    return new MainWindowViewModel(favoriteService, fileSystemService);
                });

                // FileSystemService
                services.AddSingleton<Services.FileSystemService>();

                // FavoriteService
                services.AddSingleton<FavoriteService>(_ => (Current as App)?.CreateFavoriteService() ?? new FavoriteService());

                // WindowSettingsService
                services.AddSingleton<Services.WindowSettingsService>();

                // UndoRedoService
                services.AddSingleton<Services.UndoRedoService>();

                // RecycleBinService
                services.AddSingleton<Services.RecycleBinService>();

                services.AddSingleton<Views.Pages.ExplorerPage>();
                services.AddSingleton<ViewModels.Pages.ExplorerPageViewModel>();
                services.AddSingleton<SettingsViewModel>();
            }).Build();

        /// <summary>
        /// サービスプロバイダーを取得します
        /// </summary>
        public static IServiceProvider Services
        {
            get { return _host.Services; }
        }

        // コマンドライン引数で指定されたパスを保存
        private static string? _startupPath = null;
        // 単一タブモードで起動するかどうか（タブを移動する場合）
        private static bool _isSingleTabMode = false;
        // ウィンドウの位置（ドロップ位置）
        private static System.Windows.Point? _windowPosition = null;
        private bool _launchPrepared;
        private bool _residentDisabledAtSignIn;
        private Task<FavoriteService.StartupFile>? _favoritesRead;
        private FavoriteService.StartupFile? _startupFavorites;

        private FavoriteService CreateFavoriteService()
        {
            var file = _startupFavorites;
            _startupFavorites = null;
            return new FavoriteService(file);
        }
        private Services.WindowSettings? _launchSettings;

        internal void PrepareLaunch(string[] args)
        {
            if (_launchPrepared) return;
            _launchPrepared = true;

            var startupSettings = LoadStartupSettings();
            if (!InitializeStoreRestart(args, ref startupSettings))
            {
                _restartActivationRejected = true;
                return;
            }
            if (WaitingForFirstShow)
            {
                _residentDisabledAtSignIn = startupSettings?.KeepRunningInBackground == false;
                if (startupSettings?.KeepRunningInBackground != true ||
                    (_prewarmLease = ResidentActivation.ReservePrewarm()) == null)
                {
                    _restartActivationRejected = true;
                    return;
                }
            }
            _favoritesRead = FavoriteService.ReadForStartupAsync();
            _launchSettings = startupSettings;
            bool storeRestartActivation = args.Length > 0 && args[0] == StoreRestartSession.Argument;
            if (storeRestartActivation) _startupSettingsForService = startupSettings;

            // コマンドライン引数を処理
            if (!storeRestartActivation && args.Length > 0)
            {
                var firstArg = args[0];
                if (!string.IsNullOrEmpty(firstArg))
                {
                    // "--single-tab"フラグをチェック
                    if (firstArg == "--single-tab")
                    {
                        _isSingleTabMode = true;
                        
                        // 引数を順番に処理
                        for (int i = 1; i < args.Length; i++)
                        {
                            var arg = args[i];
                            if (string.IsNullOrEmpty(arg))
                                continue;
                            
                            // "--position"フラグをチェック
                            if (arg == "--position" && i + 1 < args.Length)
                            {
                                var positionArg = args[i + 1];
                                if (FastExplorer.Services.WindowLaunchPosition.TryParse(positionArg, out var position))
                                {
                                    _windowPosition = position;
                                }
                                i++; // 次の引数も処理済み
                            }
                            else if (string.IsNullOrEmpty(_startupPath))
                            {
                                // パス引数（最初の非フラグ引数）
                                arg = arg.Trim('"');
                                if (!string.IsNullOrEmpty(arg))
                                {
                                    _startupPath = arg;
                                }
                            }
                        }
                    }
                    else
                    {
                        // 引用符を削除
                        firstArg = firstArg.Trim('"');
                        if (!string.IsNullOrEmpty(firstArg))
                        {
                            _startupPath = firstArg;
                        }
                    }
                }
            }

            // アプリのリソース・ウィンドウ・ページの生成と同時に一覧を列挙する。
            if (!WaitingForFirstShow) StartupDirectoryPrefetch.Shared.Prepare(startupSettings, _startupPath, _isSingleTabMode);
        }

        private async void OnStartup(object sender, StartupEventArgs e)
        {
            InitializeExceptionLogging();
            PrepareLaunch(e.Args);
            if (_restartActivationRejected)
            {
                if (WaitingForFirstShow && _residentDisabledAtSignIn)
                    await SignInStartup.SyncAsync(false);
                Shutdown();
                return;
            }

            PreloadRequiredDlls();
            var startupSettings = _launchSettings;
            _launchSettings = null;
            bool storeRestartActivation = e.Args.Length > 0 && e.Args[0] == StoreRestartSession.Argument;

            // 言語・テーマを適用

            // 設定から言語を読み込んで初期化
            LoadLanguageOnStartup(startupSettings);

            // テーマを先に適用（起動時の高速化のため、同期的に実行）
            // リソースディクショナリーは必要になったときに読み込む（遅延初期化）
            LoadAndApplyThemeOnStartup(startupSettings);
            // リソース更新は既にLoadAndApplyThemeOnStartup内で実行されているため、ここでは実行しない

            // ウィンドウを表示
            if (_favoritesRead is { } favoritesRead)
            {
                _startupFavorites = await favoritesRead;
                _favoritesRead = null;
            }
            await _host.StartAsync();
            InitializeResident();
            if (WaitingForFirstShow)
            {
                if (MainWindow is not MainWindow window ||
                    Resident?.TryPrewarm(path => ShowPrewarmed(window,
                        (WindowSettingsService)Services.GetService(typeof(WindowSettingsService))!, path)) != true)
                {
                    Shutdown();
                    return;
                }
                AttachStoreRestart();
                return;
            }
            if (_storeRestart != null)
                await Dispatcher.InvokeAsync(AttachStoreRestart, DispatcherPriority.ContextIdle);

            StartVisibleWork(storeRestartActivation);
        }

        private void StartVisibleWork(bool storeRestartActivation)
        {
            // 言語リソース（.resw）をバックグラウンドで読み込み（起動直後のブロックを避ける）
            _ = Dispatcher.InvokeAsync(() => LocalizationHelper.EnsureLanguageLoaded(), DispatcherPriority.Background);

            // DB初期化はブロックせずバックグラウンドで実行（ウィンドウ表示を最優先）
            _ = Task.Run(() => DbInitializer.EnsureDatabaseAsync());

            // UIがメッセージループに入って落ち着いてから実行
            _ = Dispatcher.InvokeAsync(async () =>
            {
                // Do not immediately start the same update again after a Store restart.
                if (storeRestartActivation) return;
                var owner = Current.MainWindow;
                var status = await StoreAutoUpdater.CheckForUpdatesAsync();
                if (status == StoreAutoUpdater.UpdateCheckStatus.UpdateAvailable)
                {
                    await StoreAutoUpdater.ShowUpdateAvailableDialogAsync(owner);
                }
                // エラーの場合は何も表示せず続行
            }, DispatcherPriority.ApplicationIdle);

        }

        private void InitializeExceptionLogging()
        {
#if DEBUG
            TabAutomationDiagnostics.Start();
#endif
            // UIスレッド例外
            DispatcherUnhandledException += (_, exArgs) =>
            {
                TryLogUnhandledException("DispatcherUnhandledException", exArgs.Exception);
                // ここでは握りつぶさず、そのまま既定動作（クラッシュ）に任せる
            };

            // 非UIスレッドの未処理例外
            AppDomain.CurrentDomain.UnhandledException += (_, exArgs) =>
            {
                if (exArgs.ExceptionObject is Exception ex)
                {
                    TryLogUnhandledException("AppDomain.UnhandledException", ex);
                }
            };

            // 未監視Task例外（既定では致命的にならないことが多いが、ログは残す）
            TaskScheduler.UnobservedTaskException += (_, exArgs) =>
            {
                TryLogUnhandledException("TaskScheduler.UnobservedTaskException", exArgs.Exception);
                exArgs.SetObserved();
            };
        }

        private static void TryLogUnhandledException(string source, Exception ex)
        {
            try
            {
                var loggerFactory = Services.GetService(typeof(ILoggerFactory)) as ILoggerFactory;
                if (loggerFactory != null)
                {
                    var logger = loggerFactory.CreateLogger("FastExplorer.UnhandledException");
                    logger.LogCritical(ex, "Unhandled exception ({Source})", source);
                }
            }
            catch
            {
                // ログ処理中の例外でアプリを落とさない
            }
        }

        /// <summary>
        /// 必要なDLLを事前に読み込んで、初回使用時の遅延を防ぎます
        /// </summary>
        private void PreloadRequiredDlls()
        {
            try
            {
                // バックグラウンドスレッドで実行して、起動をブロックしない
                _ = Task.Run(() =>
                {
                    try
                    {
                        // System.Drawing関連のDLLを読み込む
                        // 実際に使用される型を初期化することで、DLLが読み込まれる
                        _ = typeof(System.Drawing.Bitmap).Assembly;
                        _ = typeof(System.Drawing.Icon).Assembly;
                        
                        // System.Windows.Media.Imaging関連のDLLを読み込む
                        _ = typeof(System.Windows.Media.Imaging.BitmapImage).Assembly;
                        
                        // System.Reflection.Metadata.dllを読み込む
                        _ = typeof(System.Reflection.Metadata.MetadataReader).Assembly;
                        
                        // System.Runtime.Intrinsics.dllを読み込む
                        _ = typeof(System.Runtime.Intrinsics.Vector128<>).Assembly;
                    }
                    catch
                    {
                        // DLLの読み込みに失敗しても、アプリケーションの起動は続行
                    }
                });
            }
            catch
            {
                // エラーが発生しても、アプリケーションの起動は続行
            }
        }

        /// <summary>
        /// 起動時に設定ファイルを1回だけ読み込みます（言語・テーマで共有）
        /// </summary>
        /// <returns>読み込んだ設定。失敗時はnull</returns>
        private static Services.WindowSettings? LoadStartupSettings(string? settingsFilePath = null)
        {
            try
            {
                var localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
                settingsFilePath ??= Path.Combine(localAppData, "FastExplorer", "window_settings.json");
                var json = File.ReadAllText(settingsFilePath);
                return System.Text.Json.JsonSerializer.Deserialize<Services.WindowSettings>(json, WindowSettingsService.ReadOptions);
            }
            catch
            {
                return null;
            }
        }

        /// <summary>
        /// 起動時に設定から言語を読み込んで初期化します
        /// </summary>
        /// <param name="startupSettings">起動時に読み込んだ設定（nullの場合はシステム言語から初期化）</param>
        private void LoadLanguageOnStartup(Services.WindowSettings? startupSettings)
        {
            try
            {
                string languageCode = "ja"; // デフォルトは日本語

                if (!string.IsNullOrEmpty(startupSettings?.LanguageCode))
                {
                    languageCode = startupSettings.LanguageCode;
                }
                else
                {
                    // 設定に言語がない場合はシステム言語から初期化
                    var culture = System.Globalization.CultureInfo.CurrentUICulture;
                    var systemLanguageCode = culture.TwoLetterISOLanguageName.ToLowerInvariant();
                    if (systemLanguageCode == "ja" || systemLanguageCode == "en" || systemLanguageCode == "es" || systemLanguageCode == "de" || systemLanguageCode == "fr" || systemLanguageCode == "ko" || systemLanguageCode == "hi")
                    {
                        languageCode = systemLanguageCode;
                    }
                    else if (systemLanguageCode == "zh")
                    {
                        languageCode = "zh-Hans"; // 中国語（簡体字）
                    }
                    else
                    {
                        languageCode = "en"; // デフォルトは英語
                    }
                }

                // 起動時は言語コードのみ設定し、.resw の読み込みはウィンドウ表示後に遅延（EnsureLanguageLoaded）
                LocalizationHelper.SetLanguageCodeForStartup(languageCode);
            }
            catch
            {
                // エラーが発生した場合はシステム言語から初期化
                LocalizationHelper.InitializeFromSystemLanguage();
            }
        }

        /// <summary>
        /// 起動時に指定されたパスを取得します
        /// </summary>
        /// <returns>起動時に指定されたパス、指定されていない場合はnull</returns>
        public static string? GetStartupPath()
        {
            return _startupPath;
        }

        /// <summary>
        /// 単一タブモードで起動するかどうかを取得します
        /// </summary>
        /// <returns>単一タブモードの場合はtrue、それ以外の場合はfalse</returns>
        public static bool IsSingleTabMode()
        {
            return _isSingleTabMode;
        }

        /// <summary>
        /// ウィンドウの位置を取得します
        /// </summary>
        /// <returns>ウィンドウの位置（指定されていない場合はnull）</returns>
        public static System.Windows.Point? GetWindowPosition()
        {
            return _windowPosition;
        }

        /// <summary>
        /// 起動時に保存されたテーマを読み込んで適用します
        /// </summary>
        /// <param name="startupSettings">起動時に読み込んだ設定（nullの場合はデフォルトテーマ）</param>
        private void LoadAndApplyThemeOnStartup(Services.WindowSettings? startupSettings)
        {
            try
            {
                ApplicationTheme themeToApply = ApplicationTheme.Unknown;
                var settings = startupSettings;

                var themeStr = settings?.Theme;
                if (themeStr != null && themeStr.Length > 0)
                {
                    if (themeStr == "Dark")
                        themeToApply = ApplicationTheme.Dark;
                    else if (themeStr == "Light")
                        themeToApply = ApplicationTheme.Light;
                }

                // 明示テーマは Apply が辞書を読み込む。システム設定では既定の Light を使い、
                // Dark の場合だけ切り替える。
                if (themeToApply == ApplicationTheme.Unknown &&
                    ApplicationThemeManager.GetSystemTheme() == SystemTheme.Dark)
                {
                    var dictionary = Current.Resources.MergedDictionaries.OfType<ThemesDictionary>().FirstOrDefault();
                    if (dictionary != null) dictionary.Theme = ApplicationTheme.Dark;
                }

                // テーマを適用
                ApplicationThemeManager.Apply(themeToApply);

                // 保存されたテーマカラーを先に適用（リソース更新の前に）
                // ライトモードの場合のみテーマカラーを適用
                if (themeToApply == ApplicationTheme.Light)
                {
                    var themeColorCode = settings?.ThemeColorCode;
                    if (themeColorCode != null && themeColorCode.Length > 0)
                    {
                        ApplyThemeColorOnStartup(settings!);
                    }
                }
                else if (themeToApply == ApplicationTheme.Dark)
                {
                    // ダークモードの場合は、デフォルトのダークテーマカラーにリセット
                    ResetToDefaultDarkThemeColors();
                }
                else
                {
                    // システムテーマ（Unknown）の場合は、システムのテーマに応じて処理
                    var systemTheme = ApplicationThemeManager.GetSystemTheme();
                    if (systemTheme == SystemTheme.Light)
                    {
                        var themeColorCode = settings?.ThemeColorCode;
                        if (themeColorCode != null && themeColorCode.Length > 0)
                        {
                            ApplyThemeColorOnStartup(settings!);
                        }
                    }
                    else
                    {
                        // システムがダークモードの場合は、デフォルトのダークテーマカラーにリセット
                        ResetToDefaultDarkThemeColors();
                    }
                }

                // 日付形式の設定を読み込んでDateFormatHelperを初期化
                var dateFormat = settings?.DateFormat ?? FastExplorer.Services.DateFormatType.App;
                Helpers.DateFormatHelper.CurrentDateFormat = dateFormat;

                // リソースを即座に更新（起動時は既読の startuSettings を渡して GetService/ファイル読みを避ける）
                UpdateThemeResourcesInternal(startupSettings);
            }
            catch
            {
                // エラーハンドリング：デフォルトのテーマ（システムテーマ）を使用
                ApplicationThemeManager.Apply(ApplicationTheme.Unknown);
                // エラー時もリソースを更新（設定は渡さない）
                UpdateThemeResourcesInternal(null);
                
                // エラー時もDateFormatHelperをデフォルト値で初期化
                Helpers.DateFormatHelper.CurrentDateFormat = FastExplorer.Services.DateFormatType.App;
            }

            // WindowSettingsService のコンストラクタで設定ファイルを再読みしないよう、起動時読み込み分を渡す
            if (startupSettings != null)
            {
                _startupSettingsForService = startupSettings;
            }
        }

        /// <summary>
        /// WindowSettingsService が初回構築時に使う起動時読み込み済み設定。取得後はクリアされる。
        /// </summary>
        private static Services.WindowSettings? _startupSettingsForService;

        /// <summary>
        /// 起動時に読み込んだ設定を WindowSettingsService に渡し、二重読み込みを防ぐ。1回だけ有効。
        /// </summary>
        public static Services.WindowSettings? TakeStartupSettingsForService()
        {
            var s = _startupSettingsForService;
            _startupSettingsForService = null;
            return s;
        }

        /// <summary>
        /// 起動時に保存されたテーマカラーを適用します
        /// </summary>
        /// <param name="settings">ウィンドウ設定</param>
        private void ApplyThemeColorOnStartup(Services.WindowSettings settings)
        {
            // 色計算を1回だけ実行（高速なカスタム変換を使用）
            var mainColor = FastColorConverter.ParseHexColor(settings.ThemeColorCode ?? "#F5F5F5");
            var secondaryColor = FastColorConverter.ParseHexColor(settings.ThemeSecondaryColorCode ?? "#FCFCFC");
            var mainBrush = new System.Windows.Media.SolidColorBrush(mainColor);
            var secondaryBrush = new System.Windows.Media.SolidColorBrush(secondaryColor);
            
            // リソースを更新（計算済みの色を渡して重複計算を回避）
            ApplyThemeColorFromSettings(settings, (mainColor, secondaryColor));
            
            // カラーを選択したときと同じ挙動でテーマを復元
            // すべてのウィンドウの背景色を直接更新（ウィンドウが作成された後に実行）
            Current.Dispatcher.BeginInvoke(new System.Action(() =>
            {
                // すべてのウィンドウの背景色を更新
                foreach (Window window in Current.Windows)
                {
                    if (window != null)
                    {
                        // ウィンドウの背景色を直接設定
                        window.Background = mainBrush;

                        // FluentWindowの場合は、Backgroundプロパティも更新
                        if (window is Wpf.Ui.Controls.FluentWindow fluentWindow)
                        {
                            fluentWindow.Background = mainBrush;
                        }

                        // ウィンドウ内のNavigationViewの背景色も更新
                        var navigationView = FindVisualChild<Wpf.Ui.Controls.NavigationView>(window);
                        if (navigationView != null)
                        {
                            navigationView.Background = secondaryBrush;
                        }

                    }
                }
            }), System.Windows.Threading.DispatcherPriority.Background);
        }

        /// <summary>
        /// 設定からテーマカラーを適用します（公開メソッド）
        /// </summary>
        /// <param name="settings">ウィンドウ設定</param>
        /// <param name="precomputedColors">事前計算済みの色（nullの場合は計算する）</param>
        public static void ApplyThemeColorFromSettings(Services.WindowSettings settings, (Color mainColor, Color secondaryColor)? precomputedColors = null)
        {
            try
            {
                // 現在のテーマがライトモードでない場合は、テーマカラーを適用しない
                var currentTheme = ApplicationThemeManager.GetAppTheme();
                if (currentTheme == ApplicationTheme.Dark)
                {
                    // ダークモードの場合は、デフォルトのダークテーマカラーにリセット
                    ResetToDefaultDarkThemeColors();
                    return;
                }
                else if (currentTheme == ApplicationTheme.Unknown)
                {
                    // システムテーマ（Unknown）の場合は、システムのテーマを確認
                    var systemTheme = ApplicationThemeManager.GetSystemTheme();
                    if (systemTheme != SystemTheme.Light)
                    {
                        // システムがダークモードの場合は、デフォルトのダークテーマカラーにリセット
                        ResetToDefaultDarkThemeColors();
                        return;
                    }
                }

                if (Application.Current.Resources is ResourceDictionary mainDictionary)
                {
                    Color mainColor;
                    Color secondaryColor;
                    
                    // 事前計算済みの色を使用するか、計算する
                    if (precomputedColors.HasValue)
                    {
                        mainColor = precomputedColors.Value.mainColor;
                        secondaryColor = precomputedColors.Value.secondaryColor;
                    }
                    else
                    {
                        // 高速なカスタム変換を使用
                        mainColor = FastColorConverter.ParseHexColor(settings.ThemeColorCode ?? "#F5F5F5");
                        secondaryColor = FastColorConverter.ParseHexColor(settings.ThemeSecondaryColorCode ?? "#FCFCFC");
                    }
                    
                    var mainBrush = new SolidColorBrush(mainColor);
                    var secondaryBrush = new SolidColorBrush(secondaryColor);

                    // リソースを更新（高速化：Contains/Removeを削除して直接インデクサーで上書き）
                    mainDictionary["ApplicationBackgroundBrush"] = mainBrush;
                    mainDictionary["TabAndNavigationBackgroundBrush"] = secondaryBrush;
                    UpdateFileDetailsPalette(mainDictionary, secondaryColor, isDark: false);

                    // アクセントカラー（タブとステータスバー用）を更新
                    mainDictionary["AccentFillColorDefaultBrush"] = mainBrush;

                    // アクセントカラー（セカンダリ、ホバー時など）を更新（計算を最適化）
                    var r1 = mainColor.R;
                    var g1 = mainColor.G;
                    var b1 = mainColor.B;
                    var accentSecondaryColor = Color.FromRgb(
                        (byte)(r1 > 20 ? r1 - 20 : 0),
                        (byte)(g1 > 20 ? g1 - 20 : 0),
                        (byte)(b1 > 20 ? b1 - 20 : 0));
                    var accentSecondaryBrush = new SolidColorBrush(accentSecondaryColor);
                    mainDictionary["AccentFillColorSecondaryBrush"] = accentSecondaryBrush;

                    // コントロールの背景色（タブの非選択時など）を更新
                    mainDictionary["ControlFillColorDefaultBrush"] = secondaryBrush;
                    UpdateProgressBarPalette(mainDictionary, mainColor, secondaryColor);

                    // コントロールの背景色（セカンダリ、ホバー時など）を更新（計算を最適化）
                    var r2 = secondaryColor.R;
                    var g2 = secondaryColor.G;
                    var b2 = secondaryColor.B;
                    var controlSecondaryColor = Color.FromRgb(
                        (byte)(r2 < 245 ? r2 + 10 : 255),
                        (byte)(g2 < 245 ? g2 + 10 : 255),
                        (byte)(b2 < 245 ? b2 + 10 : 255));
                    var controlSecondaryBrush = new SolidColorBrush(controlSecondaryColor);
                    mainDictionary["ControlFillColorSecondaryBrush"] = controlSecondaryBrush;

                    // ステータスバーの背景色を更新（ペインの一部として表示、ControlFillColorDefaultBrushと同じ色）
                    mainDictionary["StatusBarBackgroundBrush"] = secondaryBrush;

                    // ステータスバーの文字色を背景色に応じて設定（輝度計算を最適化）
                    var luminance = (0.299 * mainColor.R + 0.587 * mainColor.G + 0.114 * mainColor.B) * 0.00392156862745098; // 1/255を事前計算
                    var statusBarTextColor = luminance > 0.5 ? Colors.Black : Colors.White;
                    var statusBarTextBrush = new SolidColorBrush(statusBarTextColor);
                    mainDictionary["StatusBarTextBrush"] = statusBarTextBrush;

                    // 分割ペイン用の背景色を更新（選択されたテーマカラーのThirdColorCodeを使用）
                    Color unfocusedPaneColor;
                    if (!string.IsNullOrEmpty(settings.ThemeThirdColorCode))
                    {
                        // ThirdColorCodeが設定されている場合はそれを使用
                        unfocusedPaneColor = FastColorConverter.ParseHexColor(settings.ThemeThirdColorCode);
                    }
                    else
                    {
                        // フォールバック：ThemeColorの計算メソッドを使用して薄い色を生成
                        unfocusedPaneColor = Models.ThemeColor.CalculateLightColor(mainColor);
                    }
                    var unfocusedPaneBrush = new SolidColorBrush(unfocusedPaneColor);
                    mainDictionary["UnfocusedPaneBackgroundBrush"] = unfocusedPaneBrush;

                    // 起動時はウィンドウがまだ作成されていない可能性があるため、
                    // ウィンドウの背景色更新はMainWindowのコンストラクタとLoadedイベントで行う
                    // ここではリソースのみ更新（ちらつきを防ぐため、ウィンドウ更新処理は削除）
                }
            }
            catch
            {
                // エラーハンドリング：デフォルトのテーマカラーを使用
            }
        }

        private const string ProgressBarForegroundKey = "ProgressBarForeground";
        private const string ProgressBarBackgroundKey = "ProgressBarBackground";

        private static void UpdateProgressBarPalette(ResourceDictionary resources, Color themeColor, Color surfaceColor)
        {
            if (SystemParameters.HighContrast || themeColor.R == themeColor.G && themeColor.G == themeColor.B)
            {
                ResetProgressBarPalette(resources);
                return;
            }

            var brush = new SolidColorBrush(Models.ThemeColor.EnsureIndicatorContrast(themeColor, surfaceColor));
            brush.Freeze();
            resources[ProgressBarForegroundKey] = brush;
            var track = new SolidColorBrush(themeColor);
            track.Freeze();
            resources[ProgressBarBackgroundKey] = track;
        }

        private static void ResetProgressBarPalette(ResourceDictionary resources)
        {
            resources.Remove(ProgressBarForegroundKey);
            resources.Remove(ProgressBarBackgroundKey);
        }

        /// <summary>
        /// デフォルトのダークテーマカラーにリセットします
        /// </summary>
        public static void ResetToDefaultDarkThemeColors()
        {
            try
            {
                if (Application.Current.Resources is ResourceDictionary mainDictionary)
                {
                    // WPF-UIのデフォルトのダークテーマカラーを使用
                    // 一般的なダークテーマの背景色
                    var darkMainColor = Color.FromRgb(0x1E, 0x1E, 0x1E); // #1E1E1E
                    var darkSecondaryColor = Color.FromRgb(0x25, 0x25, 0x26); // #252526
                    var darkMainBrush = new SolidColorBrush(darkMainColor);
                    var darkSecondaryBrush = new SolidColorBrush(darkSecondaryColor);

                    // リソースを更新
                    mainDictionary["ApplicationBackgroundBrush"] = darkMainBrush;
                    ResetProgressBarPalette(mainDictionary);
                    mainDictionary["TabAndNavigationBackgroundBrush"] = darkSecondaryBrush;
                    UpdateFileDetailsPalette(mainDictionary, darkSecondaryColor, isDark: true);

                    // アクセントカラー（タブとステータスバー用）を更新
                    mainDictionary["AccentFillColorDefaultBrush"] = darkMainBrush;

                    // アクセントカラー（セカンダリ、ホバー時など）を更新
                    var accentSecondaryColor = Color.FromRgb(
                        (byte)(darkMainColor.R > 20 ? darkMainColor.R - 20 : 0),
                        (byte)(darkMainColor.G > 20 ? darkMainColor.G - 20 : 0),
                        (byte)(darkMainColor.B > 20 ? darkMainColor.B - 20 : 0));
                    var accentSecondaryBrush = new SolidColorBrush(accentSecondaryColor);
                    mainDictionary["AccentFillColorSecondaryBrush"] = accentSecondaryBrush;

                    // コントロールの背景色（タブの非選択時など）を更新
                    mainDictionary["ControlFillColorDefaultBrush"] = darkSecondaryBrush;

                    // コントロールの背景色（セカンダリ、ホバー時など）を更新
                    var controlSecondaryColor = Color.FromRgb(
                        (byte)(darkSecondaryColor.R < 245 ? darkSecondaryColor.R + 10 : 255),
                        (byte)(darkSecondaryColor.G < 245 ? darkSecondaryColor.G + 10 : 255),
                        (byte)(darkSecondaryColor.B < 245 ? darkSecondaryColor.B + 10 : 255));
                    var controlSecondaryBrush = new SolidColorBrush(controlSecondaryColor);
                    mainDictionary["ControlFillColorSecondaryBrush"] = controlSecondaryBrush;

                    // コントロールの境界線色（ヘッダー等）を更新
                    var controlStrokeColor = Color.FromRgb(0x3F, 0x3F, 0x46); // #3F3F46
                    var controlStrokeBrush = new SolidColorBrush(controlStrokeColor);
                    mainDictionary["ControlStrokeColorDefaultBrush"] = controlStrokeBrush;

                    // ステータスバーの背景色を更新
                    mainDictionary["StatusBarBackgroundBrush"] = darkSecondaryBrush;

                    // ステータスバーの文字色（ダークモードでは白）
                    var statusBarTextBrush = new SolidColorBrush(Colors.White);
                    mainDictionary["StatusBarTextBrush"] = statusBarTextBrush;

                    // 分割ペイン用の背景色を更新
                    var unfocusedPaneColor = Color.FromRgb(0x2D, 0x2D, 0x30); // #2D2D30
                    var unfocusedPaneBrush = new SolidColorBrush(unfocusedPaneColor);
                    mainDictionary["UnfocusedPaneBackgroundBrush"] = unfocusedPaneBrush;

                    // テキスト色を白に設定（ダークモード）
                    var textPrimaryBrush = new SolidColorBrush(Colors.White);
                    var textSecondaryBrush = new SolidColorBrush(Color.FromRgb(0xCC, 0xCC, 0xCC)); // #CCCCCC
                    mainDictionary["TextFillColorPrimaryBrush"] = textPrimaryBrush;
                    mainDictionary["TextFillColorSecondaryBrush"] = textSecondaryBrush;
                }
            }
            catch
            {
                // エラーハンドリング：デフォルトのダークテーマカラーの適用に失敗した場合は無視
            }
        }

        private static void UpdateFileDetailsPalette(ResourceDictionary resources, Color navigation, bool isDark)
        {
            // ナビゲーションの色相を引き継ぎ、一覧を一段明るくする。ダークでは差を小さくして黒基調を保つ。
            resources["FileDetailsBackgroundBrush"] = Tint(isDark ? 0.04 : 0.5);
            resources["FileDetailsHeaderBackgroundBrush"] = Tint(isDark ? 0.02 : 0.25);
            // 背景の色味を通しながら、一覧のホバー色より一段濃くして選択を見分けられるようにする。
            var selection = new SolidColorBrush(isDark ? Color.FromArgb(0x19, 255, 255, 255) : Color.FromArgb(0x10, 0, 0, 0));
            selection.Freeze();
            resources["FileDetailsSelectionBackgroundBrush"] = selection;

            SolidColorBrush Tint(double amount)
            {
                byte Blend(byte channel) => (byte)Math.Round(channel + (255 - channel) * amount);
                var brush = new SolidColorBrush(Color.FromRgb(Blend(navigation.R), Blend(navigation.G), Blend(navigation.B)));
                brush.Freeze();
                return brush;
            }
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

        /// <summary>
        /// テーマに応じてリソースディクショナリーを更新します（静的メソッド）
        /// </summary>
        /// <param name="startupSettings">起動時に既読の設定（指定時は GetService/GetSettings をスキップしてライトモードを高速化）</param>
        public static void UpdateThemeResourcesInternal(Services.WindowSettings? startupSettings = null)
        {
            if (Current is App app && Current.Resources is ResourceDictionary mainDictionary)
            {
                var mergedDictionaries = mainDictionary.MergedDictionaries;
                var isDark = ApplicationThemeManager.GetAppTheme() == ApplicationTheme.Dark;

                // 既存のダークテーマリソースを検索（Source で検索。ライトモード時は _darkThemeResources を未作成のままにしておく）
                ResourceDictionary? existingDarkTheme = null;
                var darkThemeResources = app._darkThemeResources;
                for (int i = 0; i < mergedDictionaries.Count; i++)
                {
                    var dict = mergedDictionaries[i];
                    if (dict == darkThemeResources)
                    {
                        existingDarkTheme = dict;
                        break;
                    }
                    var source = dict.Source?.OriginalString;
                    if (source != null && source.Contains("DarkThemeResources.xaml"))
                    {
                        existingDarkTheme = dict;
                        break;
                    }
                }

                // リソースディクショナリーを更新（必要な場合のみ）
                bool resourceChanged = false;

                // テキスト色のリソースを削除（どちらのモードでも、後で適切に設定される）
                if (mainDictionary.Contains("TextFillColorPrimaryBrush"))
                    {
                        mainDictionary.Remove("TextFillColorPrimaryBrush");
                        resourceChanged = true;
                    }
                    if (mainDictionary.Contains("TextFillColorSecondaryBrush"))
                    {
                        mainDictionary.Remove("TextFillColorSecondaryBrush");
                        resourceChanged = true;
                    }
                    
                    // ダークテーマリソースの追加/削除（ライトモード時は DarkThemeResources.xaml を読み込まない＝起動高速化）
                    if (isDark)
                    {
                        if (app._darkThemeResources == null)
                        {
                            app._darkThemeResources = new ResourceDictionary
                            {
                                Source = new Uri("pack://application:,,,/Resources/DarkThemeResources.xaml", UriKind.Absolute)
                            };
                        }
                        // 既存のダークテーマリソースを削除してから追加することで、確実に優先されるようにする
                        if (existingDarkTheme != null && existingDarkTheme != app._darkThemeResources)
                        {
                            // 既存のリソースを削除（参照が異なる場合のみ）
                            mergedDictionaries.Remove(existingDarkTheme);
                        }
                        // ダークテーマのリソースを最後に追加（後から追加されたリソースが優先される）
                        if (existingDarkTheme != app._darkThemeResources)
                        {
                            mergedDictionaries.Add(app._darkThemeResources);
                            resourceChanged = true;
                        }
                    }
                    else
                    {
                        // ライトモードの場合：ダークテーマリソースを削除
                        if (existingDarkTheme != null)
                        {
                            mergedDictionaries.Remove(existingDarkTheme);
                            resourceChanged = true;
                        }
                    }

                    // IconBrushリソースを直接更新してDynamicResourceの再評価を強制
                    // 高速化：Contains/Removeを削除して直接インデクサーで上書き
                    try
                    {
                        var newColor = isDark ? Color.FromRgb(255, 255, 255) : Color.FromRgb(0, 0, 0);
                        // 新しいIconBrushリソースを作成して追加（直接インデクサーで上書き）
                        var newBrush = new SolidColorBrush(newColor);
                        mainDictionary["IconBrush"] = newBrush;
                        resourceChanged = true;
                    }
                    catch
                    {
                        // エラーが発生した場合は無視
                    }

                    // ダークモード時の強調色がライトになるのを防ぐ
                    if (isDark)
                    {
                        try
                        {
                            var darkMainColor = Color.FromRgb(0x1E, 0x1E, 0x1E); // #1E1E1E
                            var darkSecondaryColor = Color.FromRgb(0x25, 0x25, 0x26); // #252526
                            var darkMainBrush = new SolidColorBrush(darkMainColor);
                            var darkSecondaryBrush = new SolidColorBrush(darkSecondaryColor);

                            mainDictionary["ControlFillColorDefaultBrush"] = darkSecondaryBrush;
                            ResetProgressBarPalette(mainDictionary);
                            UpdateFileDetailsPalette(mainDictionary, darkSecondaryColor, isDark: true);

                            var controlSecondaryColor = Color.FromRgb(
                                (byte)(darkSecondaryColor.R < 245 ? darkSecondaryColor.R + 10 : 255),
                                (byte)(darkSecondaryColor.G < 245 ? darkSecondaryColor.G + 10 : 255),
                                (byte)(darkSecondaryColor.B < 245 ? darkSecondaryColor.B + 10 : 255));
                            mainDictionary["ControlFillColorSecondaryBrush"] = new SolidColorBrush(controlSecondaryColor);

                            mainDictionary["AccentFillColorDefaultBrush"] = darkMainBrush;
                            var accentSecondaryColor = Color.FromRgb(
                                (byte)(darkMainColor.R > 20 ? darkMainColor.R - 20 : 0),
                                (byte)(darkMainColor.G > 20 ? darkMainColor.G - 20 : 0),
                                (byte)(darkMainColor.B > 20 ? darkMainColor.B - 20 : 0));
                            mainDictionary["AccentFillColorSecondaryBrush"] = new SolidColorBrush(accentSecondaryColor);

                            mainDictionary["ControlStrokeColorDefaultBrush"] = new SolidColorBrush(Color.FromRgb(0x3F, 0x3F, 0x46));
                            resourceChanged = true;
                        }
                        catch
                        {
                            // エラーが発生した場合は無視
                        }
                    }

                    // テキスト色を更新
                    // ダークモード時は、DarkThemeResources.xamlのリソースを使用（既にMergedDictionariesに追加済み）
                    // ライトモード時は、mainDictionaryに直接設定する
                    try
                    {
                        if (!isDark)
                        {
                            // ライトモード時はテキスト色を黒に設定（mainDictionaryに直接設定）
                            var textPrimaryBrush = new SolidColorBrush(Colors.Black);
                            var textSecondaryBrush = new SolidColorBrush(Color.FromRgb(0x66, 0x66, 0x66)); // #666666
                            mainDictionary["TextFillColorPrimaryBrush"] = textPrimaryBrush;
                            mainDictionary["TextFillColorSecondaryBrush"] = textSecondaryBrush;
                            resourceChanged = true;

                            // 既定のライト色／テーマカラー（起動時は startupSettings で GetService をスキップ）
                            var settings = startupSettings ?? (Services.GetService(typeof(WindowSettingsService)) as WindowSettingsService)?.GetSettings();
                            var themeColorCode = settings?.ThemeColorCode;
                            if (string.IsNullOrEmpty(themeColorCode))
                            {
                                var lightMainBrush = new SolidColorBrush(Color.FromRgb(0xF5, 0xF5, 0xF5)); // #F5F5F5
                                var lightSecondaryBrush = new SolidColorBrush(Color.FromRgb(0xFC, 0xFC, 0xFC)); // #FCFCFC
                                var lightControlSecondaryBrush = new SolidColorBrush(Color.FromRgb(0xF0, 0xF0, 0xF0)); // #F0F0F0
                                var lightAccentSecondaryBrush = new SolidColorBrush(Color.FromRgb(0xE5, 0xE5, 0xE5)); // #E5E5E5

                                mainDictionary["ApplicationBackgroundBrush"] = lightMainBrush;
                                mainDictionary["TabAndNavigationBackgroundBrush"] = lightSecondaryBrush;
                                UpdateFileDetailsPalette(mainDictionary, lightSecondaryBrush.Color, isDark: false);
                                mainDictionary["ControlFillColorDefaultBrush"] = lightSecondaryBrush;
                                ResetProgressBarPalette(mainDictionary);
                                mainDictionary["ControlFillColorSecondaryBrush"] = lightControlSecondaryBrush;
                                mainDictionary["AccentFillColorDefaultBrush"] = lightMainBrush;
                                mainDictionary["AccentFillColorSecondaryBrush"] = lightAccentSecondaryBrush;

                                mainDictionary["StatusBarBackgroundBrush"] = lightSecondaryBrush;
                                mainDictionary["StatusBarTextBrush"] = new SolidColorBrush(Colors.Black);
                            }
                            else
                            {
                                var secondaryColor = FastColorConverter.ParseHexColor(settings!.ThemeSecondaryColorCode ?? "#FCFCFC");
                                var mainColor = FastColorConverter.ParseHexColor(settings.ThemeColorCode ?? "#F5F5F5");
                                UpdateProgressBarPalette(mainDictionary, mainColor, secondaryColor);
                                mainDictionary["StatusBarBackgroundBrush"] = new SolidColorBrush(secondaryColor);
                                var luminance = (0.299 * mainColor.R + 0.587 * mainColor.G + 0.114 * mainColor.B) * 0.00392156862745098;
                                mainDictionary["StatusBarTextBrush"] = new SolidColorBrush(luminance > 0.5 ? Colors.Black : Colors.White);
                            }

                            mainDictionary["ControlStrokeColorDefaultBrush"] = new SolidColorBrush(Color.FromRgb(0xE0, 0xE0, 0xE0)); // #E0E0E0
                            resourceChanged = true;
                        }
                        // ダークモード時は、既にMergedDictionariesに追加したDarkThemeResources.xamlのリソースを使用
                        // mainDictionaryには設定しない（リソースの削除は既に上で実行済み）
                    }
                    catch
                    {
                        // エラーが発生した場合は無視
                    }

                    // 分割ペイン用の背景色を更新（テーマ切り替え時、現在のテーマカラーに基づいて計算）
                    try
                    {
                        if (isDark)
                        {
                            // ダークモードの場合は、ダークモード用の色を優先
                            var unfocusedPaneColor = Color.FromRgb(0x2D, 0x2D, 0x30); // #2D2D30
                            var unfocusedPaneBrush = new SolidColorBrush(unfocusedPaneColor);
                            mainDictionary["UnfocusedPaneBackgroundBrush"] = unfocusedPaneBrush;
                            resourceChanged = true;
                        }
                        else
                        {
                            // ライトモード：UnfocusedPane（startupSettings があれば使って GetService をスキップ）
                            try
                            {
                                var currentSettings = startupSettings ?? (Services.GetService(typeof(WindowSettingsService)) as WindowSettingsService)?.GetSettings();
                                if (currentSettings != null && !string.IsNullOrEmpty(currentSettings.ThemeThirdColorCode))
                                {
                                    var unfocusedPaneColor = FastColorConverter.ParseHexColor(currentSettings.ThemeThirdColorCode);
                                    mainDictionary["UnfocusedPaneBackgroundBrush"] = new SolidColorBrush(unfocusedPaneColor);
                                    resourceChanged = true;
                                }
                                else
                                {
                                    var currentMainBrush = mainDictionary["ApplicationBackgroundBrush"] as SolidColorBrush;
                                    if (currentMainBrush != null)
                                    {
                                        var unfocusedPaneColor = Models.ThemeColor.CalculateLightColor(currentMainBrush.Color);
                                        mainDictionary["UnfocusedPaneBackgroundBrush"] = new SolidColorBrush(unfocusedPaneColor);
                                        resourceChanged = true;
                                    }
                                }
                            }
                            catch
                            {
                                // エラーが発生した場合は無視
                            }
                        }
                    }
                    catch
                    {
                        // エラーが発生した場合は無視
                    }

                    // リソースが変更された場合のみ、ウィンドウを更新
                    if (resourceChanged)
                    {
                        // リソースディクショナリーを更新した後、すべてのウィンドウのリソースを更新
                        // DynamicResourceの再評価を強制するため、ウィンドウを更新
                        var isStartup = Current.Windows.Count == 0; // ウィンドウが存在しない場合は起動時
                        
                        if (isStartup)
                        {
                            // 起動時は、ウィンドウが表示された後にリソースを再評価する
                            // MainWindowのLoadedイベントで処理されるため、ここでは何もしない
                        }
                        else
                        {
                            // 起動時以外は、即座にリソースを更新
                            // Render優先度で実行して、確実にリソースが更新されるようにする
                            Current.Dispatcher.BeginInvoke(new System.Action(() =>
                            {
                                // すべてのウィンドウのリソースを更新
                                var windows = Current.Windows;
                                var windowCount = windows.Count;
                                for (int i = 0; i < windowCount; i++)
                                {
                                    var window = windows[i];
                                    if (window != null)
                                    {
                                        // ウィンドウのForegroundプロパティを無効化してDynamicResourceを再評価
                                        window.InvalidateProperty(Window.ForegroundProperty);
                                        
                                        // 再帰的にすべてのリソースを無効化（InvalidateVisualは内部で呼ばれる）
                                        InvalidateResourcesRecursive(window);
                                        
                                        // レイアウトを更新（一度だけ）
                                        window.UpdateLayout();
                                    }
                                }
                            }), System.Windows.Threading.DispatcherPriority.Render);
                        }
                    }
                }

            // すべてのThemedSvgIconインスタンスにブラシを再適用（遅延実行でちらつきを防ぐ）
            // 起動時の高速化のため、常にBackground優先度で実行（起動を最速化）
            // デリゲートのメモリアロケーションを削減
            Current.Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Background, new System.Action(() =>
            {
                FastExplorer.Controls.ThemedSvgIcon.RefreshAllInstances();
            }));
        }


        /// <summary>
        /// 再帰的に要素内のすべてのDependencyObjectのリソースを無効化します
        /// </summary>
        /// <param name="element">開始要素</param>
        public static void InvalidateResourcesRecursive(System.Windows.DependencyObject element)
        {
            if (element == null)
                return;

            // 型チェックを最適化：一度だけチェックして、複数のプロパティを無効化
            if (element is System.Windows.Controls.TextBlock textBlock)
            {
                // TextBlockの場合、Foregroundプロパティを無効化
                textBlock.InvalidateProperty(System.Windows.Controls.TextBlock.ForegroundProperty);
            }
            else if (element is System.Windows.Controls.Control control)
            {
                // Controlの場合、Foregroundプロパティを無効化
                control.InvalidateProperty(System.Windows.Controls.Control.ForegroundProperty);
            }
            else if (element is System.Windows.FrameworkElement fe)
            {
                // FrameworkElementの場合、TextElement.ForegroundとStyleプロパティを無効化
                fe.InvalidateProperty(System.Windows.Documents.TextElement.ForegroundProperty);
                fe.InvalidateProperty(System.Windows.FrameworkElement.StyleProperty);
            }

            // 子要素を再帰的に処理
            // GetChildrenCount()を一度だけ呼び出してキャッシュ（パフォーマンス向上）
            var childrenCount = System.Windows.Media.VisualTreeHelper.GetChildrenCount(element);
            for (int i = 0; i < childrenCount; i++)
            {
                var child = System.Windows.Media.VisualTreeHelper.GetChild(element, i);
                InvalidateResourcesRecursive(child);
            }
        }

        /// <summary>
        /// アプリケーションが閉じられるときに呼び出されます
        /// </summary>
        /// <param name="sender">イベントの送信元</param>
        /// <param name="e">終了イベント引数</param>
        private async void OnExit(object sender, ExitEventArgs e)
        {
            // WPF has closed its windows and the dispatcher still accepts calls.
            // Release cached native UIA providers before it stops processing them.
            int automationResult = UiaDisconnectAllProviders();
            if (automationResult < 0)
                (Services.GetService(typeof(ILogger<App>)) as ILogger<App>)?.LogError(
                    "UI Automation provider cleanup failed (HRESULT 0x{HResult:X8})", automationResult);
            _prewarmLease?.Dispose();
            StopStoreRestart();
            if (_restartActivationRejected) { _host.Dispose(); return; }
            // Exit handlers cannot rely on an async continuation after WPF shuts down.
            (Services.GetService(typeof(WindowSettingsService)) as WindowSettingsService)?
                .FlushFolderColumnWidthsAsync().GetAwaiter().GetResult();
            Resident?.Dispose();
            IsolatedShellOverlay.Shutdown();
            StartupDirectoryPrefetch.Shared.Clear();
            // 終了時に現在のテーマを保存
            if (!WaitingForFirstShow) SaveCurrentTheme();

            await _host.StopAsync();

            _host.Dispose();
        }

        [DllImport("UIAutomationCore.dll", ExactSpelling = true)]
        private static extern int UiaDisconnectAllProviders();

        /// <summary>
        /// 現在のテーマを保存します
        /// </summary>
        private void SaveCurrentTheme()
        {
            try
            {
                var windowSettingsService = Services.GetService(typeof(WindowSettingsService)) as WindowSettingsService;
                if (windowSettingsService != null)
                {
                    var currentTheme = ApplicationThemeManager.GetAppTheme();
                    var settings = windowSettingsService.GetSettings();
                    settings.Theme = currentTheme switch
                    {
                        ApplicationTheme.Light => "Light",
                        ApplicationTheme.Dark => "Dark",
                        _ => "System" // ApplicationTheme.Unknownの場合は"System"として保存
                    };
                    windowSettingsService.SaveSettings(settings);
                }
            }
            catch
            {
                // エラーハンドリング：保存に失敗してもアプリケーションの終了は続行
            }
        }

        /// <summary>
        /// アプリケーションによってスローされたが処理されていない例外が発生したときに呼び出されます
        /// </summary>
        /// <param name="sender">イベントの送信元</param>
        /// <param name="e">未処理例外イベント引数</param>
        private void OnDispatcherUnhandledException(object sender, DispatcherUnhandledExceptionEventArgs e)
        {
            // For more info see https://docs.microsoft.com/en-us/dotnet/api/system.windows.application.dispatcherunhandledexception?view=windowsdesktop-6.0
        }

        /// <summary>
        /// アプリケーションを自動再起動します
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
                    var assemblyLocation = Assembly.GetExecutingAssembly().Location;
                    if (!string.IsNullOrEmpty(assemblyLocation))
                    {
                        exePath = assemblyLocation;
                    }
                    // さらにフォールバック: プロセスのメインモジュールから取得
                    else
                    {
                        exePath = Process.GetCurrentProcess().MainModule?.FileName;
                    }
                }

                if (!string.IsNullOrEmpty(exePath) && File.Exists(exePath))
                {
                    // 新しいプロセスを起動してから現在のプロセスを終了
                    PrepareForExit();
                    Process.Start(exePath);
                    Shutdown();
                }
                else
                {
                    // 実行ファイルが見つからない場合は通常の終了
                    Shutdown();
                }
            }
            catch (Exception)
            {
                // エラーが発生した場合は通常の終了
                Shutdown();
            }
        }
    }
}

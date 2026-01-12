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
using System.Windows;
using System.Windows.Markup;
using System.Windows.Media;
using System.Windows.Threading;
using Wpf.Ui;
using Wpf.Ui.Appearance;
using Wpf.Ui.Controls;
using Wpf.Ui.DependencyInjection;
using FastExplorer.Logging;

namespace FastExplorer
{
    /// <summary>
    /// App.xamlの相互作用ロジック
    /// </summary>
    public partial class App
    {
        private ResourceDictionary? _darkThemeResources = null;
        private static ResourceDictionary? _listViewItemOverrideResources = null;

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

                var logDir = Path.Combine(AppContext.BaseDirectory, "logs");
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
                services.AddSingleton<Services.FavoriteService>();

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

        /// <summary>
        /// アプリケーションが読み込まれるときに呼び出されます
        /// </summary>
        /// <param name="sender">イベントの送信元</param>
        /// <param name="e">スタートアップイベント引数</param>
        private async void OnStartup(object sender, StartupEventArgs e)
        {
            InitializeExceptionLogging();

            // DLLの先読み（初回使用時の遅延を防ぐ）
            PreloadRequiredDlls();
            
            // 設定から言語を読み込んで初期化（設定ファイルから直接読み込む）
            LoadLanguageOnStartup();

            // コマンドライン引数を処理
            if (e.Args != null && e.Args.Length > 0)
            {
                var firstArg = e.Args[0];
                if (!string.IsNullOrEmpty(firstArg))
                {
                    // "--single-tab"フラグをチェック
                    if (firstArg == "--single-tab")
                    {
                        _isSingleTabMode = true;
                        
                        // 引数を順番に処理
                        for (int i = 1; i < e.Args.Length; i++)
                        {
                            var arg = e.Args[i];
                            if (string.IsNullOrEmpty(arg))
                                continue;
                            
                            // "--position"フラグをチェック
                            if (arg == "--position" && i + 1 < e.Args.Length)
                            {
                                var positionArg = e.Args[i + 1];
                                if (!string.IsNullOrEmpty(positionArg))
                                {
                                    // 位置を解析（例: "100,200"）
                                    var parts = positionArg.Split(',');
                                    if (parts.Length == 2 &&
                                        double.TryParse(parts[0], out double x) &&
                                        double.TryParse(parts[1], out double y))
                                    {
                                        _windowPosition = new System.Windows.Point(x, y);
                                    }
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

            // テーマを先に適用（起動時の高速化のため、同期的に実行）
            // リソースディクショナリーは必要になったときに読み込む（遅延初期化）
            LoadAndApplyThemeOnStartup();
            // リソース更新は既にLoadAndApplyThemeOnStartup内で実行されているため、ここでは実行しない

            // 既定ListViewItemスタイルが持つ FindAncestor(ItemsControl) バインディング由来の
            // 「Cannot find source for binding...」を根絶するため、該当プロパティを固定値で上書きしたStyleを
            // “最優先”で適用する（MergedDictionariesの最後に固定）
            ApplyListViewItemStyleOverride();

            // ウィンドウを表示
            await _host.StartAsync();

            // DB初期化
            await DbInitializer.EnsureDatabaseAsync();

            var outcome = await StoreAutoUpdater.CheckAndUpdateAsync();

            if (outcome == StoreAutoUpdater.UpdateOutcome.Completed)
            {
                // 更新が入った場合：
                // 多くのケースで「再起動」が望ましい（更新されたバイナリを確実に読み直す）
                
                // WPFUIのMessageBoxを使用して多言語化対応のメッセージを表示
                var messageBox = new Wpf.Ui.Controls.MessageBox
                {
                    Title = LocalizationHelper.GetString("Information"),
                    Content = LocalizationHelper.GetString("UpdateInstalledMessage"),
                    PrimaryButtonText = LocalizationHelper.GetString("OK"),
                    Owner = Current.MainWindow
                };
                await messageBox.ShowDialogAsync();

                // 自動再起動を実行
                RestartApplication();
            }
            else if (outcome == StoreAutoUpdater.UpdateOutcome.Error)
            {
                // 必要ならログだけ出して続行
                // MessageBox.Show("更新の確認に失敗しました。");
            }
        }

        private void InitializeExceptionLogging()
        {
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

        /// <summary>
        /// 既定の <see cref="ListViewItem"/> スタイルが持つ ItemsControl 祖先参照（FindAncestor）由来の
        /// バインディングエラーを発生させないように、Horizontal/VerticalContentAlignment を固定値で上書きした
        /// 派生スタイルを Application.Resources に注入します。
        /// </summary>
        public static void ApplyListViewItemStyleOverride()
        {
            try
            {
                if (Current == null)
                    return;

                // 上書き用の辞書を（必要なら）作り直す
                _listViewItemOverrideResources = new ResourceDictionary();

                // System / Wpf.Ui の両方で ListViewItem が存在するため、両方に対して上書きを作る
                InstallListViewItemStyleOverrideFor(typeof(System.Windows.Controls.ListViewItem), _listViewItemOverrideResources);
                InstallListViewItemStyleOverrideFor(typeof(Wpf.Ui.Controls.ListViewItem), _listViewItemOverrideResources);

                // MergedDictionaries の最後に必ず置く（リソース探索順の差異に強くする）
                if (Current.Resources is ResourceDictionary root)
                {
                    var merged = root.MergedDictionaries;

                    // 既存があれば除去（参照比較）
                    for (int i = merged.Count - 1; i >= 0; i--)
                    {
                        if (ReferenceEquals(merged[i], _listViewItemOverrideResources))
                        {
                            merged.RemoveAt(i);
                        }
                    }

                    merged.Add(_listViewItemOverrideResources);
                }
            }
            catch
            {
                // 失敗しても起動は継続
            }
        }

        private static void InstallListViewItemStyleOverrideFor(Type listViewItemType, ResourceDictionary targetDictionary)
        {
            try
            {
                // 既定（テーマ）スタイルを取得（MergedDictionaries を含めて探索）
                if (Current == null)
                    return;

                var baseStyleObj = Current.FindResource(listViewItemType);
                if (baseStyleObj is not Style baseStyle)
                    return;

                // NOTE:
                // `BasedOn` でテーマStyleを継承すると、Base側の FindAncestor(ItemsControl) Binding Setter が評価されて
                // System.Windows.Data Error: 4 が発生しうる。
                // そのため、BasedOnチェーンをフラット化して「コピー」し、Horizontal/VerticalContentAlignment の Setter を
                // 完全に除去した上で固定値Setterを追加する（= Binding を根絶する）。
                var flattened = FlattenAndSanitizeStyleChain(baseStyle, listViewItemType);
                if (flattened == null)
                    return;

                targetDictionary[listViewItemType] = flattened;
            }
            catch
            {
                // スタイルが見つからない/取得に失敗しても起動は継続
            }
        }

        private static Style? FlattenAndSanitizeStyleChain(Style leafStyle, Type targetType)
        {
            try
            {
                // root -> leaf の順に並べる（後のStyleほど優先）
                var chain = new System.Collections.Generic.List<Style>();
                for (var s = leafStyle; s != null; s = s.BasedOn)
                    chain.Add(s);
                chain.Reverse();

                var result = new Style(targetType);

                // Resources（MergedDictionaries含む）を順にマージ
                foreach (var s in chain)
                {
                    // merged dictionaries は参照で追加（テーマ辞書をそのまま使う）
                    foreach (var md in s.Resources.MergedDictionaries)
                        result.Resources.MergedDictionaries.Add(md);

                    foreach (var key in s.Resources.Keys)
                    {
                        if (key != null)
                            result.Resources[key] = s.Resources[key];
                    }
                }

                // Setters / EventSetters を順にコピー（後勝ち）。
                // ※ 同じSetterBaseインスタンスは複数コレクションに入れられないため、XAMLシリアライズで複製する。
                foreach (var s in chain)
                {
                    foreach (var setterBase in s.Setters)
                    {
                        if (setterBase is Setter st)
                        {
                            if (st.Property == System.Windows.Controls.Control.HorizontalContentAlignmentProperty ||
                                st.Property == System.Windows.Controls.Control.VerticalContentAlignmentProperty)
                            {
                                continue; // Binding由来のエラー根絶のため除外
                            }

                            // Setterは安全に新規生成（TargetNameも保持）
                            result.Setters.Add(new Setter(st.Property, st.Value, st.TargetName));
                        }
                        else if (setterBase is EventSetter es)
                        {
                            // イベントハンドラはそのままコピー（テーマ側は通常null/なし）
                            result.Setters.Add(new EventSetter(es.Event, es.Handler));
                        }
                        else
                        {
                            // 念のため他のSetterBaseはXAMLで複製を試みる
                            var cloned = TryXamlClone(setterBase) as SetterBase;
                            if (cloned != null)
                                result.Setters.Add(cloned);
                        }
                    }
                }

                // Triggers をチェーン分すべてコピー
                foreach (var s in chain)
                {
                    foreach (var triggerBase in s.Triggers)
                    {
                        var cloned = TryXamlClone(triggerBase) as TriggerBase;
                        if (cloned != null)
                        {
                            // Trigger内に Horizontal/VerticalContentAlignment の祖先参照Binding Setterが含まれている場合があるため除去する
                            RemoveAlignmentSettersFromTrigger(cloned);
                            result.Triggers.Add(cloned);
                        }
                    }
                }

                // 最後に固定値でAlignmentを付与（必ず優先される）
                result.Setters.Add(new Setter(System.Windows.Controls.Control.HorizontalContentAlignmentProperty, HorizontalAlignment.Stretch));
                result.Setters.Add(new Setter(System.Windows.Controls.Control.VerticalContentAlignmentProperty, VerticalAlignment.Center));

                return result;
            }
            catch
            {
                return null;
            }
        }

        private static void RemoveAlignmentSettersFromTrigger(TriggerBase trigger)
        {
            try
            {
                static bool IsAlignmentSetter(SetterBase sb)
                {
                    if (sb is not Setter s)
                        return false;

                    return s.Property == System.Windows.Controls.Control.HorizontalContentAlignmentProperty
                        || s.Property == System.Windows.Controls.Control.VerticalContentAlignmentProperty;
                }

                switch (trigger)
                {
                    case Trigger t:
                        RemoveMatchingSetters(t.Setters, IsAlignmentSetter);
                        break;
                    case MultiTrigger mt:
                        RemoveMatchingSetters(mt.Setters, IsAlignmentSetter);
                        break;
                    case DataTrigger dt:
                        RemoveMatchingSetters(dt.Setters, IsAlignmentSetter);
                        break;
                    case MultiDataTrigger mdt:
                        RemoveMatchingSetters(mdt.Setters, IsAlignmentSetter);
                        break;
                    default:
                        // EventTrigger 等は対象外
                        break;
                }
            }
            catch
            {
                // 失敗しても致命的ではない
            }
        }

        private static void RemoveMatchingSetters(SetterBaseCollection setters, Func<SetterBase, bool> predicate)
        {
            for (int i = setters.Count - 1; i >= 0; i--)
            {
                if (predicate(setters[i]))
                {
                    setters.RemoveAt(i);
                }
            }
        }

        private static object? TryXamlClone(object obj)
        {
            try
            {
                var xaml = XamlWriter.Save(obj);
                return XamlReader.Parse(xaml);
            }
            catch
            {
                return null;
            }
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
        /// 起動時に設定から言語を読み込んで初期化します
        /// </summary>
        private void LoadLanguageOnStartup()
        {
            try
            {
                // 設定ファイルから直接読み込む（WindowSettingsServiceを待たない）
                var localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
                var settingsFilePath = Path.Combine(localAppData, "FastExplorer", "window_settings.json");

                string languageCode = "ja"; // デフォルトは日本語

                // 起動時の高速化：File.Exists()の呼び出しを削減（直接ReadAllTextを試みる）
                try
                {
                    var json = File.ReadAllText(settingsFilePath);
                    var settings = System.Text.Json.JsonSerializer.Deserialize<Services.WindowSettings>(json);
                    
                    if (!string.IsNullOrEmpty(settings?.LanguageCode))
                    {
                        languageCode = settings.LanguageCode;
                    }
                }
                catch
                {
                    // ファイルが存在しない、またはJSONの読み込みに失敗した場合はシステム言語から初期化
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

                // メインアプリケーションのLocalizationHelperに言語コードを設定
                LocalizationHelper.CurrentLanguageCode = languageCode;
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
        private void LoadAndApplyThemeOnStartup()
        {
            try
            {
                // 設定ファイルから直接読み込む（WindowSettingsServiceを待たない）
                // パスをキャッシュして高速化
                var localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
                var settingsFilePath = Path.Combine(localAppData, "FastExplorer", "window_settings.json");

                ApplicationTheme themeToApply = ApplicationTheme.Unknown;
                Services.WindowSettings? settings = null;
                
                // 起動時の高速化：File.Exists()の呼び出しを削減（直接ReadAllTextを試みる）
                try
                {
                    var json = File.ReadAllText(settingsFilePath);
                    settings = System.Text.Json.JsonSerializer.Deserialize<Services.WindowSettings>(json);
                    
                    var themeStr = settings?.Theme;
                    if (themeStr != null && themeStr.Length > 0)
                    {
                        // switch式を最適化（文字列比較を高速化）
                        if (themeStr == "Dark")
                            themeToApply = ApplicationTheme.Dark;
                        else if (themeStr == "Light")
                            themeToApply = ApplicationTheme.Light;
                        // それ以外はUnknown（システムテーマ）
                    }
                }
                catch
                {
                    // ファイルが存在しない、またはJSONの読み込みに失敗した場合はデフォルトのテーマを使用
                }

                // ThemesDictionaryのThemeプロパティを先に更新（ApplicationThemeManager.Apply()の前に）
                if (Current.Resources is ResourceDictionary mainDictionary)
                {
                    var mergedDictionaries = mainDictionary.MergedDictionaries;
                    // LINQを避けて高速化（直接ループで検索）
                    ResourceDictionary? themesDict = null;
                    for (int i = 0; i < mergedDictionaries.Count; i++)
                    {
                        var dict = mergedDictionaries[i];
                        if (dict != null && dict.GetType().Name == "ThemesDictionary")
                        {
                            themesDict = dict;
                            break;
                        }
                    }
                    
                    if (themesDict != null)
                    {
                        var themeProperty = themesDict.GetType().GetProperty("Theme");
                        if (themeProperty != null)
                        {
                            var themeType = themeProperty.PropertyType;
                            string themeName;
                            
                            // ApplicationTheme.Unknownの場合は、システムテーマを取得
                            if (themeToApply == ApplicationTheme.Unknown)
                            {
                                var systemTheme = ApplicationThemeManager.GetSystemTheme();
                                themeName = systemTheme == SystemTheme.Dark ? "Dark" : "Light";
                            }
                            else
                            {
                                themeName = themeToApply == ApplicationTheme.Dark ? "Dark" : "Light";
                            }
                            
                            var themeValue = Enum.Parse(themeType, themeName);
                            themeProperty.SetValue(themesDict, themeValue);
                        }
                    }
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

                // リソースを即座に更新（ウィンドウ表示前に確実に適用するため）
                UpdateThemeResourcesInternal();
            }
            catch
            {
                // エラーハンドリング：デフォルトのテーマ（システムテーマ）を使用
                ApplicationThemeManager.Apply(ApplicationTheme.Unknown);
                // エラー時もリソースを更新
                UpdateThemeResourcesInternal();
                
                // エラー時もDateFormatHelperをデフォルト値で初期化
                Helpers.DateFormatHelper.CurrentDateFormat = FastExplorer.Services.DateFormatType.App;
            }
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

                        // ウィンドウのリソースを無効化
                        if (window is System.Windows.FrameworkElement fe)
                        {
                            fe.InvalidateProperty(System.Windows.FrameworkElement.StyleProperty);
                            fe.InvalidateProperty(System.Windows.Controls.Control.BackgroundProperty);
                        }

                        // タブとListViewの選択中の色を更新するため、スタイルを無効化してDynamicResourceの再評価を強制
                        Views.Windows.MainWindow.InvalidateTabAndListViewStyles(window);
                    }
                }
            }), System.Windows.Threading.DispatcherPriority.Loaded);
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
                    mainDictionary["TabAndNavigationBackgroundBrush"] = darkSecondaryBrush;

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
        public static void UpdateThemeResourcesInternal()
        {
            if (Current is App app)
            {
                // _darkThemeResourcesが初期化されていない場合は初期化
                if (app._darkThemeResources == null)
                {
                    app._darkThemeResources = new ResourceDictionary
                    {
                        Source = new Uri("pack://application:,,,/Resources/DarkThemeResources.xaml", UriKind.Absolute)
                    };
                }

                if (Current.Resources is ResourceDictionary mainDictionary)
                {
                    var mergedDictionaries = mainDictionary.MergedDictionaries;

                    // 既存のダークテーマリソースを検索（参照比較とSource比較の両方を使用）
                    // LINQを避けて高速化（直接ループで検索）
                    ResourceDictionary? existingDarkTheme = null;
                    var darkThemeResources = app._darkThemeResources;
                    for (int i = 0; i < mergedDictionaries.Count; i++)
                    {
                        var dict = mergedDictionaries[i];
                        if (dict == darkThemeResources)
                        {
                            // 参照が一致する場合
                            existingDarkTheme = dict;
                            break;
                        }
                        var source = dict.Source?.OriginalString;
                        if (source != null && source.Contains("DarkThemeResources.xaml"))
                        {
                            // Sourceが一致する場合
                            existingDarkTheme = dict;
                            break;
                        }
                    }

                    var isDark = ApplicationThemeManager.GetAppTheme() == ApplicationTheme.Dark;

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
                    
                    // ダークテーマリソースの追加/削除
                    if (isDark)
                    {
                        // ダークモードの場合：既存のダークテーマリソースを削除してから追加することで、確実に優先されるようにする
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
                            // ライトモードの場合は、現在のテーマカラーを取得（保存されたThirdColorCodeを使用）
                            try
                            {
                                var windowSettingsService = Services.GetService(typeof(WindowSettingsService)) as WindowSettingsService;
                                if (windowSettingsService != null)
                                {
                                    var currentSettings = windowSettingsService.GetSettings();
                                    if (!string.IsNullOrEmpty(currentSettings.ThemeThirdColorCode))
                                    {
                                        // ThirdColorCodeが設定されている場合はそれを使用
                                        var unfocusedPaneColor = FastColorConverter.ParseHexColor(currentSettings.ThemeThirdColorCode);
                                        var unfocusedPaneBrush = new SolidColorBrush(unfocusedPaneColor);
                                        mainDictionary["UnfocusedPaneBackgroundBrush"] = unfocusedPaneBrush;
                                        resourceChanged = true;
                                    }
                                    else
                                    {
                                        // フォールバック：ThemeColorの計算メソッドを使用して現在のテーマカラーから計算
                                        var currentMainBrush = mainDictionary["ApplicationBackgroundBrush"] as SolidColorBrush;
                                        if (currentMainBrush != null)
                                        {
                                            var mainColor = currentMainBrush.Color;
                                            var unfocusedPaneColor = Models.ThemeColor.CalculateLightColor(mainColor);
                                            var unfocusedPaneBrush = new SolidColorBrush(unfocusedPaneColor);
                                            mainDictionary["UnfocusedPaneBackgroundBrush"] = unfocusedPaneBrush;
                                            resourceChanged = true;
                                        }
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
            }

            // テーマ変更やリソース再評価のタイミングで ListViewItem の既定スタイルが戻る場合があるため、
            // 上書き辞書を再度 “最後尾” に適用してバインドエラーを根絶する
            ApplyListViewItemStyleOverride();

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
            // 終了時に現在のテーマを保存
            SaveCurrentTheme();

            await _host.StopAsync();

            _host.Dispose();
        }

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

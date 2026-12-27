using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Windows;

namespace FastExplorer.Services
{
    /// <summary>
    /// クイックアクセス（よく使うフォルダー）の統計情報。
    /// </summary>
    public class QuickAccessFolderUsage
    {
        /// <summary>
        /// フォルダー（または shell: など）のパス
        /// </summary>
        public string Path { get; set; } = string.Empty;

        /// <summary>
        /// アクセス回数
        /// </summary>
        public int AccessCount { get; set; } = 0;

        /// <summary>
        /// 最終アクセス（UTC ticks）
        /// </summary>
        public long LastAccessedUtcTicks { get; set; } = 0;
    }

    /// <summary>
    /// 右クリックメニューのタイプを表す列挙型
    /// </summary>
    public enum ContextMenuType
    {
        /// <summary>
        /// OS標準の右クリックメニュー
        /// </summary>
        OSStandard = 0,

        /// <summary>
        /// テーマカラー適用の右クリックメニュー（WindowsシェルメニューをWPFでラップしてテーマカラー適用）
        /// </summary>
        ThemedShell = 1,

        /// <summary>
        /// 独自右クリックメニュー（カスタムメニュー項目を表示、テーマカラーも適用）
        /// </summary>
        Custom = 2
    }

    /// <summary>
    /// 日付形式のタイプを表す列挙型
    /// </summary>
    public enum DateFormatType
    {
        /// <summary>
        /// アプリ形式（相対時間と日時、例: 4秒前, 2020年12月31日 14:30）
        /// </summary>
        App = 0,

        /// <summary>
        /// システム形式（yyyy/MM/dd HH:mm形式、例: 2025/12/21 16:10）
        /// </summary>
        System = 1,

        /// <summary>
        /// ユニバーサル形式（yyyy-MM-dd HH:mm:ss形式、例: 2025-12-21 16:10:52）
        /// </summary>
        Universal = 2
    }

    /// <summary>
    /// ウィンドウ設定の管理を行うサービス。
    /// 意図：ウィンドウサイズ・位置・テーマ・タブのパス・分割ペイン・背景画像・クイックアクセス等を JSON ファイルに永続化する。
    /// 必要性：起動時に前回の状態を復元し、終了時に現在の状態を保存する窓口として、アプリ全体で 1 インスタンスを共有する。
    /// </summary>
    public class WindowSettingsService
    {
        public event EventHandler? WindowBorderChanged;

        public void SetShowWindowBorder(bool enabled)
        {
            if (_settings.ShowWindowBorder == enabled) return;
            _settings.ShowWindowBorder = enabled;
            SaveSettings();
            WindowBorderChanged?.Invoke(this, EventArgs.Empty);
        }
        #region フィールド

        private readonly string _settingsFilePath;
        private FolderColumnWidthStore? _folderColumnWidths;
        internal FolderColumnWidthStore FolderColumnWidths => _folderColumnWidths ??= new(
            Path.Combine(Path.GetDirectoryName(_settingsFilePath)!, "folder_column_widths.db"));
        internal Task FlushFolderColumnWidthsAsync() => _folderColumnWidths?.FlushAsync() ?? Task.CompletedTask;
        private WindowSettings _settings = new();
        private System.Text.Json.Nodes.JsonObject _previous = new();
        private bool _published;
        private bool _hasPersistedWindowSettings;
        private bool _preserveUnreadSettings;

        internal static JsonSerializerOptions ReadOptions { get; } = new()
        {
            NumberHandling = JsonNumberHandling.AllowNamedFloatingPointLiterals,
            ReadCommentHandling = JsonCommentHandling.Skip,
            AllowTrailingCommas = true
        };

        #endregion

        #region コンストラクタ

        /// <summary>
        /// <see cref="WindowSettingsService"/>クラスの新しいインスタンスを初期化します。
        /// 意図：LocalApplicationData\FastExplorer 配下に window_settings.json を作成し、App の起動時読み込みがあればそれを使い二重読み込みを避ける。
        /// 必要性：起動前に App が読み込んだ設定を TakeStartupSettingsForService で受け取り、最初の GetSettings が即座に反映されるようにする。
        /// </summary>
        public WindowSettingsService()
            : this(Path.Combine(SharedPersistence.DirectoryPath, "window_settings.json"), FastExplorer.App.TakeStartupSettingsForService())
        {
        }

        internal WindowSettingsService(string settingsFilePath, WindowSettings? preloaded = null)
        {
            Directory.CreateDirectory(Path.GetDirectoryName(settingsFilePath)!);
            _settingsFilePath = settingsFilePath;
            // 起動時に App が既に読み込んだ設定があれば使い、二重読み込みを避ける
            if (preloaded != null)
            {
                _settings = preloaded;
                _hasPersistedWindowSettings = true;
            }
            else
            {
                LoadSettings();
            }
            ValidateAndRepairSettings();
            _previous = SharedPersistence.Snapshot(_settings);
            // Legacy settings remain readable; the native menu is now an explicit escape hatch.
            _settings.ContextMenuType = ContextMenuType.Custom;
            _settings.ContextMenuFavorites ??= new();
        }

        #endregion

        #region 設定取得・保存

        /// <summary>
        /// ウィンドウ設定を取得します。
        /// 意図：MainWindow・SettingsViewModel・ExplorerPageViewModel 等が現在の設定を参照する窓口。
        /// 必要性：設定はメモリ上の _settings を返し、永続化は SaveSettings で行う。編集時は呼び出し側でオブジェクトを編集してから SaveSettings を呼ぶ。
        /// </summary>
        /// <returns>ウィンドウ設定</returns>
        public WindowSettings GetSettings()
        {
            return _settings;
        }

        public event EventHandler? DisplayDensityChanged;

        public event EventHandler? GridLinesChanged;

        public event EventHandler? DetailsColumnsChanged;

        public List<Models.DetailsColumnSetting> GetDetailsColumns() => Models.DetailsColumnSetting.Normalize(_settings.DetailsColumns);

        public void SetDetailsColumns(IEnumerable<Models.DetailsColumnSetting> columns)
        {
            var normalized = Models.DetailsColumnSetting.Normalize(columns);
            if (_settings.DetailsColumns?.SequenceEqual(normalized) == true) return;
            _settings.DetailsColumns = normalized;
            SaveSettings(_settings);
            DetailsColumnsChanged?.Invoke(this, EventArgs.Empty);
        }

        public void SetGridLines(bool horizontal, bool vertical)
        {
            if (_settings.ShowHorizontalGridLines == horizontal && _settings.ShowVerticalGridLines == vertical) return;
            _settings.ShowHorizontalGridLines = horizontal;
            _settings.ShowVerticalGridLines = vertical;
            SaveSettings(_settings);
            GridLinesChanged?.Invoke(this, EventArgs.Empty);
        }

        public void SetDisplayDensity(Models.DisplayDensity density)
        {
            if (!Enum.IsDefined(density)) density = Models.DisplayDensity.Standard;
            if (_settings.DisplayDensity == density) return;
            _settings.DisplayDensity = density;
            SaveSettings(_settings);
            DisplayDensityChanged?.Invoke(this, EventArgs.Empty);
        }

        public event EventHandler? TabDisplayModeChanged;

        public event EventHandler? FolderSortModeChanged;

        public void SetFolderSortMode(Models.FolderSortMode mode)
        {
            if (!Enum.IsDefined(mode)) mode = Models.FolderSortMode.AlwaysFoldersFirst;
            if (_settings.FolderSortMode == mode) return;
            _settings.FolderSortMode = mode;
            SaveSettings(_settings);
            FolderSortModeChanged?.Invoke(this, EventArgs.Empty);
        }

        public event EventHandler? SideTabInsertionPositionChanged;

        public void SetSideTabInsertionPosition(Models.SideTabInsertionPosition position)
        {
            if (!Enum.IsDefined(position)) position = Models.SideTabInsertionPosition.End;
            if (_settings.SideTabInsertionPosition == position) return;
            _settings.SideTabInsertionPosition = position;
            SaveSettings(_settings);
            SideTabInsertionPositionChanged?.Invoke(this, EventArgs.Empty);
        }

        public event EventHandler? BackgroundTabRefreshChanged;
        public event EventHandler? KeepRunningInBackgroundChanged;
        public event EventHandler? TouchpadHistorySwipeChanged;
        public event EventHandler? PaneToggleOnEmptySpaceChanged;

        public void SetPaneToggleOnEmptySpace(bool enabled)
        {
            if (_settings.IsPaneToggleOnEmptySpaceEnabled == enabled) return;
            _settings.IsPaneToggleOnEmptySpaceEnabled = enabled;
            SaveSettings(_settings);
            PaneToggleOnEmptySpaceChanged?.Invoke(this, EventArgs.Empty);
        }

        public void SetTouchpadHistorySwipe(bool enabled)
        {
            if (_settings.IsTouchpadHistorySwipeEnabled == enabled) return;
            _settings.IsTouchpadHistorySwipeEnabled = enabled;
            SaveSettings(_settings);
            TouchpadHistorySwipeChanged?.Invoke(this, EventArgs.Empty);
        }

        public void SetKeepRunningInBackground(bool enabled)
        {
            if (_settings.KeepRunningInBackground == enabled) return;
            _settings.KeepRunningInBackground = enabled;
            SaveSettings(_settings);
            KeepRunningInBackgroundChanged?.Invoke(this, EventArgs.Empty);
        }

        public void SetBackgroundTabRefreshMode(Models.BackgroundTabRefreshMode mode)
        {
            if (!Enum.IsDefined(mode)) mode = Models.BackgroundTabRefreshMode.WhenManyTabs;
            if (_settings.BackgroundTabRefreshMode == mode) return;
            _settings.BackgroundTabRefreshMode = mode;
            SaveSettings(_settings);
            BackgroundTabRefreshChanged?.Invoke(this, EventArgs.Empty);
        }

        public void SetBackgroundTabRefreshThreshold(int count)
        {
            count = Math.Clamp(count, 2, 100);
            if (_settings.BackgroundTabRefreshThreshold == count) return;
            _settings.BackgroundTabRefreshThreshold = count;
            SaveSettings(_settings);
            BackgroundTabRefreshChanged?.Invoke(this, EventArgs.Empty);
        }

        public void SetTabDisplayMode(Models.TabDisplayMode mode)
        {
            if (!Enum.IsDefined(mode) || _settings.TabDisplayMode == mode) return;
            _settings.TabDisplayMode = mode;
            SaveSettings(_settings);
            TabDisplayModeChanged?.Invoke(this, EventArgs.Empty);
        }

        /// <summary>
        /// 設定がファイルから正常に読み込まれたかどうかを取得します。
        /// 読み込みに失敗した場合は false。この場合、ウィンドウサイズ・位置の復元は行わない。
        /// </summary>
        public bool HasPersistedWindowSettings => _hasPersistedWindowSettings;

        /// <summary>
        /// ウィンドウ設定を保存します。
        /// 意図：SettingsViewModel や MainWindow から、編集済みの設定を渡して永続化する。
        /// 必要性：_settings を更新してから SaveSettings() を呼び、一時ファイル経由の原子書き込みでファイル破損を防ぐ。
        /// </summary>
        /// <param name="settings">保存するウィンドウ設定</param>
        public void SaveSettings(WindowSettings settings)
        {
            _settings = settings;
            SaveSettings();
        }

        #endregion

        #region ファイル操作

        /// <summary>
        /// ウィンドウ設定を保存します。
        /// 繰り返し起動・終了で途中終了しても既存ファイルを壊さないよう、一時ファイルに書き出してからリネームする原子書き込みを行います。
        /// </summary>
        private void SaveSettings()
        {
            if (System.Windows.Application.Current is App { WaitingForFirstShow: true }) return;
            if (_preserveUnreadSettings)
                throw new IOException("Unread window settings could not be backed up; refusing to overwrite the original.");
            var current = SharedPersistence.Snapshot(_settings);
            bool visible = System.Windows.Application.Current is not App app || app.Resident?.IsResident != true;
            SharedPersistence.Submit(() =>
            {
                // 同じ内容の再保存を省く。失敗した保存は基準にせず次の要求で再試行する。
                if (_published && System.Text.Json.Nodes.JsonNode.DeepEquals(_previous, current)
                    && File.Exists(_settingsFilePath)) return;
                SharedPersistence.Save(_settingsFilePath, _previous, current, visible);
                _previous = current;
                _published = true;
            });
        }

        internal void ReloadBeforeFirstShow()
        {
            _published = false;
            LoadSettings();
            ValidateAndRepairSettings();
            _previous = SharedPersistence.Snapshot(_settings);
            _settings.ContextMenuType = ContextMenuType.Custom;
            _settings.ContextMenuFavorites ??= new();
        }

        /// <summary>
        /// ウィンドウ設定を読み込みます。
        /// ファイルが存在しない・破損している場合はデフォルト設定を使用し、破損時はバックアップを残します。
        /// </summary>
        private void LoadSettings()
        {
            string? json = null;
            try
            {
                json = ReadSettingsText(_settingsFilePath);
                _settings = JsonSerializer.Deserialize<WindowSettings>(json, ReadOptions) ?? new WindowSettings();
                _hasPersistedWindowSettings = true;
            }
            catch (FileNotFoundException)
            {
                _settings = new WindowSettings();
                _hasPersistedWindowSettings = false;
            }
            catch (JsonException)
            {
                // JSON のパースに失敗した場合は破損の可能性が高いためバックアップしてデフォルトで再開
                BackupCorruptedSettingsFile(json);
                _settings = new WindowSettings();
                _hasPersistedWindowSettings = false;
            }
            catch (Exception)
            {
                // その他の読み込み失敗（ファイルアクセス等）の場合はデフォルト設定を使用
                _preserveUnreadSettings = true;
                _settings = new WindowSettings();
                _hasPersistedWindowSettings = false;
            }
        }

        /// <summary>
        /// 読み込んだ設定の null 参照などを修復します。
        /// </summary>
        private void ValidateAndRepairSettings()
        {
            if (_settings.TabPaths == null)
                _settings.TabPaths = new List<string>();
            if (_settings.LeftPaneTabPaths == null)
                _settings.LeftPaneTabPaths = new List<string>();
            if (_settings.RightPaneTabPaths == null)
                _settings.RightPaneTabPaths = new List<string>();
            if (_settings.QuickAccessRecentFolderPaths == null)
                _settings.QuickAccessRecentFolderPaths = new List<string>();
            if (_settings.QuickAccessFolderUsages == null)
                _settings.QuickAccessFolderUsages = new List<QuickAccessFolderUsage>();
        }

        internal static string ReadSettingsText(string path)
        {
            // 置換中の一時的なファイル不在を初回起動と誤認しない。
            string json = string.Empty;
            SharedPersistence.Locked(path, () => json = SharedPersistence.ReadUnderGate(path));
            return json;
        }

        private void BackupCorruptedSettingsFile(string? original)
        {
            try
            {
                var backupPath = _settingsFilePath + ".bak." + DateTime.Now.ToString("yyyyMMdd_HHmmss") + "." + Guid.NewGuid().ToString("N");
                SharedPersistence.Locked(_settingsFilePath, () =>
                {
                    // 解析に失敗した内容だけを退避する。読み込み後の別プロセスの変更は保護する。
                    if (SharedPersistence.ReadUnderGate(_settingsFilePath) != original)
                    {
                        _preserveUnreadSettings = true;
                        return;
                    }
                    File.Move(_settingsFilePath, backupPath);
                });
            }
            catch
            {
                _preserveUnreadSettings = true;
            }
        }

        #endregion
    }

    /// <summary>
    /// ウィンドウ設定を表すクラス
    /// </summary>
    public class WindowSettings
    {
        #region プロパティ
        /// <summary>
        /// ウィンドウの幅を取得または設定します
        /// </summary>
        public double Width { get; set; } = 1100;

        /// <summary>
        /// ウィンドウの高さを取得または設定します
        /// </summary>
        public double Height { get; set; } = 650;

        /// <summary>
        /// ウィンドウの左位置を取得または設定します
        /// </summary>
        public double Left { get; set; } = double.NaN;

        /// <summary>
        /// ウィンドウの上位置を取得または設定します
        /// </summary>
        public double Top { get; set; } = double.NaN;

        /// <summary>
        /// ウィンドウの状態（最大化など）を取得または設定します
        /// </summary>
        public WindowState State { get; set; } = WindowState.Normal;

        /// <summary>設定画面専用の位置と通常サイズ。未保存の場合は親ウィンドウの中央へ表示する。</summary>
        public SavedWindowPlacement? SettingsWindowPlacement { get; set; }

        public bool ShowWindowBorder { get; set; } = true;

        /// <summary>
        /// アプリケーションのテーマを取得または設定します（"System"（規定）、"Light"、または"Dark"）
        /// </summary>
        public string Theme { get; set; } = "System";

        /// <summary>
        /// 選択されたテーマカラーの名前を取得または設定します
        /// </summary>
        public string? ThemeColorName { get; set; }

        /// <summary>
        /// 選択されたテーマカラーのカラーコードを取得または設定します
        /// </summary>
        public string? ThemeColorCode { get; set; }

        /// <summary>
        /// 選択されたテーマカラーのセカンダリカラーコードを取得または設定します
        /// </summary>
        public string? ThemeSecondaryColorCode { get; set; }

        /// <summary>
        /// 選択されたテーマカラーのサードカラーコードを取得または設定します（分割ペイン用の背景色）
        /// </summary>
        public string? ThemeThirdColorCode { get; set; }

        /// <summary>
        /// 保存されたタブのパスのリストを取得または設定します
        /// </summary>
        public List<string> TabPaths { get; set; } = new();
        public List<bool> TabLocks { get; set; } = new();
        public List<bool> LeftPaneTabLocks { get; set; } = new();
        public List<bool> RightPaneTabLocks { get; set; } = new();
        public List<string?> TabGroupIds { get; set; } = new();
        public List<string?> LeftPaneTabGroupIds { get; set; } = new();
        public List<string?> RightPaneTabGroupIds { get; set; } = new();
        public List<TabGroupSession> TabGroups { get; set; } = new();
        public List<TabGroupSession> LeftPaneTabGroups { get; set; } = new();
        public List<TabGroupSession> RightPaneTabGroups { get; set; } = new();

        public bool ShowHorizontalGridLines { get; set; }
        public bool ShowVerticalGridLines { get; set; }

        private Models.DisplayDensity _displayDensity = Models.DisplayDensity.Standard;
        public Models.DisplayDensity DisplayDensity
        {
            get => _displayDensity;
            set => _displayDensity = Enum.IsDefined(value) ? value : Models.DisplayDensity.Standard;
        }

        private Models.SideTabInsertionPosition _sideTabInsertionPosition = Models.SideTabInsertionPosition.End;
        public Models.SideTabInsertionPosition SideTabInsertionPosition
        {
            get => _sideTabInsertionPosition;
            set => _sideTabInsertionPosition = Enum.IsDefined(value) ? value : Models.SideTabInsertionPosition.End;
        }

        private Models.TabDisplayMode _tabDisplayMode = Models.TabDisplayMode.Top;
        private Models.FolderSortMode _folderSortMode = Models.FolderSortMode.AlwaysFoldersFirst;
        public Models.FolderSortMode FolderSortMode
        {
            get => _folderSortMode;
            set => _folderSortMode = Enum.IsDefined(value) ? value : Models.FolderSortMode.AlwaysFoldersFirst;
        }

        public Models.TabDisplayMode TabDisplayMode
        {
            get => _tabDisplayMode;
            set => _tabDisplayMode = Enum.IsDefined(value) ? value : Models.TabDisplayMode.Top;
        }
        public bool KeepRunningInBackground { get; set; }
        public bool IsTouchpadHistorySwipeEnabled { get; set; }

        private Models.BackgroundTabRefreshMode _backgroundTabRefreshMode = Models.BackgroundTabRefreshMode.WhenManyTabs;
        public Models.BackgroundTabRefreshMode BackgroundTabRefreshMode
        {
            get => _backgroundTabRefreshMode;
            set => _backgroundTabRefreshMode = Enum.IsDefined(value) ? value : Models.BackgroundTabRefreshMode.WhenManyTabs;
        }

        private int _backgroundTabRefreshThreshold = 5;
        public int BackgroundTabRefreshThreshold
        {
            get => _backgroundTabRefreshThreshold;
            set => _backgroundTabRefreshThreshold = Math.Clamp(value, 2, 100);
        }
        public double LeftSideTabWidth { get; set; } = 180;
        public double RightSideTabWidth { get; set; } = 180;
        public double LeftSideTabVerticalOffset { get; set; }
        public double RightSideTabVerticalOffset { get; set; }
        public int SelectedTabIndex { get; set; }
        public int SelectedLeftPaneTabIndex { get; set; }
        public int SelectedRightPaneTabIndex { get; set; }

        /// <summary>
        /// 分割ペインが有効かどうかを取得または設定します
        /// </summary>
        public bool IsSplitPaneEnabled { get; set; } = false;

        /// <summary>
        /// 左ペインのタブのパスのリストを取得または設定します
        /// </summary>
        public List<string> LeftPaneTabPaths { get; set; } = new();

        /// <summary>
        /// 右ペインのタブのパスのリストを取得または設定します
        /// </summary>
        public List<string> RightPaneTabPaths { get; set; } = new();

        /// <summary>
        /// 背景画像のファイルパスを取得または設定します
        /// </summary>
        public string? BackgroundImagePath { get; set; }

        /// <summary>
        /// 背景画像の不透明度を取得または設定します（0.0～1.0）
        /// </summary>
        public double BackgroundImageOpacity { get; set; } = 1.0;

        /// <summary>
        /// 背景画像の調整方法を取得または設定します
        /// </summary>
        public string BackgroundImageStretch { get; set; } = "FitToWindow";

        /// <summary>
        /// 背景画像の垂直方向の配置を取得または設定します
        /// </summary>
        public string BackgroundImageVerticalAlignment { get; set; } = "Center";

        /// <summary>
        /// 背景画像の水平方向の配置を取得または設定します
        /// </summary>
        public string BackgroundImageHorizontalAlignment { get; set; } = "Center";

        /// <summary>
        /// 選択された言語コードを取得または設定します（"ja", "en"など）
        /// </summary>
        public string LanguageCode { get; set; } = "ja-JP";

        /// <summary>
        /// 右クリックメニューのタイプを取得または設定します
        /// OSStandard: OS標準の右クリックメニュー
        /// ThemedShell: テーマカラー適用の右クリックメニュー（WindowsシェルメニューをWPFでラップ）
        /// Custom: 独自右クリックメニュー（カスタムメニュー項目を表示）
        /// </summary>
        public ContextMenuType ContextMenuType { get; set; } = ContextMenuType.Custom;
        public List<string> ContextMenuFavorites { get; set; } = new();
        public bool ShowLegacyContextMenu { get; set; } = true;

        /// <summary>
        /// FastExplorerの右クリックメニューを使用するかどうかを取得または設定します（後方互換性のため）
        /// このプロパティは、ContextMenuTypeに基づいて自動的に計算されます
        /// テーマカラー適用のメニュー（ThemedShell）は削除されたため、Customのみをサポートします
        /// </summary>
        [System.Text.Json.Serialization.JsonIgnore]
        public bool UseFastExplorerContextMenu
        {
            get => ContextMenuType == ContextMenuType.Custom;
            set
            {
                // ContextMenuTypeをCustomまたはOSStandardに設定（ThemedShellは削除されたため）
                ContextMenuType = value ? ContextMenuType.Custom : ContextMenuType.OSStandard;
            }
        }

        /// <summary>
        /// 日付形式のタイプを取得または設定します
        /// </summary>
        public DateFormatType DateFormat { get; set; } = DateFormatType.App;

        /// <summary>
        /// ホーム(クイックアクセス)の「最近使用したフォルダー」を何件まで記憶するか（1～10）。
        /// </summary>
        public int QuickAccessRecentFoldersMaxCount { get; set; } = 10;

        /// <summary>
        /// ホーム(クイックアクセス)の「最近使用したフォルダー」の履歴（先頭が最新）。
        /// 互換性維持のため残す（新規は QuickAccessFolderUsages を使用）。
        /// </summary>
        public List<string> QuickAccessRecentFolderPaths { get; set; } = new();

        /// <summary>
        /// ホーム(クイックアクセス)で「よく使うフォルダー」として記憶する情報（頻度ベース）。
        /// AccessCount 降順、同率は LastAccessedUtcTicks 降順で表示・保存します。
        /// </summary>
        public List<QuickAccessFolderUsage> QuickAccessFolderUsages { get; set; } = new();

        /// <summary>
        /// ホームの「ネットワークの場所」ウィジェットを表示するかどうか。
        /// </summary>
        public bool IsNetworkPlacesWidgetEnabled { get; set; } = true;

        /// <summary>
        /// ホームの「クイックアクセス」ウィジェットを表示するかどうか。
        /// </summary>
        public bool IsQuickAccessWidgetEnabled { get; set; } = true;

        /// <summary>
        /// ホームの「最近使用したファイル」ウィジェットを表示するかどうか。
        /// </summary>
        public bool IsRecentFilesWidgetEnabled { get; set; } = true;

        /// <summary>
        /// コマンドバーを表示するかどうか。
        /// </summary>
        public bool IsCommandBarVisible { get; set; } = false;

        /// <summary>
        /// DataGridの行選択を1列目のみに制限するかどうか。
        /// </summary>
        public bool IsRowSelectionFirstColumnOnly { get; set; } = false;

        public List<Models.DetailsColumnSetting> DetailsColumns { get; set; } = new();

        /// <summary>
        /// ナビゲーションメニュー（左ペイン）の開閉状態を取得または設定します。
        /// true: 開いている、false: 閉じている。
        /// </summary>
        public bool IsNavigationPaneOpen { get; set; } = true;

        public bool IsPaneToggleOnEmptySpaceEnabled { get; set; }

        #endregion
    }
}

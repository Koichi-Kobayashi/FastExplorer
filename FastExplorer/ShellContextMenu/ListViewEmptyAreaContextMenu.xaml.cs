using System;
using System.IO;
using System.Linq;
using System.Threading;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Threading;
using Wpf.Ui.Controls;
using MenuItem = Wpf.Ui.Controls.MenuItem;
using LocalizationHelper = FastExplorer.Helpers.LocalizationHelper;

namespace FastExplorer.ShellContextMenu
{
    /// <summary>
    /// ListViewの空いている領域を右クリックしたときに表示するコンテキストメニュー
    /// Filesアプリと同じUIコンテキストメニューを表示します
    /// </summary>
    public partial class ListViewEmptyAreaContextMenu : ContextMenu
    {
        private readonly Action<string>? _sortByColumnAction;
        private readonly Action<string>? _setLayoutAction;
        private readonly Action<string, System.Windows.Controls.ListView>? _startRenameAction;
        private readonly Action<string>? _groupByAction;
        private readonly Action<string>? _openAction;
        private readonly Action<string>? _openWithAction;
        private readonly Action<string>? _showPropertiesAction;
        private readonly System.Windows.Media.Brush _backgroundBrush;
        private readonly System.Windows.Media.Brush _borderBrush;
        private readonly System.Windows.Media.Brush _foregroundBrush;
        private readonly string? _currentPath;
        private readonly ICommand? _refreshCommand;
        private System.Windows.Controls.ListView? _listView;
        private readonly Func<Models.ViewMode>? _getCurrentViewMode;
        private readonly ViewModels.Pages.ExplorerViewModel? _explorerViewModel;

        /// <summary>
        /// コンテキストメニューを構築します
        /// </summary>
        /// <param name="refreshCommand">最新の情報に更新コマンド</param>
        /// <param name="addToFavoritesCommand">サイドバーにピン留めコマンド</param>
        /// <param name="currentPath">現在のパス</param>
        /// <param name="sortByColumnAction">並べ替えアクション（列名を指定）</param>
        /// <param name="setLayoutAction">レイアウト設定アクション（レイアウト名を指定）</param>
        /// <param name="startRenameAction">新規作成後の名前変更開始アクション（作成したアイテムのパスとListViewを指定）</param>
        /// <param name="groupByAction">グループ化アクション（グループ化の種類を指定）</param>
        /// <param name="openAction">開くアクション（パスを指定）</param>
        /// <param name="openWithAction">アプリを指定して開くアクション（パスを指定）</param>
        /// <param name="showPropertiesAction">プロパティ表示アクション（パスを指定）</param>
        /// <param name="getCurrentViewMode">現在のViewModeを取得する関数</param>
        /// <param name="explorerViewModel">ExplorerViewModel（ファイル作成などの操作に使用）</param>
        public ListViewEmptyAreaContextMenu(
            ICommand? refreshCommand = null,
            ICommand? addToFavoritesCommand = null,
            string? currentPath = null,
            Action<string>? sortByColumnAction = null,
            Action<string>? setLayoutAction = null,
            Action<string, System.Windows.Controls.ListView>? startRenameAction = null,
            Action<string>? groupByAction = null,
            Action<string>? openAction = null,
            Action<string>? openWithAction = null,
            Action<string>? showPropertiesAction = null,
            Func<Models.ViewMode>? getCurrentViewMode = null,
            ViewModels.Pages.ExplorerViewModel? explorerViewModel = null)
        {
            InitializeComponent();

            _sortByColumnAction = sortByColumnAction;
            _setLayoutAction = setLayoutAction;
            _startRenameAction = startRenameAction;
            _groupByAction = groupByAction;
            _openAction = openAction;
            _openWithAction = openWithAction;
            _showPropertiesAction = showPropertiesAction;
            _currentPath = currentPath;
            _refreshCommand = refreshCommand;
            _getCurrentViewMode = getCurrentViewMode;
            _explorerViewModel = explorerViewModel;

            // テーマカラーを取得（Application.Currentから取得）
            _backgroundBrush = Application.Current.TryFindResource("ApplicationBackgroundBrush") as System.Windows.Media.Brush
                ?? Application.Current.TryFindResource("ControlFillColorDefaultBrush") as System.Windows.Media.Brush
                ?? System.Windows.Media.Brushes.White;
            _borderBrush = Application.Current.TryFindResource("ControlStrokeColorDefaultBrush") as System.Windows.Media.Brush
                ?? System.Windows.Media.Brushes.LightGray;
            _foregroundBrush = Application.Current.TryFindResource("TextFillColorPrimaryBrush") as System.Windows.Media.Brush
                ?? System.Windows.Media.Brushes.Black;
            var secondaryForegroundBrush = Application.Current.TryFindResource("TextFillColorSecondaryBrush") as System.Windows.Media.Brush
                ?? System.Windows.Media.Brushes.Gray;

            // ContextMenuの背景色とボーダー色を設定
            Background = _backgroundBrush;
            BorderBrush = _borderBrush;

            // 多言語化テキストを設定（テーマカラー設定後に実行）
            // LocalizationHelperが正しく初期化されていることを確認
            System.Diagnostics.Debug.WriteLine($"ListViewEmptyAreaContextMenu: CurrentLanguageCode = {LocalizationHelper.CurrentLanguageCode}");
            SetLocalizedTexts();

            // 言語変更イベントに購読して、言語が変更されたときにテキストを更新
            FastExplorer.Helpers.LocalizationHelper.LanguageChanged += OnLanguageChanged;

            // 各要素のForegroundを設定
            LayoutIcon.Foreground = _foregroundBrush;
            LayoutText.Foreground = _foregroundBrush;
            SortIcon.Foreground = _foregroundBrush;
            SortText.Foreground = _foregroundBrush;
            SortMenuItem.Background = _backgroundBrush;
            GroupIcon.Foreground = _foregroundBrush;
            GroupText.Foreground = _foregroundBrush;
            OpenIcon.Foreground = _foregroundBrush;
            OpenText.Foreground = _foregroundBrush;
            OpenWithIcon.Foreground = _foregroundBrush;
            OpenWithText.Foreground = _foregroundBrush;
            RefreshIcon.Foreground = _foregroundBrush;
            RefreshText.Foreground = _foregroundBrush;
            RefreshShortcutText.Foreground = secondaryForegroundBrush; // ショートカットキー表示用の色を設定
            NewIcon.Foreground = _foregroundBrush;
            NewText.Foreground = _foregroundBrush;
            PasteShortcutIcon.Foreground = _foregroundBrush;
            PasteShortcutText.Foreground = _foregroundBrush;
            PinToSidebarIcon.Foreground = _foregroundBrush;
            PinToSidebarText.Foreground = _foregroundBrush;
            PinToStartIcon.Foreground = _foregroundBrush;
            PinToStartText.Foreground = _foregroundBrush;
            OpenTerminalIcon.Foreground = _foregroundBrush;
            OpenTerminalText.Foreground = _foregroundBrush;
            OpenTerminalShortcutText.Foreground = secondaryForegroundBrush; // ショートカットキー表示用の色を設定
            PropertiesIcon.Foreground = _foregroundBrush;
            PropertiesText.Foreground = _foregroundBrush;
            LoadingIcon.Foreground = _foregroundBrush;
            LoadingText.Foreground = _foregroundBrush;

            // レイアウト（サブメニュー）の子項目を追加（ViewModeContextMenuと同じ項目）
            LayoutMenuItem.Items.Add(CreateViewModeLayoutSubItem(LocalizationHelper.GetString("ViewModeDetails", "詳細表示"), "Details", Models.ViewMode.Details));
            LayoutMenuItem.Items.Add(CreateViewModeLayoutSubItem(LocalizationHelper.GetString("ViewModeList", "リスト表示"), "List", Models.ViewMode.List));
            LayoutMenuItem.Items.Add(CreateViewModeLayoutSubItem(LocalizationHelper.GetString("ViewModeTiles", "タイル表示"), "Tiles", Models.ViewMode.Tiles));
            LayoutMenuItem.Items.Add(new System.Windows.Controls.Separator());
            LayoutMenuItem.Items.Add(CreateViewModeLayoutSubItem(LocalizationHelper.GetString("ViewModeLargeIcons", "アイコン表示（大）"), "LargeIcons", Models.ViewMode.LargeIcons));
            LayoutMenuItem.Items.Add(CreateViewModeLayoutSubItem(LocalizationHelper.GetString("ViewModeMediumIcons", "アイコン表示（中）"), "MediumIcons", Models.ViewMode.MediumIcons));
            LayoutMenuItem.Items.Add(CreateViewModeLayoutSubItem(LocalizationHelper.GetString("ViewModeSmallIcons", "アイコン表示（小）"), "SmallIcons", Models.ViewMode.SmallIcons));
            LayoutMenuItem.Items.Add(new System.Windows.Controls.Separator());
            LayoutMenuItem.Items.Add(CreateViewModeLayoutSubItem(LocalizationHelper.GetString("ViewModeContent", "コンテンツ表示"), "Content", Models.ViewMode.Content));

            // 並べ替え（サブメニュー）の子項目にイベントハンドラーを設定
            SortByNameMenuItem.Click += (s, e) => _sortByColumnAction?.Invoke("Name");
            SortByDateModifiedMenuItem.Click += (s, e) => _sortByColumnAction?.Invoke("DateModified");
            SortByDateCreatedMenuItem.Click += (s, e) => _sortByColumnAction?.Invoke("DateCreated");
            SortByTypeMenuItem.Click += (s, e) => _sortByColumnAction?.Invoke("Type");
            SortBySizeMenuItem.Click += (s, e) => _sortByColumnAction?.Invoke("Size");
            SortAscendingMenuItem.Click += (s, e) => _sortByColumnAction?.Invoke("Ascending");
            SortDescendingMenuItem.Click += (s, e) => _sortByColumnAction?.Invoke("Descending");

            // 並び替えメニュー項目のスタイルを設定
            SortByNameMenuItem.Background = _backgroundBrush;
            SortByNameMenuItem.Foreground = _foregroundBrush;
            SortByDateModifiedMenuItem.Background = _backgroundBrush;
            SortByDateModifiedMenuItem.Foreground = _foregroundBrush;
            SortByDateCreatedMenuItem.Background = _backgroundBrush;
            SortByDateCreatedMenuItem.Foreground = _foregroundBrush;
            SortByTypeMenuItem.Background = _backgroundBrush;
            SortByTypeMenuItem.Foreground = _foregroundBrush;
            SortBySizeMenuItem.Background = _backgroundBrush;
            SortBySizeMenuItem.Foreground = _foregroundBrush;
            SortAscendingMenuItem.Background = _backgroundBrush;
            SortAscendingMenuItem.Foreground = _foregroundBrush;
            SortDescendingMenuItem.Background = _backgroundBrush;
            SortDescendingMenuItem.Foreground = _foregroundBrush;

            // グループメニューのイベントハンドラーを設定
            GroupNoneMenuItem.Click += (s, e) =>
            {
                System.Diagnostics.Debug.WriteLine($"GroupNoneMenuItem.Click: _groupByAction = {_groupByAction != null}");
                _groupByAction?.Invoke("None");
                this.IsOpen = false;
            };
            GroupByNameMenuItem.Click += (s, e) =>
            {
                System.Diagnostics.Debug.WriteLine($"GroupByNameMenuItem.Click: _groupByAction = {_groupByAction != null}");
                _groupByAction?.Invoke("Name");
                this.IsOpen = false;
            };
            GroupByTypeMenuItem.Click += (s, e) =>
            {
                System.Diagnostics.Debug.WriteLine($"GroupByTypeMenuItem.Click: _groupByAction = {_groupByAction != null}");
                _groupByAction?.Invoke("Type");
                this.IsOpen = false;
            };
            GroupByDateModifiedMenuItem.Click += (s, e) =>
            {
                System.Diagnostics.Debug.WriteLine($"GroupByDateModifiedMenuItem.Click: _groupByAction = {_groupByAction != null}");
                _groupByAction?.Invoke("DateModified");
                this.IsOpen = false;
            };

            // グループメニュー項目のスタイルを設定
            GroupNoneMenuItem.Background = _backgroundBrush;
            GroupNoneMenuItem.Foreground = _foregroundBrush;
            GroupByNameMenuItem.Background = _backgroundBrush;
            GroupByNameMenuItem.Foreground = _foregroundBrush;
            GroupByTypeMenuItem.Background = _backgroundBrush;
            GroupByTypeMenuItem.Foreground = _foregroundBrush;
            GroupByDateModifiedMenuItem.Background = _backgroundBrush;
            GroupByDateModifiedMenuItem.Foreground = _foregroundBrush;

            // コマンドの設定
            RefreshMenuItem.Command = refreshCommand;
            PinToSidebarMenuItem.Command = addToFavoritesCommand;

            // 開く、アプリを指定して開く、プロパティメニューのクリックイベントを設定
            OpenMenuItem.Click += (s, e) =>
            {
                if (!string.IsNullOrEmpty(_currentPath))
                {
                    _openAction?.Invoke(_currentPath);
                }
                this.IsOpen = false;
            };
            OpenWithMenuItem.Click += (s, e) =>
            {
                if (!string.IsNullOrEmpty(_currentPath))
                {
                    _openWithAction?.Invoke(_currentPath);
                }
                this.IsOpen = false;
            };
            PropertiesMenuItem.Click += (s, e) =>
            {
                if (!string.IsNullOrEmpty(_currentPath))
                {
                    _showPropertiesAction?.Invoke(_currentPath);
                }
                this.IsOpen = false;
            };

            // 新規作成メニューのクリックイベントを設定
            NewFolderMenuItem.Click += NewFolderMenuItem_Click;
            NewTextDocumentMenuItem.Click += NewTextDocumentMenuItem_Click;
            NewShortcutMenuItem.Click += NewShortcutMenuItem_Click;

            // ショートカットを貼り付け、スタートメニューにショートカットを作る、ターミナルで開くメニューのクリックイベントを設定
            PasteShortcutMenuItem.Click += PasteShortcutMenuItem_Click;
            PinToStartMenuItem.Click += PinToStartMenuItem_Click;
            OpenTerminalMenuItem.Click += OpenTerminalMenuItem_Click;

            // OpenedイベントでListViewを保存
            this.Opened += (s, e) =>
            {
                if (PlacementTarget is System.Windows.Controls.ListView listView)
                {
                    _listView = listView;
                }
            };

            // Unloadedイベントで言語変更イベントの購読を解除
            this.Unloaded += (s, e) =>
            {
                FastExplorer.Helpers.LocalizationHelper.LanguageChanged -= OnLanguageChanged;
            };

            // サブメニューを持つMenuItemのMouseEnterイベントを設定
            SetupSubmenuMouseEnter(LayoutMenuItem);
            SetupSubmenuMouseEnter(SortMenuItem);
            SetupSubmenuMouseEnter(GroupMenuItem);
            SetupSubmenuMouseEnter(NewMenuItem);

            // レイアウトサブメニューが開かれたときに、RadioButtonのチェック状態を更新
            LayoutMenuItem.SubmenuOpened += (s, e) =>
            {
                UpdateLayoutSubmenuCheckState();
            };

            // メインのMenuItemにもForegroundを設定
            LayoutMenuItem.Foreground = _foregroundBrush;
            SortMenuItem.Foreground = _foregroundBrush;
            GroupMenuItem.Foreground = _foregroundBrush;
            OpenMenuItem.Foreground = _foregroundBrush;
            OpenWithMenuItem.Foreground = _foregroundBrush;
            RefreshMenuItem.Foreground = _foregroundBrush;
            NewMenuItem.Foreground = _foregroundBrush;
            PasteShortcutMenuItem.Foreground = _foregroundBrush;
            PinToSidebarMenuItem.Foreground = _foregroundBrush;
            PinToStartMenuItem.Foreground = _foregroundBrush;
            OpenTerminalMenuItem.Foreground = _foregroundBrush;
            PropertiesMenuItem.Foreground = _foregroundBrush;
            LoadingMenuItem.Foreground = _foregroundBrush;

            // サブメニューのスタイルを設定
            SetupSubmenuStyle(LayoutMenuItem);
            SetupSubmenuStyle(SortMenuItem);
            SetupSubmenuStyle(GroupMenuItem);
            SetupSubmenuStyle(NewMenuItem);
        }

        /// <summary>
        /// 言語変更イベントハンドラー
        /// </summary>
        private void OnLanguageChanged(object? sender, string languageCode)
        {
            // UIスレッドで実行
            if (Dispatcher.CheckAccess())
            {
                SetLocalizedTexts();
                UpdateLayoutSubmenuTexts();
            }
            else
            {
                Dispatcher.BeginInvoke(DispatcherPriority.Normal, new Action(() =>
                {
                    SetLocalizedTexts();
                    UpdateLayoutSubmenuTexts();
                }));
            }
        }

        /// <summary>
        /// レイアウトサブメニューのテキストを更新します
        /// </summary>
        private void UpdateLayoutSubmenuTexts()
        {
            foreach (var item in LayoutMenuItem.Items)
            {
                if (item is MenuItem menuItem && menuItem.Header is System.Windows.Controls.Grid grid)
                {
                    var textBlock = grid.Children.OfType<System.Windows.Controls.TextBlock>().FirstOrDefault();
                    if (textBlock != null && menuItem.Tag is Models.ViewMode viewMode)
                    {
                        var text = viewMode switch
                        {
                            Models.ViewMode.Details => LocalizationHelper.GetString("ViewModeDetails", "詳細表示"),
                            Models.ViewMode.List => LocalizationHelper.GetString("ViewModeList", "リスト表示"),
                            Models.ViewMode.Tiles => LocalizationHelper.GetString("ViewModeTiles", "タイル表示"),
                            Models.ViewMode.LargeIcons => LocalizationHelper.GetString("ViewModeLargeIcons", "アイコン表示（大）"),
                            Models.ViewMode.MediumIcons => LocalizationHelper.GetString("ViewModeMediumIcons", "アイコン表示（中）"),
                            Models.ViewMode.SmallIcons => LocalizationHelper.GetString("ViewModeSmallIcons", "アイコン表示（小）"),
                            Models.ViewMode.Content => LocalizationHelper.GetString("ViewModeContent", "コンテンツ表示"),
                            _ => textBlock.Text
                        };
                        textBlock.Text = text;
                    }
                }
            }
        }

        /// <summary>
        /// 多言語化テキストを設定します
        /// </summary>
        private void SetLocalizedTexts()
        {
            // デバッグ: 言語コードと取得値を確認
            var layoutText = LocalizationHelper.GetString("Layout", "レイアウト");
            System.Diagnostics.Debug.WriteLine($"ListViewEmptyAreaContextMenu.SetLocalizedTexts: Layout = '{layoutText}'");
            
            // メインメニューのテキストを設定（デフォルト値を明示的に指定）
            LayoutText.Text = layoutText;
            SortText.Text = LocalizationHelper.GetString("Sort", "並べ替え");
            GroupText.Text = LocalizationHelper.GetString("Group", "グループで表示");
            OpenText.Text = LocalizationHelper.GetString("Open", "開く");
            OpenWithText.Text = LocalizationHelper.GetString("OpenWith", "アプリを指定して開く");
            RefreshText.Text = LocalizationHelper.GetString("Refresh", "最新の情報に更新");
            NewText.Text = LocalizationHelper.GetString("New", "新規作成");
            PasteShortcutText.Text = LocalizationHelper.GetString("PasteShortcut", "ショートカットを貼り付け");
            PinToSidebarText.Text = LocalizationHelper.GetString("PinToSidebar", "サイドバーにピン留めする");
            PinToStartText.Text = LocalizationHelper.GetString("PinToStart", "スタートメニューにショートカットを作る");
            OpenTerminalText.Text = LocalizationHelper.GetString("OpenTerminal", "ターミナルで開く");
            PropertiesText.Text = LocalizationHelper.GetString("Properties", "プロパティ");
            LoadingText.Text = LocalizationHelper.GetString("Loading", "読み込み中...");

            // 並べ替えサブメニューのテキストを設定
            SortByNameMenuItem.Header = LocalizationHelper.GetString("Name", "名前");
            SortByDateModifiedMenuItem.Header = LocalizationHelper.GetString("DateModified", "変更日時");
            SortByDateCreatedMenuItem.Header = LocalizationHelper.GetString("DateCreated", "作成日時");
            SortByTypeMenuItem.Header = LocalizationHelper.GetString("Type", "種類");
            SortBySizeMenuItem.Header = LocalizationHelper.GetString("Size", "サイズ");
            SortAscendingMenuItem.Header = LocalizationHelper.GetString("Ascending", "昇順");
            SortDescendingMenuItem.Header = LocalizationHelper.GetString("Descending", "降順");

            // グループサブメニューのテキストを設定
            GroupNoneMenuItem.Header = LocalizationHelper.GetString("None", "なし");
            GroupByNameMenuItem.Header = LocalizationHelper.GetString("Name", "名前");
            GroupByTypeMenuItem.Header = LocalizationHelper.GetString("Type", "種類");
            GroupByDateModifiedMenuItem.Header = LocalizationHelper.GetString("DateModified", "変更日時");

            // 新規作成サブメニューのテキストを設定
            NewFolderMenuItem.Header = LocalizationHelper.GetString("Folder", "フォルダー");
            NewTextDocumentMenuItem.Header = LocalizationHelper.GetString("TextDocument", "テキスト ドキュメント");
            NewShortcutMenuItem.Header = LocalizationHelper.GetString("Shortcut", "ショートカット");
        }

        /// <summary>
        /// サブメニューを持つMenuItemのMouseEnterイベントを設定します
        /// </summary>
        /// <param name="menuItem">対象のMenuItem</param>
        private void SetupSubmenuMouseEnter(MenuItem menuItem)
        {
            if (menuItem == null || menuItem.Items.Count == 0)
                return;

            // MenuItem全体でマウスイベントを処理するように設定
            menuItem.MouseEnter += (s, e) =>
            {
                // サブメニューを開く
                menuItem.IsSubmenuOpen = true;
            };

            // Header内の要素とその子要素にもマウスイベントを設定
            if (menuItem.Header is System.Windows.FrameworkElement headerElement)
            {
                SetupMouseEnterForElement(headerElement, menuItem);
            }
        }

        /// <summary>
        /// 要素とその子要素にMouseEnterイベントを設定します
        /// </summary>
        /// <param name="element">対象の要素</param>
        /// <param name="menuItem">MenuItem</param>
        private void SetupMouseEnterForElement(System.Windows.FrameworkElement element, MenuItem menuItem)
        {
            if (element == null)
                return;

            // 要素自体にMouseEnterイベントを設定
            element.MouseEnter += (s, e) =>
            {
                menuItem.IsSubmenuOpen = true;
            };

            // 子要素にも再帰的に設定
            if (element is System.Windows.Controls.Panel panel)
            {
                foreach (var child in panel.Children)
                {
                    if (child is System.Windows.FrameworkElement childElement)
                    {
                        SetupMouseEnterForElement(childElement, menuItem);
                    }
                }
            }
        }

        /// <summary>
        /// サブメニューのスタイルを設定します（メインメニューと同じ見た目にする）
        /// </summary>
        /// <param name="menuItem">対象のMenuItem</param>
        private void SetupSubmenuStyle(MenuItem menuItem)
        {
            if (menuItem == null || menuItem.Items.Count == 0)
                return;

            menuItem.SubmenuOpened += (s, e) =>
            {
                // サブメニューが開いた後にスタイルを適用（少し遅延させる）
                Dispatcher.BeginInvoke(DispatcherPriority.Loaded, new Action(() =>
                {
                    ApplySubmenuStyle(menuItem);
                }));
            };
        }

        /// <summary>
        /// サブメニューのスタイルを適用します
        /// </summary>
        /// <param name="menuItem">対象のMenuItem</param>
        private void ApplySubmenuStyle(MenuItem menuItem)
        {
            // サブメニューのPopupを取得
            var popup = FindVisualChild<System.Windows.Controls.Primitives.Popup>(menuItem);
            if (popup != null && popup.Child is System.Windows.FrameworkElement popupChild)
            {
                // Popup内のBorderを探してスタイルを適用
                var border = FindVisualChild<System.Windows.Controls.Border>(popupChild);
                if (border != null)
                {
                    border.Background = _backgroundBrush;
                    border.BorderBrush = _borderBrush;
                    border.BorderThickness = new Thickness(1);
                    border.CornerRadius = new CornerRadius(8);
                    border.Effect = new System.Windows.Media.Effects.DropShadowEffect
                    {
                        BlurRadius = 18,
                        Opacity = 0.8,
                        ShadowDepth = 0,
                        Color = System.Windows.Media.Color.FromArgb(0x40, 0x00, 0x00, 0x00)
                    };
                }
            }
        }

        /// <summary>
        /// ビジュアルツリーから指定された型の子要素を検索します
        /// </summary>
        private T? FindVisualChild<T>(System.Windows.DependencyObject parent) where T : System.Windows.DependencyObject
        {
            if (parent == null)
                return null;

            for (int i = 0; i < System.Windows.Media.VisualTreeHelper.GetChildrenCount(parent); i++)
            {
                var child = System.Windows.Media.VisualTreeHelper.GetChild(parent, i);
                if (child is T result)
                    return result;

                var childOfChild = FindVisualChild<T>(child);
                if (childOfChild != null)
                    return childOfChild;
            }

            return null;
        }

        private MenuItem CreateLayoutSubItem(string text, string layoutName)
        {
            var item = new MenuItem { Header = text, Background = _backgroundBrush, Foreground = _foregroundBrush };
            item.Click += (s, e) => _setLayoutAction?.Invoke(layoutName);
            return item;
        }

        /// <summary>
        /// レイアウトサブメニューのRadioButtonのチェック状態を更新します
        /// </summary>
        private void UpdateLayoutSubmenuCheckState()
        {
            if (_getCurrentViewMode == null)
                return;

            var currentViewMode = _getCurrentViewMode();

            foreach (var item in LayoutMenuItem.Items)
            {
                if (item is MenuItem menuItem && menuItem.Header is System.Windows.Controls.Grid grid)
                {
                    var radioButton = grid.Children.OfType<System.Windows.Controls.RadioButton>().FirstOrDefault();
                    if (radioButton != null)
                    {
                        var viewMode = GetViewModeFromMenuItem(menuItem);
                        if (viewMode.HasValue)
                        {
                            radioButton.IsChecked = viewMode.Value == currentViewMode;
                        }
                    }
                }
            }
        }

        /// <summary>
        /// MenuItemからViewModeを取得します
        /// </summary>
        private Models.ViewMode? GetViewModeFromMenuItem(MenuItem menuItem)
        {
            if (menuItem.Tag is Models.ViewMode viewMode)
            {
                return viewMode;
            }
            return null;
        }

        private MenuItem CreateViewModeLayoutSubItem(string text, string layoutName, Models.ViewMode viewMode)
        {
            var item = new MenuItem
            {
                Background = _backgroundBrush,
                Foreground = _foregroundBrush,
                Padding = new Thickness(0, 0, 0, 0),
                VerticalContentAlignment = VerticalAlignment.Center,
                Tag = viewMode // ViewModeをTagに保存
            };

            // RadioButtonを含むGridヘッダーを作成
            var grid = new System.Windows.Controls.Grid();
            grid.ColumnDefinitions.Add(new System.Windows.Controls.ColumnDefinition { Width = new GridLength(30) });
            grid.ColumnDefinitions.Add(new System.Windows.Controls.ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });

            var radioButton = new System.Windows.Controls.RadioButton
            {
                Margin = new Thickness(0, 0, 4, 0),
                Padding = new Thickness(0),
                VerticalAlignment = VerticalAlignment.Center,
                IsHitTestVisible = false
            };
            System.Windows.Controls.Grid.SetColumn(radioButton, 0);

            // 現在のViewModeと比較してチェック状態を設定
            if (_getCurrentViewMode != null)
            {
                radioButton.IsChecked = _getCurrentViewMode() == viewMode;
            }

            var textBlock = new System.Windows.Controls.TextBlock
            {
                Text = text,
                VerticalAlignment = VerticalAlignment.Center
            };
            System.Windows.Controls.Grid.SetColumn(textBlock, 1);

            grid.Children.Add(radioButton);
            grid.Children.Add(textBlock);

            item.Header = grid;
            item.Click += (s, e) => _setLayoutAction?.Invoke(layoutName);
            return item;
        }

        private MenuItem CreateSortSubItem(string text, string columnName)
        {
            var item = new MenuItem { Header = text, Background = _backgroundBrush, Foreground = _foregroundBrush };
            item.Click += (s, e) => _sortByColumnAction?.Invoke(columnName);
            return item;
        }

        /// <summary>
        /// 新規作成したアイテムの名前変更モードを開始します
        /// </summary>
        /// <param name="itemPath">作成したアイテムのパス</param>
        private void StartRenameForNewItem(string itemPath)
        {
            if (_listView == null || _startRenameAction == null)
                return;

            // リスト更新後に名前変更を開始するため、少し遅延させる
            Dispatcher.CurrentDispatcher.BeginInvoke(
                DispatcherPriority.Loaded,
                () => _startRenameAction(itemPath, _listView));
        }

        /// <summary>
        /// エラーダイアログを表示します
        /// </summary>
        private async System.Threading.Tasks.Task ShowErrorDialogAsync(string title, string message)
        {
            try
            {
                // MainWindowからRootContentDialogを取得
                var mainWindow = Application.Current.MainWindow;
                if (mainWindow != null)
                {
                    var contentPresenter = mainWindow.FindName("RootContentDialog") as ContentPresenter;
                    if (contentPresenter != null)
                    {
                        var contentDialog = new ContentDialog(contentPresenter)
                        {
                            Title = title,
                            Content = message,
                            CloseButtonText = LocalizationHelper.GetString("Close", "閉じる")
                        };

                        await contentDialog.ShowAsync();
                        return;
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"エラーダイアログ表示エラー: {ex.Message}");
                var messageBox = new Wpf.Ui.Controls.MessageBox
                {
                    Title = title,
                    Content = message,
                    CloseButtonText = LocalizationHelper.GetString("Close")
                };
                await messageBox.ShowDialogAsync();
            }
        }

        /// <summary>
        /// フォルダーを作成します
        /// </summary>
        private async void NewFolderMenuItem_Click(object sender, RoutedEventArgs e)
        {
            if (_explorerViewModel != null)
            {
                // ViewModelのメソッドを使用
                var newFolderPath = await _explorerViewModel.CreateNewFolderAsync();
                if (newFolderPath != null)
                {
                    // 名前変更モードを開始
                    StartRenameForNewItem(newFolderPath);
                }
            }
            else
            {
                // フォールバック: 既存のロジック（互換性のため）
                if (string.IsNullOrEmpty(_currentPath) || !Directory.Exists(_currentPath))
                {
                    return;
                }

                try
                {
                    // 新しいフォルダー名を生成（既存のフォルダー名と重複しないようにする）
                    string newFolderName = LocalizationHelper.GetString("NewFolder", "新しいフォルダー");
                    string newFolderPath = Path.Combine(_currentPath, newFolderName);
                    int counter = 1;

                    while (Directory.Exists(newFolderPath))
                    {
                        var format = LocalizationHelper.GetString("NewFolderWithNumber", "新しいフォルダー ({0})");
                        newFolderName = string.Format(format, counter);
                        newFolderPath = Path.Combine(_currentPath, newFolderName);
                        counter++;
                    }

                    // フォルダーを作成
                    Directory.CreateDirectory(newFolderPath);

                    // リストを更新
                    _refreshCommand?.Execute(null);

                    // 名前変更モードを開始
                    StartRenameForNewItem(newFolderPath);
                }
                catch (Exception ex)
                {
                    System.Diagnostics.Debug.WriteLine($"フォルダー作成エラー: {ex.Message}");
                    await ShowErrorDialogAsync(
                        LocalizationHelper.GetString("Error", "エラー"),
                        $"{LocalizationHelper.GetString("FailedToCreateFolder", "フォルダーの作成に失敗しました。")}\n{ex.Message}");
                }
            }
        }

        /// <summary>
        /// テキストファイルを作成します
        /// </summary>
        private async void NewTextDocumentMenuItem_Click(object sender, RoutedEventArgs e)
        {
            if (_explorerViewModel != null)
            {
                // ViewModelのメソッドを使用
                var newFilePath = await _explorerViewModel.CreateNewTextFileAsync();
                if (newFilePath != null)
                {
                    // 名前変更モードを開始
                    StartRenameForNewItem(newFilePath);
                }
            }
            else
            {
                // フォールバック: 既存のロジック（互換性のため）
                if (string.IsNullOrEmpty(_currentPath) || !Directory.Exists(_currentPath))
                {
                    return;
                }

                try
                {
                    // 新しいテキストファイル名を生成（既存のファイル名と重複しないようにする）
                    string newFileName = LocalizationHelper.GetString("NewTextDocument", "新しいテキスト ドキュメント.txt");
                    
                    // .txt拡張子が含まれていない場合は追加
                    if (!newFileName.EndsWith(".txt", StringComparison.OrdinalIgnoreCase))
                    {
                        newFileName += ".txt";
                    }
                    
                    string newFilePath = Path.Combine(_currentPath, newFileName);
                    int counter = 1;

                    while (File.Exists(newFilePath))
                    {
                        var format = LocalizationHelper.GetString("NewTextDocumentWithNumber", "新しいテキスト ドキュメント ({0}).txt");
                        newFileName = string.Format(format, counter);
                        
                        // .txt拡張子が含まれていない場合は追加
                        if (!newFileName.EndsWith(".txt", StringComparison.OrdinalIgnoreCase))
                        {
                            newFileName += ".txt";
                        }
                        
                        newFilePath = Path.Combine(_currentPath, newFileName);
                        counter++;
                    }

                    // テキストファイルを作成（空のファイル）
                    File.Create(newFilePath).Dispose();

                    // リストを更新
                    _refreshCommand?.Execute(null);

                    // 名前変更モードを開始
                    StartRenameForNewItem(newFilePath);
                }
                catch (Exception ex)
                {
                    System.Diagnostics.Debug.WriteLine($"テキストファイル作成エラー: {ex.Message}");
                    await ShowErrorDialogAsync(
                        LocalizationHelper.GetString("Error", "エラー"),
                        $"{LocalizationHelper.GetString("FailedToCreateTextFile", "テキストファイルの作成に失敗しました。")}\n{ex.Message}");
                }
            }
        }

        /// <summary>
        /// ショートカットを作成します
        /// </summary>
        private async void NewShortcutMenuItem_Click(object sender, RoutedEventArgs e)
        {
            if (_explorerViewModel != null)
            {
                // ViewModelのメソッドを使用
                await _explorerViewModel.CreateNewShortcutAsync();
            }
            else
            {
                // フォールバック: 既存のロジック（互換性のため）
                if (string.IsNullOrEmpty(_currentPath) || !Directory.Exists(_currentPath))
                {
                    return;
                }

                try
                {
                    // ショートカットの作成先を選択するダイアログを表示
                    var allFilesFilter = LocalizationHelper.GetString("AllFiles", "All files (*.*)|*.*");
                    if (!allFilesFilter.Contains("|"))
                    {
                        allFilesFilter = "All files (*.*)|*.*";
                    }

                    var dialog = new Microsoft.Win32.OpenFileDialog
                    {
                        Title = LocalizationHelper.GetString("SelectShortcutTarget", "ショートカットの作成先を選択"),
                        Filter = allFilesFilter,
                        CheckFileExists = true
                    };

                    if (dialog.ShowDialog() == true)
                    {
                        string targetPath = dialog.FileName;
                        string shortcutName = Path.GetFileNameWithoutExtension(targetPath) + ".lnk";
                        string shortcutPath = Path.Combine(_currentPath, shortcutName);
                        int counter = 1;

                        // 既存のショートカット名と重複しないようにする
                        while (File.Exists(shortcutPath))
                        {
                            shortcutName = $"{Path.GetFileNameWithoutExtension(targetPath)} ({counter}).lnk";
                            shortcutPath = Path.Combine(_currentPath, shortcutName);
                            counter++;
                        }

                        // ショートカットを作成
                        CreateShortcut(shortcutPath, targetPath);

                        // リストを更新
                        _refreshCommand?.Execute(null);
                    }
                }
                catch (Exception ex)
                {
                    System.Diagnostics.Debug.WriteLine($"ショートカット作成エラー: {ex.Message}");
                    await ShowErrorDialogAsync(
                        LocalizationHelper.GetString("Error", "エラー"),
                        $"{LocalizationHelper.GetString("FailedToCreateShortcut", "ショートカットの作成に失敗しました。")}\n{ex.Message}");
                }
            }
        }

        /// <summary>
        /// ショートカット（.lnkファイル）を作成します
        /// </summary>
        private void CreateShortcut(string shortcutPath, string targetPath)
        {
            if (_explorerViewModel != null)
            {
                // ViewModelのメソッドを使用
                _explorerViewModel.CreateShortcut(shortcutPath, targetPath);
            }
            else
            {
                // フォールバック: 既存のロジック（互換性のため）
                // WScript.Shell COMオブジェクトを使用してショートカットを作成
                var shellLinkType = Type.GetTypeFromProgID("WScript.Shell");
                if (shellLinkType == null)
                {
                    throw new InvalidOperationException(LocalizationHelper.GetString("WScriptShellCreationError", "WScript.Shell COMオブジェクトを作成できませんでした。"));
                }

                dynamic? shell = Activator.CreateInstance(shellLinkType);
                dynamic? shortcut = shell?.CreateShortcut(shortcutPath);
                shortcut?.TargetPath = targetPath;
                shortcut?.Description = LocalizationHelper.GetString("ShortcutDescription", new object[] { targetPath });
                shortcut?.WorkingDirectory = Path.GetDirectoryName(targetPath) ?? "";
                shortcut?.Save();
            }
        }

        /// <summary>
        /// ショートカットを貼り付けメニューがクリックされたときに呼び出されます
        /// </summary>
        private async void PasteShortcutMenuItem_Click(object sender, RoutedEventArgs e)
        {
            if (_explorerViewModel != null)
            {
                // ViewModelのメソッドを使用
                await _explorerViewModel.PasteShortcutAsync();
                this.IsOpen = false;
                return;
            }

            // フォールバック: 既存のロジック（互換性のため）
            await PasteShortcutMenuItem_Click_Fallback();
        }

        /// <summary>
        /// ショートカットを貼り付けメニューがクリックされたときのフォールバック処理
        /// </summary>
        private async System.Threading.Tasks.Task PasteShortcutMenuItem_Click_Fallback()
        {
            if (string.IsNullOrEmpty(_currentPath) || !Directory.Exists(_currentPath))
            {
                return;
            }

            try
            {
                // クリップボードからデータを取得
                var dataObject = System.Windows.Clipboard.GetDataObject();
                if (dataObject == null)
                {
                    return;
                }

                // ファイルドロップリストを取得
                System.Collections.Specialized.StringCollection? fileList = null;
                if (dataObject is System.Windows.DataObject dataObj)
                {
                    try
                    {
                        fileList = dataObj.GetFileDropList();
                    }
                    catch
                    {
                        // GetFileDropListが失敗した場合は、GetDataを使用
                    }
                }

                if (fileList == null || fileList.Count == 0)
                {
                    if (dataObject.GetDataPresent(System.Windows.DataFormats.FileDrop))
                    {
                        try
                        {
                            var data = dataObject.GetData(System.Windows.DataFormats.FileDrop);
                            if (data is string[] files)
                            {
                                fileList = new System.Collections.Specialized.StringCollection();
                                fileList.AddRange(files);
                            }
                        }
                        catch
                        {
                            // データ取得に失敗
                        }
                    }
                }

                // ファイルドロップリストからショートカットを作成
                bool hasShortcut = false;
                if (fileList != null && fileList.Count > 0)
                {
                    foreach (var sourcePathObj in fileList)
                    {
                        if (sourcePathObj is not string sourcePath)
                            continue;

                        if (string.IsNullOrEmpty(sourcePath))
                            continue;

                        // ファイルまたはフォルダーが存在することを確認
                        bool isFile = File.Exists(sourcePath);
                        bool isDirectory = Directory.Exists(sourcePath);
                        
                        if (!isFile && !isDirectory)
                            continue;

                        // .lnkファイルの場合は、そのままコピー
                        if (isFile && sourcePath.EndsWith(".lnk", StringComparison.OrdinalIgnoreCase))
                        {
                            hasShortcut = true;
                            string fileName = Path.GetFileName(sourcePath);
                            string destinationPath = Path.Combine(_currentPath, fileName);
                            int counter = 1;

                            // 既存のファイル名と重複しないようにする
                            while (File.Exists(destinationPath))
                            {
                                string nameWithoutExt = Path.GetFileNameWithoutExtension(fileName);
                                string extension = Path.GetExtension(fileName);
                                fileName = $"{nameWithoutExt} ({counter}){extension}";
                                destinationPath = Path.Combine(_currentPath, fileName);
                                counter++;
                            }

                            // ファイルをコピー
                            File.Copy(sourcePath, destinationPath, false);
                        }
                        else
                        {
                            // 通常のファイルまたはフォルダーの場合は、ショートカットを作成
                            hasShortcut = true;
                            
                            // ショートカット名を決定
                            string shortcutName = Path.GetFileName(sourcePath);
                            if (string.IsNullOrEmpty(shortcutName))
                            {
                                // ドライブのルートの場合
                                var root = Path.GetPathRoot(sourcePath);
                                if (!string.IsNullOrEmpty(root))
                                {
                                    shortcutName = root.TrimEnd('\\', '/');
                                }
                                else
                                {
                                    shortcutName = isDirectory ? "フォルダー" : "ファイル";
                                }
                            }
                            shortcutName += ".lnk";
                            
                            string shortcutPath = Path.Combine(_currentPath, shortcutName);
                            int counter = 1;

                            // 既存のファイル名と重複しないようにする
                            while (File.Exists(shortcutPath))
                            {
                                string nameWithoutExt = Path.GetFileNameWithoutExtension(shortcutName);
                                shortcutName = $"{nameWithoutExt} ({counter}).lnk";
                                shortcutPath = Path.Combine(_currentPath, shortcutName);
                                counter++;
                            }

                            // ショートカットを作成
                            CreateShortcut(shortcutPath, sourcePath);
                        }
                    }
                }

                // ショートカットファイルが見つからない場合、クリップボードからテキスト（パス）を取得してショートカットを作成
                if (!hasShortcut)
                {
                    // クリップボードからテキストを取得
                    string? clipboardText = null;
                    if (dataObject.GetDataPresent(System.Windows.DataFormats.Text))
                    {
                        try
                        {
                            clipboardText = dataObject.GetData(System.Windows.DataFormats.Text) as string;
                        }
                        catch
                        {
                            // テキスト取得に失敗
                        }
                    }

                    // UnicodeText形式も試す
                    if (string.IsNullOrEmpty(clipboardText) && dataObject.GetDataPresent(System.Windows.DataFormats.UnicodeText))
                    {
                        try
                        {
                            clipboardText = dataObject.GetData(System.Windows.DataFormats.UnicodeText) as string;
                        }
                        catch
                        {
                            // テキスト取得に失敗
                        }
                    }

                    if (!string.IsNullOrEmpty(clipboardText))
                    {
                        // 改行や空白を削除
                        clipboardText = clipboardText.Trim().Replace("\r\n", "\n").Replace("\n", " ").Trim();
                        
                        // 複数のパスが含まれている場合、最初のパスのみを使用
                        var paths = clipboardText.Split(new[] { ' ', '\t' }, StringSplitOptions.RemoveEmptyEntries);
                        string? targetPath = null;
                        
                        foreach (var path in paths)
                        {
                            var trimmedPath = path.Trim('"', '\''); // 引用符を削除
                            if (File.Exists(trimmedPath) || Directory.Exists(trimmedPath))
                            {
                                targetPath = trimmedPath;
                                break;
                            }
                        }

                        if (!string.IsNullOrEmpty(targetPath))
                        {
                            // ショートカット名を決定
                            string shortcutName = Path.GetFileName(targetPath);
                            if (string.IsNullOrEmpty(shortcutName))
                            {
                                // ドライブのルートの場合
                                var root = Path.GetPathRoot(targetPath);
                                if (!string.IsNullOrEmpty(root))
                                {
                                    shortcutName = root.TrimEnd('\\', '/');
                                }
                                else
                                {
                                    shortcutName = "ショートカット";
                                }
                            }
                            shortcutName += ".lnk";
                            
                            string shortcutPath = Path.Combine(_currentPath, shortcutName);
                            int counter = 1;

                            // 既存のファイル名と重複しないようにする
                            while (File.Exists(shortcutPath))
                            {
                                string nameWithoutExt = Path.GetFileNameWithoutExtension(shortcutName);
                                shortcutName = $"{nameWithoutExt} ({counter}).lnk";
                                shortcutPath = Path.Combine(_currentPath, shortcutName);
                                counter++;
                            }

                            // ショートカットを作成
                            CreateShortcut(shortcutPath, targetPath);
                            hasShortcut = true;
                        }
                    }
                }

                if (!hasShortcut)
                {
                    await ShowErrorDialogAsync(
                        LocalizationHelper.GetString("Error", "エラー"),
                        LocalizationHelper.GetString("NoShortcutInClipboard", "クリップボードにショートカットファイルまたは有効なパスがありません。"));
                    return;
                }

                // リストを更新
                _refreshCommand?.Execute(null);
                this.IsOpen = false;
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"ショートカット貼り付けエラー: {ex.Message}");
                await ShowErrorDialogAsync(
                    LocalizationHelper.GetString("Error", "エラー"),
                    $"{LocalizationHelper.GetString("FailedToPasteShortcut", "ショートカットの貼り付けに失敗しました。")}\n{ex.Message}");
            }
        }

        /// <summary>
        /// スタートメニューにショートカットを作るメニューがクリックされたときに呼び出されます
        /// </summary>
        private async void PinToStartMenuItem_Click(object sender, RoutedEventArgs e)
        {
            if (string.IsNullOrEmpty(_currentPath))
            {
                return;
            }

            if (_explorerViewModel != null)
            {
                // ViewModelのメソッドを使用
                await _explorerViewModel.PinToStartMenuAsync(_currentPath);
                this.IsOpen = false;
            }
            else
            {
                // フォールバック: 既存のロジック（互換性のため）
                try
                {
                    // スタートメニューのショートカットフォルダーのパスを取得
                    // Environment.SpecialFolder.StartMenu はユーザー用のスタートメニューを指します
                    // パス: %AppData%\Roaming\Microsoft\Windows\Start Menu\Programs\
                    // 全ユーザー用のスタートメニューは C:\ProgramData\Microsoft\Windows\Start Menu\Programs\ ですが、
                    // 通常はユーザー用のスタートメニューにショートカットを作成するのが適切です
                    string startMenuPath = Path.Combine(
                        Environment.GetFolderPath(Environment.SpecialFolder.StartMenu),
                        "Programs");

                    // フォルダーの場合は、そのフォルダーへのショートカットを作成
                    if (Directory.Exists(_currentPath))
                    {
                        string shortcutName = Path.GetFileName(_currentPath);
                        if (string.IsNullOrEmpty(shortcutName))
                        {
                            shortcutName = "Folder";
                        }
                        string shortcutPath = Path.Combine(startMenuPath, $"{shortcutName}.lnk");
                        int counter = 1;

                        // 既存のショートカット名と重複しないようにする
                        while (File.Exists(shortcutPath))
                        {
                            shortcutPath = Path.Combine(startMenuPath, $"{shortcutName} ({counter}).lnk");
                            counter++;
                        }

                        // ショートカットを作成
                        CreateShortcut(shortcutPath, _currentPath);
                    }
                    // ファイルの場合は、そのファイルへのショートカットを作成
                    else if (File.Exists(_currentPath))
                    {
                        string shortcutName = Path.GetFileNameWithoutExtension(_currentPath);
                        if (string.IsNullOrEmpty(shortcutName))
                        {
                            shortcutName = "File";
                        }
                        string shortcutPath = Path.Combine(startMenuPath, $"{shortcutName}.lnk");
                        int counter = 1;

                        // 既存のショートカット名と重複しないようにする
                        while (File.Exists(shortcutPath))
                        {
                            shortcutPath = Path.Combine(startMenuPath, $"{shortcutName} ({counter}).lnk");
                            counter++;
                        }

                        // ショートカットを作成
                        CreateShortcut(shortcutPath, _currentPath);
                    }
                    else
                    {
                        await ShowErrorDialogAsync(
                            LocalizationHelper.GetString("Error", "エラー"),
                            LocalizationHelper.GetString("PathNotFound", "指定されたパスが見つかりません。"));
                        return;
                    }

                    this.IsOpen = false;
                }
                catch (Exception ex)
                {
                    System.Diagnostics.Debug.WriteLine($"スタートメニューにショートカット作成エラー: {ex.Message}");
                    await ShowErrorDialogAsync(
                        LocalizationHelper.GetString("Error", "エラー"),
                        $"{LocalizationHelper.GetString("FailedToPinToStart", "スタートメニューにショートカットの作成に失敗しました。")}\n{ex.Message}");
                }
            }
        }

        /// <summary>
        /// ターミナルで開くメニューがクリックされたときに呼び出されます
        /// </summary>
        private async void OpenTerminalMenuItem_Click(object sender, RoutedEventArgs e)
        {
            if (_explorerViewModel != null)
            {
                // ViewModelのメソッドを使用
                await _explorerViewModel.OpenTerminalAsync();
                this.IsOpen = false;
            }
            else
            {
                // フォールバック: 既存のロジック（互換性のため）
                if (string.IsNullOrEmpty(_currentPath) || !Directory.Exists(_currentPath))
                {
                    return;
                }

                try
                {
                    // PowerShellを優先的に使用
                    var powershellPath = GetPowerShellPath();
                    if (!string.IsNullOrEmpty(powershellPath))
                    {
                        var processStartInfo = new System.Diagnostics.ProcessStartInfo
                        {
                            FileName = powershellPath,
                            WorkingDirectory = _currentPath,
                            UseShellExecute = true
                        };
                        System.Diagnostics.Process.Start(processStartInfo);
                    }
                    else
                    {
                        // PowerShellが見つからない場合はコマンドプロンプトを使用
                        var cmdPath = Environment.GetEnvironmentVariable("COMSPEC") ?? "cmd.exe";
                        var processStartInfo = new System.Diagnostics.ProcessStartInfo
                        {
                            FileName = cmdPath,
                            Arguments = $"/K cd /d \"{_currentPath}\"",
                            WorkingDirectory = _currentPath,
                            UseShellExecute = true
                        };
                        System.Diagnostics.Process.Start(processStartInfo);
                    }

                    this.IsOpen = false;
                }
                catch (Exception ex)
                {
                    System.Diagnostics.Debug.WriteLine($"ターミナルで開くエラー: {ex.Message}");
                    await ShowErrorDialogAsync(
                        LocalizationHelper.GetString("Error", "エラー"),
                        $"{LocalizationHelper.GetString("OpenTerminalError", "ターミナルを開く際にエラーが発生しました。")}\n{ex.Message}");
                }
            }
        }

        /// <summary>
        /// PowerShellのパスを取得します（フォールバック用）
        /// </summary>
        private static string? GetPowerShellPath()
        {
            try
            {
                // PowerShell 7 (pwsh.exe) を優先的に探す
                var programFiles = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles);
                var programFilesX86 = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86);
                var localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);

                // PowerShell 7の一般的なパス
                var possiblePaths = new[]
                {
                    Path.Combine(programFiles, "PowerShell", "7", "pwsh.exe"),
                    Path.Combine(programFilesX86, "PowerShell", "7", "pwsh.exe"),
                    Path.Combine(localAppData, "Microsoft", "WindowsApps", "pwsh.exe"),
                    @"C:\Program Files\PowerShell\7\pwsh.exe",
                    @"C:\Program Files (x86)\PowerShell\7\pwsh.exe"
                };

                foreach (var path in possiblePaths)
                {
                    if (File.Exists(path))
                        return path;
                }

                // PowerShell 5.1 (powershell.exe) を探す
                var system32 = Environment.GetFolderPath(Environment.SpecialFolder.System);
                var powershellPath = Path.Combine(system32, "WindowsPowerShell", "v1.0", "powershell.exe");
                if (File.Exists(powershellPath))
                    return powershellPath;

                // 環境変数PATHから探す
                var pathEnv = Environment.GetEnvironmentVariable("PATH");
                if (!string.IsNullOrEmpty(pathEnv))
                {
                    var paths = pathEnv.Split(Path.PathSeparator);
                    foreach (var path in paths)
                    {
                        var pwshPath = Path.Combine(path, "pwsh.exe");
                        if (File.Exists(pwshPath))
                            return pwshPath;

                        var psPath = Path.Combine(path, "powershell.exe");
                        if (File.Exists(psPath))
                            return psPath;
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"GetPowerShellPath: Error getting PowerShell path: {ex.Message}");
            }

            return null;
        }
    }
}


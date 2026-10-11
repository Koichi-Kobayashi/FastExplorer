using System;
using System.Collections.Generic;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;
using Wpf.Ui;
using Wpf.Ui.Controls;

namespace FastExplorer.Controls
{
    /// <summary>
    /// コマンドバーコントロール
    /// </summary>
    public partial class CommandBar : UserControl
    {
        #region 依存関係プロパティ

        /// <summary>
        /// 分割ペインが有効かどうか
        /// </summary>
        public static readonly DependencyProperty IsSplitPaneEnabledProperty =
            DependencyProperty.Register(
                nameof(IsSplitPaneEnabled),
                typeof(bool),
                typeof(CommandBar),
                new PropertyMetadata(false, OnIsSplitPaneEnabledChanged));

        /// <summary>
        /// 現在のパス
        /// </summary>
        public static readonly DependencyProperty CurrentPathProperty =
            DependencyProperty.Register(
                nameof(CurrentPath),
                typeof(string),
                typeof(CommandBar),
                new PropertyMetadata(string.Empty));

        /// <summary>
        /// ターゲットペイン（0=左、2=右）
        /// </summary>
        public static readonly DependencyProperty TargetPaneProperty =
            DependencyProperty.Register(
                nameof(TargetPane),
                typeof(int),
                typeof(CommandBar),
                new PropertyMetadata(0, OnTargetPaneChanged));

        /// <summary>
        /// 左ペインのパス
        /// </summary>
        public static readonly DependencyProperty LeftPanePathProperty =
            DependencyProperty.Register(
                nameof(LeftPanePath),
                typeof(string),
                typeof(CommandBar),
                new PropertyMetadata(string.Empty));

        /// <summary>
        /// 右ペインのパス
        /// </summary>
        public static readonly DependencyProperty RightPanePathProperty =
            DependencyProperty.Register(
                nameof(RightPanePath),
                typeof(string),
                typeof(CommandBar),
                new PropertyMetadata(string.Empty));

        /// <summary>
        /// 分割ペインが有効かどうかを取得または設定します
        /// </summary>
        public bool IsSplitPaneEnabled
        {
            get => (bool)GetValue(IsSplitPaneEnabledProperty);
            set => SetValue(IsSplitPaneEnabledProperty, value);
        }

        /// <summary>
        /// 現在のパスを取得または設定します
        /// </summary>
        public string CurrentPath
        {
            get => (string)GetValue(CurrentPathProperty);
            set => SetValue(CurrentPathProperty, value);
        }

        /// <summary>
        /// ターゲットペインを取得または設定します
        /// </summary>
        public int TargetPane
        {
            get => (int)GetValue(TargetPaneProperty);
            set => SetValue(TargetPaneProperty, value);
        }

        /// <summary>
        /// 左ペインのパスを取得または設定します
        /// </summary>
        public string LeftPanePath
        {
            get => (string)GetValue(LeftPanePathProperty);
            set => SetValue(LeftPanePathProperty, value);
        }

        /// <summary>
        /// 右ペインのパスを取得または設定します
        /// </summary>
        public string RightPanePath
        {
            get => (string)GetValue(RightPanePathProperty);
            set => SetValue(RightPanePathProperty, value);
        }

        #endregion

        #region イベント

        /// <summary>
        /// コマンド実行時に発生するイベント
        /// </summary>
        public event EventHandler<CommandExecutedEventArgs>? CommandExecuted;

        /// <summary>
        /// ターゲットペイン変更時に発生するイベント
        /// </summary>
        public event EventHandler<int>? TargetPaneChanged;

        /// <summary>成功したコマンドの完了後、操作対象の一覧へフォーカスを戻す要求。</summary>
        public event EventHandler<int>? FocusPaneRequested;

        #endregion

        #region フィールド

        private CommandBarService? _commandBarService;
        private CancellationTokenSource? _suggestionCancellationToken;
        private readonly TimeSpan _suggestionDelay = TimeSpan.FromMilliseconds(150);
        private long _inputRevision;
        private long _paneRevision;
        private bool _suggestionSelectedByKeyboard;
        private readonly HashSet<(string Input, int Pane)> _pendingCommands = new();

        #endregion

        #region コンストラクタ

        /// <summary>
        /// <see cref="CommandBar"/>クラスの新しいインスタンスを初期化します
        /// </summary>
        public CommandBar()
        {
            InitializeComponent();
            Loaded += CommandBar_Loaded;
            Unloaded += CommandBar_Unloaded;
            SizeChanged += (_, _) => UpdateTitleBarLayout();
            CommandInputBorder.SizeChanged += (_, _) => RefreshSuggestionPlacement();
        }

        private Window? _ownerWindow;
        private double _titleRight;
        private double _captionInset;

        // The control spans the entire title bar. Symmetric exclusion zones keep
        // the input centered independently of the active pane.
        internal void SetTitleBarBounds(double titleRight, double captionInset)
        {
            if (_titleRight == titleRight && _captionInset == captionInset) return;
            _titleRight = titleRight;
            _captionInset = captionInset;
            UpdateTitleBarLayout();
        }

        private void UpdateTitleBarLayout()
        {
            double inset = Math.Max(_titleRight + 12, _captionInset + 12);
            CommandInputBorder.Width = Math.Max(0, Math.Min(450, ActualWidth - 2 * inset));
            RefreshSuggestionPlacement();
        }

        internal bool IsInteractiveAt(Point screenPoint)
        {
            if (!IsVisible) return false;
            return Contains(CommandInputBorder);

            bool Contains(FrameworkElement element)
            {
                if (!element.IsVisible) return false;
                Point point = element.PointFromScreen(screenPoint);
                return new Rect(element.RenderSize).Contains(point);
            }
        }

        private void CommandBar_Loaded(object sender, RoutedEventArgs e)
        {
            _ownerWindow = Window.GetWindow(this);
            if (_ownerWindow == null) return;
            _ownerWindow.LocationChanged += OwnerWindow_Changed;
            _ownerWindow.StateChanged += OwnerWindow_Changed;
            _ownerWindow.SizeChanged += OwnerWindow_SizeChanged;
            _ownerWindow.DpiChanged += OwnerWindow_DpiChanged;
        }

        private void CommandBar_Unloaded(object sender, RoutedEventArgs e)
        {
            SuggestionsPopup.IsOpen = false;
            _suggestionCancellationToken?.Cancel();
            if (_ownerWindow == null) return;
            _ownerWindow.LocationChanged -= OwnerWindow_Changed;
            _ownerWindow.StateChanged -= OwnerWindow_Changed;
            _ownerWindow.SizeChanged -= OwnerWindow_SizeChanged;
            _ownerWindow.DpiChanged -= OwnerWindow_DpiChanged;
            _ownerWindow = null;
        }

        private void OwnerWindow_Changed(object? sender, EventArgs e) => RefreshSuggestionPlacement();
        private void OwnerWindow_SizeChanged(object sender, SizeChangedEventArgs e) => RefreshSuggestionPlacement();
        private void OwnerWindow_DpiChanged(object sender, DpiChangedEventArgs e) =>
            Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Loaded, new Action(RefreshSuggestionPlacement));

        private void RefreshSuggestionPlacement()
        {
            if (!SuggestionsPopup.IsOpen) return;
            // WPF Popup lives in a separate HWND and does not follow window moves automatically.
            double offset = SuggestionsPopup.HorizontalOffset;
            SuggestionsPopup.SetCurrentValue(System.Windows.Controls.Primitives.Popup.HorizontalOffsetProperty, offset + 1);
            SuggestionsPopup.SetCurrentValue(System.Windows.Controls.Primitives.Popup.HorizontalOffsetProperty, offset);
        }

        private void DismissSuggestions()
        {
            _suggestionCancellationToken?.Cancel();
            SuggestionsPopup.IsOpen = false;
        }

        private void SuggestionsPopup_Closed(object sender, EventArgs e) =>
            _suggestionCancellationToken?.Cancel();

        private void CommandInput_ContextMenuOpening(object sender, ContextMenuEventArgs e) =>
            DismissSuggestions();

        #endregion

        #region 初期化

        /// <summary>
        /// コマンドバーサービスを設定します
        /// </summary>
        /// <param name="service">コマンドバーサービス</param>
        public void SetCommandBarService(CommandBarService service)
        {
            _commandBarService = service;
        }

        #endregion

        #region プロパティ変更コールバック

        private static void OnIsSplitPaneEnabledChanged(DependencyObject d, DependencyPropertyChangedEventArgs e)
        {
            if (d is CommandBar commandBar)
            {
                commandBar._paneRevision++;

            }
        }

        private static void OnTargetPaneChanged(DependencyObject d, DependencyPropertyChangedEventArgs e)
        {
            if (d is CommandBar commandBar)
            {
                commandBar._paneRevision++;

            }
        }

        #endregion

        #region テキスト入力

        private void CommandInput_TextChanged(object sender, TextChangedEventArgs e)
        {
            _suggestionSelectedByKeyboard = false;
            _inputRevision++;
            var hasText = !string.IsNullOrEmpty(CommandInput.Text);
            PlaceholderText.Visibility = hasText ? Visibility.Collapsed : Visibility.Visible;
            ClearButton.Visibility = hasText ? Visibility.Visible : Visibility.Collapsed;

            // Empty input must not schedule candidates after cancel/clear/completion.
            if (hasText) UpdateSuggestionsAsync();
            else DismissSuggestions();
        }

        private void CommandInput_PreviewKeyDown(object sender, KeyEventArgs e)
        {
            switch (e.Key)
            {
                case Key.Down:
                    if (SuggestionsPopup.IsOpen && SuggestionsList.Items.Count > 0)
                    {
                        if (SuggestionsList.SelectedIndex < SuggestionsList.Items.Count - 1)
                        {
                            SuggestionsList.SelectedIndex++;
                        }
                        else
                        {
                            SuggestionsList.SelectedIndex = 0;
                        }
                        SuggestionsList.ScrollIntoView(SuggestionsList.SelectedItem);
                        _suggestionSelectedByKeyboard = true;
                        e.Handled = true;
                    }
                    break;

                case Key.Up:
                    if (SuggestionsPopup.IsOpen && SuggestionsList.Items.Count > 0)
                    {
                        if (SuggestionsList.SelectedIndex > 0)
                        {
                            SuggestionsList.SelectedIndex--;
                        }
                        else
                        {
                            SuggestionsList.SelectedIndex = SuggestionsList.Items.Count - 1;
                        }
                        SuggestionsList.ScrollIntoView(SuggestionsList.SelectedItem);
                        _suggestionSelectedByKeyboard = true;
                        e.Handled = true;
                    }
                    break;

                case Key.Tab:
                    if (SuggestionsPopup.IsOpen && SuggestionsList.SelectedItem is CommandSuggestion suggestion)
                    {
                        ApplySuggestion(suggestion);
                        e.Handled = true;
                    }
                    break;

                case Key.Escape:
                    if (SuggestionsPopup.IsOpen)
                    {
                        DismissSuggestions();
                        e.Handled = true;
                    }
                    else if (!string.IsNullOrEmpty(CommandInput.Text))
                    {
                        CommandInput.Clear();
                        e.Handled = true;
                    }
                    break;
            }
        }

        private void CommandInput_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.Enter)
            {
                if (SuggestionsPopup.IsOpen && SuggestionsList.SelectedItem is CommandSuggestion suggestion &&
                    (_suggestionSelectedByKeyboard || ShouldCompleteNavigationPath()))
                {
                    ApplySuggestion(suggestion);
                    // Choosing the cd command itself starts argument entry, rather than
                    // executing a command that still has no folder argument.
                    var context = _commandBarService?.ParseInput(CommandInput.Text, TargetPane, CurrentPath, IsSplitPaneEnabled);
                    if (context != null && IsNavigationCommand(context.CommandName) && context.Arguments.Count == 0)
                    {
                        e.Handled = true;
                        return;
                    }
                }
                // Automatically highlighted children never replace an already complete path.
                ExecuteCurrentCommand();
                e.Handled = true;
            }
            else if (e.Key == Key.F1)
            {
                // ヘルプ表示
                CommandInput.Text = "help";
                ExecuteCurrentCommand();
                e.Handled = true;
            }
            else if (e.Key == Key.L && (Keyboard.Modifiers & ModifierKeys.Control) == ModifierKeys.Control)
            {
                // Ctrl+L で左ペイン選択
                if (IsSplitPaneEnabled)
                {
                    _paneRevision++;
                    TargetPane = 0;
                    TargetPaneChanged?.Invoke(this, 0);
                    e.Handled = true;
                }
            }
            else if (e.Key == Key.R && (Keyboard.Modifiers & ModifierKeys.Control) == ModifierKeys.Control)
            {
                // Ctrl+R で右ペイン選択
                if (IsSplitPaneEnabled)
                {
                    _paneRevision++;
                    TargetPane = 2;
                    TargetPaneChanged?.Invoke(this, 2);
                    e.Handled = true;
                }
            }
        }

        private void ClearButton_Click(object sender, RoutedEventArgs e)
        {
            CommandInput.Clear();
            DismissSuggestions();
            CommandInput.Focus();
        }

        #endregion

        #region オートコンプリート

        private async void UpdateSuggestionsAsync()
        {
            // 前回のリクエストをキャンセル
            _suggestionCancellationToken?.Cancel();
            _suggestionCancellationToken = new CancellationTokenSource();
            var token = _suggestionCancellationToken.Token;

            try
            {
                // 入力を待ってからサジェスト更新（デバウンス）
                // Let the short debounce finish, then discard superseded requests below.
                // Cancelling Task.Delay throws during normal typing and successful input clearing.
                await Task.Delay(_suggestionDelay);

                if (token.IsCancellationRequested)
                    return;

                if (_commandBarService == null)
                    return;

                var input = CommandInput.Text;

                // /L または /R オプションに基づいて正しいパスを取得
                var pathToUse = GetPathForSuggestions(input);
                var suggestions = _commandBarService.GetSuggestions(input, pathToUse);

                if (token.IsCancellationRequested)
                    return;

                // UIスレッドで更新
                await Dispatcher.InvokeAsync(() =>
                {
                    if (token.IsCancellationRequested) return;
                    SuggestionsList.ItemsSource = suggestions;
                    _suggestionSelectedByKeyboard = false;

                    if (suggestions.Count > 0 && CommandInput.IsKeyboardFocusWithin)
                    {
                        SuggestionsList.SelectedIndex = 0;
                        SuggestionsPopup.IsOpen = true;
                    }
                    else
                    {
                        SuggestionsPopup.IsOpen = false;
                    }
                });
            }
            catch (OperationCanceledException)
            {
                // キャンセルは正常
            }
            catch (Exception)
            {
                // エラーは無視
            }
        }

        /// <summary>
        /// 入力テキストから /L または /R オプションを検出し、対応するペインのパスを返します
        /// </summary>
        private string GetPathForSuggestions(string input)
        {
            if (!IsSplitPaneEnabled || _commandBarService == null)
                return CurrentPath;
            var context = _commandBarService.ParseInput(input, TargetPane, CurrentPath, true);
            return context.TargetPane == 0 ? LeftPanePath : RightPanePath;
        }

        private void SuggestionsList_PreviewMouseLeftButtonUp(object sender, MouseButtonEventArgs e)
        {
            if (e.ChangedButton != MouseButton.Left || e.OriginalSource is not DependencyObject source)
                return;
            // Only the item actually clicked may complete input. A scrollbar or empty
            // space must not apply a previously highlighted candidate.
            var item = ItemsControl.ContainerFromElement(SuggestionsList, source) as ListBoxItem;
            if (item?.Content is CommandSuggestion suggestion)
            {
                ApplySuggestion(suggestion);
                e.Handled = true;
            }
        }

        private void ApplySuggestion(CommandSuggestion suggestion)
        {
            CommandInput.Text = suggestion.CompletionText;
            CommandInput.CaretIndex = CommandInput.Text.Length;
            DismissSuggestions();
            CommandInput.Focus();

            // コマンドが完全な場合は実行しない（引数が必要な場合がある）
            // ユーザーがEnterを押すまで待つ
        }

        private static bool IsNavigationCommand(string command) =>
            command.Equals("cd", StringComparison.OrdinalIgnoreCase) ||
            command.Equals("chdir", StringComparison.OrdinalIgnoreCase) ||
            command.Equals("goto", StringComparison.OrdinalIgnoreCase);

        private bool ShouldCompleteNavigationPath()
        {
            if (_commandBarService == null) return false;
            var context = _commandBarService.ParseInput(CommandInput.Text, TargetPane, CurrentPath, IsSplitPaneEnabled);
            if (!IsNavigationCommand(context.CommandName)) return false;
            if (context.Arguments.Count == 0) return true;
            if (context.Arguments.Count != 1) return false;
            // Incomplete cd arguments may accept a candidate, but execution still
            // rejects unclosed quotes if no candidate completes the input.
            if (context.ParseError != null) return true;
            try
            {
                string path = Environment.ExpandEnvironmentVariables(context.Arguments[0]);
                string basePath = IsSplitPaneEnabled
                    ? (context.TargetPane == 0 ? LeftPanePath : RightPanePath) : CurrentPath;
                return !System.IO.Directory.Exists(CommandBarService.ResolveFileSystemPath(path, basePath));
            }
            catch (Exception ex) when (ex is ArgumentException or System.IO.IOException or NotSupportedException) { return false; }
        }

        #endregion

        #region コマンド実行

        private async void ExecuteCurrentCommand()
        {
            if (_commandBarService == null)
                return;

            var input = CommandInput.Text;
            if (string.IsNullOrWhiteSpace(input))
                return;

            var inputRevision = _inputRevision;
            var paneRevision = _paneRevision;

            DismissSuggestions();

            // コマンドをパース（初期TargetPaneとCurrentPathを使用）
            var context = _commandBarService.ParseInput(input, TargetPane, CurrentPath, IsSplitPaneEnabled);

            // /L または /R オプションでTargetPaneが変更された場合、正しいパスを設定
            bool paneChanged = IsSplitPaneEnabled && context.TargetPane != TargetPane;
            if (paneChanged)
            {
                context.CurrentPath = context.TargetPane == 0 ? LeftPanePath : RightPanePath;
            }

            var executionKey = (input, IsSplitPaneEnabled ? context.TargetPane : 0);
            if (!_pendingCommands.Add(executionKey)) return;
            try
            {
                // コマンドを実行
                var result = await _commandBarService.ExecuteCommandAsync(context);

                // イベントを発火
                CommandExecuted?.Invoke(this, new CommandExecutedEventArgs(context, result));

                // 成功した場合は入力をクリア
                if (result.Success)
                {
                    // 実行中や完了イベントで編集された次の入力は消さない。
                    bool inputUnchanged = _inputRevision == inputRevision;
                    bool canRestorePane = inputUnchanged && _paneRevision == paneRevision;
                    if (inputUnchanged)
                        CommandInput.Clear();

                    // 明示的に指定されたペインへ、実行完了後に切り替える
                    // 実行中に選び直したペインや表示モードを、古い結果で上書きしない。
                    if (paneChanged && canRestorePane && IsSplitPaneEnabled)
                    {
                        TargetPane = context.TargetPane;
                        TargetPaneChanged?.Invoke(this, context.TargetPane);
                    }

                    if (canRestorePane && _paneRevision == (paneChanged ? paneRevision + 1 : paneRevision) &&
                        !IsDialogCommand(context.CommandName))
                        FocusPaneRequested?.Invoke(this, IsSplitPaneEnabled ? context.TargetPane : 0);

                    // help/settingsコマンド以外は成功メッセージを表示
                    if (!string.Equals(context.CommandName, "help", StringComparison.OrdinalIgnoreCase) &&
                        !string.Equals(context.CommandName, "?", StringComparison.OrdinalIgnoreCase) &&
                        !string.Equals(context.CommandName, "settings", StringComparison.OrdinalIgnoreCase) &&
                        !string.Equals(context.CommandName, "config", StringComparison.OrdinalIgnoreCase) &&
                        !string.Equals(context.CommandName, "preferences", StringComparison.OrdinalIgnoreCase))
                    {
                        ShowSnackbarMessage(result.Message ?? LocalizationHelper.GetString("Completed"), isError: false);
                    }
                }
                else
                {
                    // エラーメッセージを表示
                    ShowSnackbarMessage(result.ErrorMessage ?? LocalizationHelper.GetString("Error"), isError: true);
                }
            }
            finally
            {
                _pendingCommands.Remove(executionKey);
            }
        }

        /// <summary>
        /// Snackbarでメッセージを表示します
        /// </summary>
        private static bool IsDialogCommand(string command) =>
            new[] { "help", "?", "settings", "config", "preferences" }.Contains(command, StringComparer.OrdinalIgnoreCase);

        private void ShowSnackbarMessage(string message, bool isError)
        {
            try
            {
                var snackbarService = App.Services.GetService(typeof(ISnackbarService)) as ISnackbarService;
                if (snackbarService != null)
                {
                    var appearance = isError
                        ? ControlAppearance.Danger
                        : ControlAppearance.Success;
                    var title = isError ? LocalizationHelper.GetString("Error") : LocalizationHelper.GetString("Completed");
                    var icon = isError
                        ? new SymbolIcon(SymbolRegular.ErrorCircle24)
                        : new SymbolIcon(SymbolRegular.CheckmarkCircle24);

                    snackbarService.Show(title, message, appearance, icon, TimeSpan.FromSeconds(3));
                }
            }
            catch
            {
                // Snackbarが使用できない場合は無視
            }
        }

        #endregion

        #region 公開メソッド

        /// <summary>
        /// コマンド入力にフォーカスを設定します
        /// </summary>
        public void FocusInput()
        {
            CommandInput.Focus();
        }

        /// <summary>
        /// コマンドを設定して実行します
        /// </summary>
        /// <param name="command">実行するコマンド</param>
        public void SetAndExecuteCommand(string command)
        {
            CommandInput.Text = command;
            ExecuteCurrentCommand();
        }

        #endregion
    }

    /// <summary>
    /// コマンド実行イベントの引数
    /// </summary>
    public class CommandExecutedEventArgs : EventArgs
    {
        /// <summary>
        /// 実行コンテキスト
        /// </summary>
        public CommandExecutionContext Context { get; }

        /// <summary>
        /// 実行結果
        /// </summary>
        public CommandResult Result { get; }

        /// <summary>
        /// <see cref="CommandExecutedEventArgs"/>クラスの新しいインスタンスを初期化します
        /// </summary>
        public CommandExecutedEventArgs(CommandExecutionContext context, CommandResult result)
        {
            Context = context;
            Result = result;
        }
    }
}

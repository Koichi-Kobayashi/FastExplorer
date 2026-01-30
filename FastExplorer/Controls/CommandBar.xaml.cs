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

        #endregion

        #region フィールド

        private CommandBarService? _commandBarService;
        private CancellationTokenSource? _suggestionCancellationToken;
        private readonly TimeSpan _suggestionDelay = TimeSpan.FromMilliseconds(150);

        #endregion

        #region コンストラクタ

        /// <summary>
        /// <see cref="CommandBar"/>クラスの新しいインスタンスを初期化します
        /// </summary>
        public CommandBar()
        {
            InitializeComponent();
            UpdatePaneSelectionVisibility();
        }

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
                commandBar.UpdatePaneSelectionVisibility();
            }
        }

        private static void OnTargetPaneChanged(DependencyObject d, DependencyPropertyChangedEventArgs e)
        {
            if (d is CommandBar commandBar)
            {
                commandBar.UpdatePaneButtonStates();
            }
        }

        private void UpdatePaneSelectionVisibility()
        {
            PaneSelectionPanel.Visibility = IsSplitPaneEnabled ? Visibility.Visible : Visibility.Collapsed;
        }

        private void UpdatePaneButtonStates()
        {
            LeftPaneButton.IsChecked = TargetPane == 0;
            RightPaneButton.IsChecked = TargetPane == 2;
        }

        #endregion

        #region ペイン選択

        private void LeftPaneButton_Click(object sender, RoutedEventArgs e)
        {
            TargetPane = 0;
            TargetPaneChanged?.Invoke(this, 0);
            UpdatePaneButtonStates();
            CommandInput.Focus();
        }

        private void RightPaneButton_Click(object sender, RoutedEventArgs e)
        {
            TargetPane = 2;
            TargetPaneChanged?.Invoke(this, 2);
            UpdatePaneButtonStates();
            CommandInput.Focus();
        }

        #endregion

        #region テキスト入力

        private void CommandInput_TextChanged(object sender, TextChangedEventArgs e)
        {
            var hasText = !string.IsNullOrEmpty(CommandInput.Text);
            PlaceholderText.Visibility = hasText ? Visibility.Collapsed : Visibility.Visible;
            ClearButton.Visibility = hasText ? Visibility.Visible : Visibility.Collapsed;

            // オートコンプリート更新
            UpdateSuggestionsAsync();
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
                        SuggestionsPopup.IsOpen = false;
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
                // サジェストが選択されている場合は適用
                if (SuggestionsPopup.IsOpen && SuggestionsList.SelectedItem is CommandSuggestion suggestion)
                {
                    ApplySuggestion(suggestion);
                    e.Handled = true;
                    return;
                }

                // コマンド実行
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
                    TargetPane = 0;
                    TargetPaneChanged?.Invoke(this, 0);
                    UpdatePaneButtonStates();
                    e.Handled = true;
                }
            }
            else if (e.Key == Key.R && (Keyboard.Modifiers & ModifierKeys.Control) == ModifierKeys.Control)
            {
                // Ctrl+R で右ペイン選択
                if (IsSplitPaneEnabled)
                {
                    TargetPane = 2;
                    TargetPaneChanged?.Invoke(this, 2);
                    UpdatePaneButtonStates();
                    e.Handled = true;
                }
            }
        }

        private void ClearButton_Click(object sender, RoutedEventArgs e)
        {
            CommandInput.Clear();
            SuggestionsPopup.IsOpen = false;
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
                await Task.Delay(_suggestionDelay, token);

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
                    SuggestionsList.ItemsSource = suggestions;

                    if (suggestions.Count > 0)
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
            if (!IsSplitPaneEnabled || string.IsNullOrEmpty(input))
            {
                return CurrentPath;
            }

            var lowerInput = input.ToLowerInvariant();

            // /L が含まれているか確認
            if (ContainsPaneOption(lowerInput, "/l"))
            {
                return LeftPanePath;
            }

            // /R が含まれているか確認
            if (ContainsPaneOption(lowerInput, "/r"))
            {
                return RightPanePath;
            }

            return CurrentPath;
        }

        /// <summary>
        /// 入力テキストにペインオプションが含まれているかどうかを判定します
        /// </summary>
        private bool ContainsPaneOption(string lowerInput, string option)
        {
            int index = 0;
            while ((index = lowerInput.IndexOf(option, index, StringComparison.Ordinal)) >= 0)
            {
                // 前に空白、タブ、または文字列先頭があるか確認
                bool hasPrecedingSpace = index == 0 || char.IsWhiteSpace(lowerInput[index - 1]);
                // 後に空白、タブ、または文字列終端があるか確認
                int afterIndex = index + option.Length;
                bool hasFollowingSpace = afterIndex >= lowerInput.Length || char.IsWhiteSpace(lowerInput[afterIndex]);

                if (hasPrecedingSpace && hasFollowingSpace)
                {
                    return true;
                }
                index++;
            }
            return false;
        }

        private void SuggestionsList_PreviewMouseLeftButtonUp(object sender, MouseButtonEventArgs e)
        {
            if (SuggestionsList.SelectedItem is CommandSuggestion suggestion)
            {
                ApplySuggestion(suggestion);
            }
        }

        private void ApplySuggestion(CommandSuggestion suggestion)
        {
            CommandInput.Text = suggestion.CompletionText;
            CommandInput.CaretIndex = CommandInput.Text.Length;
            SuggestionsPopup.IsOpen = false;

            // コマンドが完全な場合は実行しない（引数が必要な場合がある）
            // ユーザーがEnterを押すまで待つ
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

            SuggestionsPopup.IsOpen = false;

            // コマンドをパース（初期TargetPaneとCurrentPathを使用）
            var context = _commandBarService.ParseInput(input, TargetPane, CurrentPath, IsSplitPaneEnabled);

            // /L または /R オプションでTargetPaneが変更された場合、正しいパスを設定
            bool paneChanged = IsSplitPaneEnabled && context.TargetPane != TargetPane;
            if (paneChanged)
            {
                context.CurrentPath = context.TargetPane == 0 ? LeftPanePath : RightPanePath;
            }

            // コマンドを実行
            var result = await _commandBarService.ExecuteCommandAsync(context);

            // イベントを発火
            CommandExecuted?.Invoke(this, new CommandExecutedEventArgs(context, result));

            // 成功した場合は入力をクリア
            if (result.Success)
            {
                CommandInput.Clear();

                // /L または /R オプションでペインが変更された場合、L/Rボタンも切り替え
                if (paneChanged)
                {
                    TargetPane = context.TargetPane;
                    TargetPaneChanged?.Invoke(this, context.TargetPane);
                }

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

        /// <summary>
        /// Snackbarでメッセージを表示します
        /// </summary>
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

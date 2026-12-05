#if FASTDATAGRID_TRIAL
using System.Globalization;
using System.IO;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Threading;
using FastExplorer.Helpers;
using FastExplorer.Models;
using TrialGrid = FastDataGrid.FastDataGrid;

namespace FastExplorer.Views.Pages;

public partial class ExplorerPage
{
    private sealed partial class DetailsGridTrial
    {
        private TrialRename? rename;
        private bool renamePending;
        private int renameInputRevision;
        private DispatcherTimer? newItemRenameTimer;

        internal void StartNewItemRename(string path)
        {
            CancelNewItemRename();
            if (grid is not { } trial || tab is not { } target || target.ViewModel.IsRecycleBinView ||
                target.ViewModel.IsTagView || target.ViewModel.IsNetworkContainer) return;

            var model = target.ViewModel;
            if (!string.Equals(Path.GetDirectoryName(path), Path.TrimEndingDirectorySeparator(model.CurrentPath),
                StringComparison.OrdinalIgnoreCase)) return;
            var folderRevision = model.FolderPathRevision;
            if (TryBegin()) return;

            // Shell の新規作成では通知後に行が追加されるため、表示中のフォルダーでだけ待つ。
            var timer = new DispatcherTimer(DispatcherPriority.Background, trial.Dispatcher)
            {
                Interval = TimeSpan.FromMilliseconds(120)
            };
            int attempts = 25;
            newItemRenameTimer = timer;
            timer.Tick += (_, _) =>
            {
                if (--attempts == 0 || !ReferenceEquals(grid, trial) || !trial.IsVisible ||
                    !page.IsNewItemTabSelected(target) || model.FolderPathRevision != folderRevision || TryBegin())
                    CancelNewItemRename();
            };
            timer.Start();

            bool TryBegin()
            {
                if (rename is not null) return true;
                if (renamePending || model.HasPendingSessionEdits || rows is not { } source) return false;
                var item = model.Items.FirstOrDefault(item => string.Equals(item.FullPath, path, StringComparison.OrdinalIgnoreCase));
                if (item is null) return false;
                int row = source.IndexOf(item);
                if (row >= 0)
                {
                    trial.SelectedIndex = row;
                    BeginRename(trial);
                }
                return true;
            }
        }

        private void CancelNewItemRename()
        {
            newItemRenameTimer?.Stop();
            newItemRenameTimer = null;
        }

        private void BeginRename(TrialGrid trial)
        {
            if (rename is not null || renamePending || rows is null || tab is null || tab.ViewModel.HasPendingSessionEdits ||
                trial.SelectedItem is not FileSystemItem item || trial.SelectedIndex < 0) return;
            var column = NameColumn(trial);
            if (column < 0) return;
            var row = trial.SelectedIndex;
            trial.ScrollIntoView(row, column);
            trial.UpdateLayout();
            if (!ReferenceEquals(grid, trial) || !ReferenceEquals(trial.SelectedItem, item) ||
                trial.SelectedIndex != row || trial.GetVisibleCellTextBounds(row, column).IsEmpty) return;

            var editor = new TextBox
            {
                Text = item.Name,
                FontSize = (double)trial.GetValue(Control.FontSizeProperty),
                FlowDirection = trial.FlowDirection,
                Language = trial.Language,
                VerticalContentAlignment = VerticalAlignment.Center,
                Padding = new Thickness(4, 0, 4, 0)
            };
            AutomationProperties.SetAutomationId(editor, "FastDataGridTrialRename");
            AutomationProperties.SetName(editor, LocalizationHelper.GetString("Rename", "名前の変更"));
            var overlay = new Canvas { ClipToBounds = true };
            Grid.SetRow(overlay, Grid.GetRow(trial));
            Grid.SetColumn(overlay, Grid.GetColumn(trial));
            Grid.SetRowSpan(overlay, Grid.GetRowSpan(trial));
            Grid.SetColumnSpan(overlay, Grid.GetColumnSpan(trial));
            overlay.Children.Add(editor);
            var edit = new TrialRename(trial, overlay, editor, item, item.FullPath, row);
            rename = edit;
            editor.PreviewKeyDown += RenameKeyDown;
            editor.LostKeyboardFocus += RenameLostFocus;
            TextCompositionManager.AddPreviewTextInputStartHandler(editor, (_, _) => edit.Composing = true);
            TextCompositionManager.AddPreviewTextInputHandler(editor, (_, _) => edit.Composing = false);
            host.Children.Insert(host.Children.IndexOf(trial) + 1, overlay);
            host.UpdateLayout();
            PositionRenameEditor(this, EventArgs.Empty);
            if (!ReferenceEquals(rename, edit)) return;
            trial.LayoutUpdated += PositionRenameEditor;
            trial.AddHandler(ScrollViewer.ScrollChangedEvent, new ScrollChangedEventHandler(RenameScrollChanged));
            if (!editor.Focus()) Keyboard.Focus(editor);
            var extension = item.IsDirectory ? -1 : item.Name.LastIndexOf('.');
            editor.Select(0, extension > 0 ? extension : editor.Text.Length);
        }

        private static int NameColumn(TrialGrid trial)
        {
            for (var index = 0; index < trial.Columns.Count; index++)
                if (trial.Columns[index].AutomationId == "name") return index;
            return -1;
        }

        private void RenameScrollChanged(object sender, ScrollChangedEventArgs e) =>
            PositionRenameEditor(sender, e);

        private void PositionRenameEditor(object? sender, EventArgs e)
        {
            if (rename is not { } edit || rows is not { } source) return;
            var column = NameColumn(edit.Grid);
            // 行が移動したときだけ項目を引き直し、通常のスクロールでは行番号を再利用する。
            if (edit.Row >= source.Count || !ReferenceEquals(source[edit.Row], edit.Item))
                edit.Row = source.IndexOf(edit.Item);
            if (column < 0 || edit.Row < 0 || edit.Item.FullPath != edit.OldPath)
            {
                CloseRename(restoreFocus: edit.Editor.IsKeyboardFocusWithin);
                return;
            }
            var bounds = edit.Grid.GetVisibleCellTextBounds(edit.Row, column);
            if (bounds.IsEmpty)
            {
                CloseRename(restoreFocus: edit.Editor.IsKeyboardFocusWithin);
                return;
            }
            var origin = edit.Grid.TranslatePoint(bounds.TopLeft, edit.Overlay);
            Canvas.SetLeft(edit.Editor, origin.X);
            Canvas.SetTop(edit.Editor, origin.Y);
            edit.Editor.Width = bounds.Width;
            edit.Editor.Height = bounds.Height;
        }

        private async void RenameKeyDown(object sender, KeyEventArgs e)
        {
            if (rename is not { } edit || tab is not { } targetTab) return;
            // 変換中の Enter と Escape は IME に渡し、ファイル操作は変換終了後の Enter で確定する。
            if (e.Key == Key.ImeProcessed || edit.Composing)
            {
                if (e.Key == Key.Escape || e.Key == Key.ImeProcessed && e.ImeProcessedKey == Key.Escape)
                    edit.Composing = false;
                return;
            }
            if (e.Key == Key.F2)
            {
                e.Handled = true;
                return;
            }
            if (e.Key == Key.Escape)
            {
                e.Handled = true;
                CloseRename(restoreFocus: true);
                return;
            }
            if (e.Key != Key.Enter) return;
            e.Handled = true;
            if (e.IsRepeat) return;
            var name = edit.Editor.Text.Trim();
            if (string.IsNullOrWhiteSpace(name) || name == edit.Item.Name)
            {
                CloseRename(restoreFocus: true);
                return;
            }
            var model = targetTab.ViewModel;
            var folderRevision = model.FolderPathRevision;
            var inputRevision = renameInputRevision;
            renamePending = true;
            CloseRename(restoreFocus: true);
            try
            {
                if (!await model.RenameItemAsync(edit.OldPath, name, preserveContainers: true)) return;
                if (edit.Item.IsDirectory)
                    page.ViewModel.UpdateTabPathsAfterRename(edit.OldPath,
                        Path.Combine(Path.GetDirectoryName(edit.OldPath)!, name), targetTab);
                // 非同期の処理中に別のタブや行へ移った場合は、その操作を優先する。
                if (ReferenceEquals(grid, edit.Grid) && ReferenceEquals(tab, targetTab) &&
                    model.FolderPathRevision == folderRevision && renameInputRevision == inputRevision &&
                    edit.Grid.IsKeyboardFocusWithin && rows?.IndexOf(edit.Item) is >= 0 and var index)
                {
                    edit.Grid.SelectedIndex = index;
                    var column = NameColumn(edit.Grid);
                    if (column >= 0) edit.Grid.ScrollIntoView(index, column);
                }
            }
            finally { renamePending = false; }
        }

        private void RenameLostFocus(object sender, KeyboardFocusChangedEventArgs e) =>
            CloseRename(restoreFocus: false);

        private void CloseRename(bool restoreFocus)
        {
            if (rename is not { } edit) return;
            rename = null;
            edit.Grid.LayoutUpdated -= PositionRenameEditor;
            edit.Grid.RemoveHandler(ScrollViewer.ScrollChangedEvent, new ScrollChangedEventHandler(RenameScrollChanged));
            edit.Editor.PreviewKeyDown -= RenameKeyDown;
            edit.Editor.LostKeyboardFocus -= RenameLostFocus;
            host.Children.Remove(edit.Overlay);
            if (restoreFocus && edit.Grid.IsVisible) edit.Grid.Focus();
        }

        private sealed record TrialRename(TrialGrid Grid, Canvas Overlay, TextBox Editor,
            FileSystemItem Item, string OldPath, int InitialRow)
        {
            internal int Row { get; set; } = InitialRow;
            internal bool Composing { get; set; }
        }
    }
}
#endif

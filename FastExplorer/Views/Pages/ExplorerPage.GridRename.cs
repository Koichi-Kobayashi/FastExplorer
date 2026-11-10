using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Threading;
using Chappy.Wpf.Controls.Util;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;

namespace FastExplorer.Views.Pages;

public partial class ExplorerPage
{
    private Task? _pendingGridRename;
    private bool _gridRenameContextMenuPending;

    private Task CommitDataGridRenameAsync() => _pendingGridRename ??= CompleteDataGridRenameAsync();

    private async Task CompleteDataGridRenameAsync()
    {
        var item = _renamingItem;
        var tab = _renamingTab;
        var editor = _renameTextBox;
        var grid = VirtualTreeUtil.FindAncestor<DataGrid>(_renamingDataGridRow);
        if (item == null || tab == null || editor == null || grid == null) return;
        var context = grid.DataContext;
        var oldPath = _originalFullPath ?? item.FullPath;
        var oldName = _originalItemName ?? item.Name;
        var name = editor.Text.Trim();
        // Only an editor which owned focus may restore it. Clicking elsewhere
        // (including the other pane) must keep the user's new focus destination.
        bool restoreFocus = editor.IsKeyboardFocusWithin;
        _isCommittingRename = true;
        editor.IsReadOnly = true;
        CancelDelayedRename();
        tab.ViewModel.BeginRename();
        LogRenameInputState("GridCommit:begin");
        bool editorClosed = false;
        void CloseEditor()
        {
            if (editorClosed) return;
            editorClosed = true;
            // The modal can move focus and commit the binding group. Discard the
            // draft before it opens; the captured name remains available for Retry.
            editor.SetCurrentValue(TextBox.TextProperty, oldName);
            if (restoreFocus && editor.IsKeyboardFocusWithin) Keyboard.Focus(grid);
            grid.CancelEdit(DataGridEditingUnit.Cell);
            grid.CancelEdit(DataGridEditingUnit.Row);
        }

        try
        {
            FileSystemService.RenameResult? result = null;
            if (!string.IsNullOrWhiteSpace(name) && name != oldName)
            {
                var service = (FileSystemService)App.Services.GetService(typeof(FileSystemService))!;
                result = await RenameFeedback.RunAsync(service, oldPath, name, Window.GetWindow(this), CloseEditor);
                LogRenameInputState(result.Success ? "GridCommit:filesystem-success" : "GridCommit:filesystem-failure");
            }

            // Name uses an Explicit binding: discard the edit transaction without
            // ever publishing an unconfirmed path/name to the collection view.
            // Remove keyboard focus from the editor BEFORE its visual is removed.
            // Otherwise WPF queues its orphan-focus recovery to the Window, which
            // can override the new row focus after the transaction has completed.
            CloseEditor();
            bool sameContext = ReferenceEquals(context, grid.DataContext) && tab.ViewModel.Items.Contains(item);
            if (result?.Success == true)
            {
                (App.Services.GetService(typeof(UndoRedoService)) as UndoRedoService)?.AddOperation(result.History!);
                var newPath = Path.Combine(Path.GetDirectoryName(oldPath)!, name);
                if (sameContext) item = tab.ViewModel.UpdateRenamedItem(oldPath, newPath, result.Size) ?? item;
                if (item.IsDirectory) ViewModel.UpdateTabPathsAfterRename(oldPath, newPath, tab);
            }
            else if (sameContext)
            {
                // A new item must also assume its sorted position on unchanged
                // Enter/Escape. Refresh only after the view edit has closed.
                tab.ViewModel.RefreshItemView();
            }
            if (sameContext && !_gridRenameContextMenuPending && restoreFocus &&
                (grid.IsKeyboardFocusWithin || Keyboard.FocusedElement is null or Window))
            {
                grid.ScrollIntoView(item);
                // Refresh invalidates virtualized containers. WPF queues keyboard
                // focus reevaluation at Input priority when the editor/row is
                // removed. Run after that callback and binding/layout, otherwise
                // it overrides the new cell focus with Window focus.
                await Dispatcher.InvokeAsync(() =>
                {
                    if (!ReferenceEquals(context, grid.DataContext) || !grid.Items.Contains(item) ||
                        _gridRenameContextMenuPending ||
                        !(grid.IsKeyboardFocusWithin || Keyboard.FocusedElement is null or Window)) return;
                    grid.UpdateLayout();
                    RestoreRenameItemFocus(grid, item);
                }, DispatcherPriority.ContextIdle);
            }
            EndRename(success: result?.Success == true, endGridEdit: false);
            LogRenameInputState("GridCommit:reconciled");
        }
        catch (Exception error)
        {
            CloseEditor();
            EndRename(endGridEdit: false);
            await ShowRenameErrorMessageAsync(LocalizationHelper.GetString("RenameFailedWithError", new object[] { error.Message }));
        }
        finally
        {
            tab.ViewModel.EndRename();
            _isCommittingRename = false;
        }
    }

    // Capture item identity, column semantics and screen position BEFORE closing
    // the editor. A sorted/virtualized row is not a stable context-menu target.
    private bool TryCommitGridRenameRightClick(MouseButtonEventArgs e)
    {
        if (e.ChangedButton != MouseButton.Right || _renamingDataGridRow == null ||
            (!_isRenaming && !_isCommittingRename)) return false;
        var source = e.OriginalSource as DependencyObject;
        var row = VirtualTreeUtil.FindAncestor<DataGridRow>(source);
        var grid = VirtualTreeUtil.FindAncestor<DataGrid>(source);
        var window = Window.GetWindow(this);
        if (grid == null || row?.Item is not FileSystemItem item || window == null || IsRightEmptyArea(grid, e)) return false;
        int column = GetClickedDataGridColumnDisplayIndex(e, grid);
        var tab = GetTabForDataGrid(grid);
        if (tab == null) return false;
        var point = window.PointToScreen(e.GetPosition(window));
        e.Handled = true;
        _previewMouseRightButtonDownHandled = true;
        _clickedOnEmptyColumnArea = false;
        _gridRenameContextMenuPending = true;
        _ = CompleteGridRenameRightClickAsync(grid, tab, item, column, window, point);
        return true;
    }

    private async Task CompleteGridRenameRightClickAsync(DataGrid grid, ExplorerTab tab,
        FileSystemItem item, int column, Window window, Point point)
    {
        // Covers the commit; ShowFile/FolderContextMenu takes its own lease
        // before this one is released, keeping the target stable through Closed.
        using var refreshLease = tab.ViewModel.DeferItemsViewRefresh();
        try
        {
            await CommitDataGridRenameAsync();
            // Do not reuse a row container after Refresh or navigation.
            if (!grid.IsLoaded || !ReferenceEquals(grid.DataContext, tab) || !tab.ViewModel.Items.Contains(item)) return;
            _isShowingContextMenu = true;
            if (column >= 1)
            {
                tab.ViewModel.SelectedItem = null;
                ShowFolderContextMenu(tab.ViewModel.CurrentPath, window, point, tab, null, grid);
            }
            else
            {
                SelectItemForContextMenu(grid.SelectedItems, item, tab);
                ShowFileContextMenu(item.FullPath, window, point, grid, tab);
            }
        }
        finally
        {
            _gridRenameContextMenuPending = false;
        }
    }
}

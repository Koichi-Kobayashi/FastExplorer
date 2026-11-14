using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Threading;
using Chappy.Wpf.Controls.Behaviors;
using Chappy.Wpf.Controls.Util;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;

namespace FastExplorer.Views.Pages;

public partial class ExplorerPage
{
    private Task? _pendingGridRename;
    private (DataGrid Grid, List<Key> Keys, DispatcherOperation Close)? _renameHandoffArrows;

    private bool QueueRenameHandoffArrow(KeyEventArgs e)
    {
        if (_renameHandoffArrows is not { } handoff || e.Handled || Keyboard.Modifiers != ModifierKeys.None ||
            e.Key is not (Key.Up or Key.Down)) return false;
        if (!handoff.Grid.IsKeyboardFocusWithin &&
            !ReferenceEquals(Keyboard.FocusedElement, Window.GetWindow(handoff.Grid))) return false;
        handoff.Keys.Add(e.Key);
        if (handoff.Close.Status == DispatcherOperationStatus.Pending)
            handoff.Close.Priority = DispatcherPriority.Input;
        return true;
    }

    private Task CommitDataGridRenameAsync(bool itemClick = false) =>
        _pendingGridRename ??= CompleteDataGridRenameAsync(itemClick);

    private async Task StartGridRenameAfterCommitAsync(DataGrid grid, FileSystemItem item, Task pending)
    {
        var context = grid.DataContext;
        int inputRevision = _pasteInputRevision;
        await pending;
        await Dispatcher.Yield(DispatcherPriority.ContextIdle);
        if (inputRevision == _pasteInputRevision && ReferenceEquals(context, grid.DataContext) &&
            grid.IsVisible && grid.IsKeyboardFocusWithin && ReferenceEquals(grid.SelectedItem, item))
            StartRename(grid, item);
    }

    private async Task CompleteDataGridRenameAsync(bool itemClick)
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
        bool nameChanged = !string.IsNullOrWhiteSpace(name) && name != oldName;
        // Only an editor which owned focus may restore it. Clicking elsewhere
        // (including the other pane) must keep the user's new focus destination.
        bool restoreFocus = !itemClick && editor.IsKeyboardFocusWithin;
        _isCommittingRename = true;
        CancelDelayedRename();
        tab.ViewModel.BeginRename();
        // Refresh must capture the clicked row after the model leaves rename
        // mode, when the list can preserve selection and keyboard focus again.
        using var clickRefreshLease = itemClick ? tab.ViewModel.DeferItemsViewRefresh() : null;
        LogRenameInputState("GridCommit:begin");
        async Task CloseEditorAsync()
        {
            if (editor.IsKeyboardFocusWithin && (restoreFocus || itemClick))
            {
                Keyboard.Focus(grid);
                // Give text services a turn to finish the keyboard-focus handoff
                // while the editor still has a presentation source.
                if (!itemClick)
                {
                    // Allow the IME to finish its handoff. If the user starts
                    // navigating, promote completion so the arrows can run.
                    var close = Dispatcher.InvokeAsync(() => { }, DispatcherPriority.Background);
                    _renameHandoffArrows = (grid, [], close);
                    await close;
                }
            }
            grid.CancelEdit(DataGridEditingUnit.Cell);
            grid.CancelEdit(DataGridEditingUnit.Row);
            _isRenaming = false;
            ResumeFileDragAfterRename();
            ResumeFileSearchAfterRename();
        }

        try
        {
            // Leave the editor before starting asynchronous I/O so subsequent
            // input reaches the list even while the filesystem result is pending.
            await CloseEditorAsync();
            if (nameChanged) item.SetPendingRenameName(name);
            var arrows = _renameHandoffArrows;
            _renameHandoffArrows = null;
            if (arrows is { Keys.Count: > 0 } handoff && grid.IsVisible && ReferenceEquals(context, grid.DataContext) &&
                (grid.IsKeyboardFocusWithin || ReferenceEquals(Keyboard.FocusedElement, Window.GetWindow(grid))))
            {
                tab.ViewModel.RecordFileListArrowInput();
                FileListDirectionalNavigation.ApplyQueuedArrows(grid, item, handoff.Keys);
            }
            else if (restoreFocus && grid.IsKeyboardFocusWithin &&
                (Keyboard.FocusedElement == grid || ReferenceEquals(grid.CurrentCell.Item, item)))
            {
                FileListDirectionalNavigation.FocusItem(grid, item);
            }
            if (itemClick)
            {
                // Let the original click select/focus its row before any sort or
                // refresh replaces the containers on the mouse event route.
                await Dispatcher.Yield(DispatcherPriority.Input);
            }

            FileSystemService.RenameResult? result = null;
            if (nameChanged)
            {
                var service = (FileSystemService)App.Services.GetService(typeof(FileSystemService))!;
                result = await RenameFeedback.RunAsync(service, oldPath, name, Window.GetWindow(this),
                    beforeFirstError: () => item.SetPendingRenameName(null));
                LogRenameInputState(result.Success ? "GridCommit:filesystem-success" : "GridCommit:filesystem-failure");
            }

            bool sameContext = ReferenceEquals(context, grid.DataContext) && tab.ViewModel.Items.Contains(item);
            bool movedCursor = grid.CurrentCell.Item is FileSystemItem current && !ReferenceEquals(current, item);
            var cursorBeforeUpdate = grid.CurrentCell.Item as FileSystemItem ?? item;
            bool listOwnedFocus = grid.IsKeyboardFocusWithin;
            bool preserveContainers = tab.ViewModel.CanRepositionRenameWithoutReset;
            // The editor is closed and the worker has returned. Any collection
            // reset now belongs to the normal list refresh, with its current
            // cursor and input revision, even if it was triggered by a rename.
            tab.ViewModel.EndRename();
            if (result?.Success == true)
            {
                (App.Services.GetService(typeof(UndoRedoService)) as UndoRedoService)?.AddOperation(result.History!);
                var newPath = Path.Combine(Path.GetDirectoryName(oldPath)!, name);
                if (sameContext)
                    item = tab.ViewModel.UpdateRenamedItem(oldPath, newPath, result.Size, preserveContainers,
                        keepRowPosition: preserveContainers && movedCursor) ?? item;
                if (item.IsDirectory) ViewModel.UpdateTabPathsAfterRename(oldPath, newPath, tab);
            }
            if (result?.Success == true && sameContext && preserveContainers && listOwnedFocus && grid.IsVisible &&
                ReferenceEquals(context, grid.DataContext) && grid.Items.Contains(cursorBeforeUpdate) &&
                (grid.IsKeyboardFocusWithin || Keyboard.FocusedElement is null ||
                    ReferenceEquals(Keyboard.FocusedElement, Window.GetWindow(grid))) &&
                !ReferenceEquals(VirtualTreeUtil.FindAncestor<DataGridRow>(
                    Keyboard.FocusedElement as DependencyObject)?.Item, cursorBeforeUpdate))
            {
                // A Move can recycle the focused cell even without a view reset.
                // Reattach to the captured item before the next arrow reaches WPF.
                FileListDirectionalNavigation.FocusItem(grid, cursorBeforeUpdate);
            }

            EndRename(success: result?.Success == true, endGridEdit: false);
            LogRenameInputState("GridCommit:reconciled");
        }
        catch (Exception error)
        {
            item.SetPendingRenameName(null);
            EndRename(endGridEdit: false);
            await ShowRenameErrorMessageAsync(LocalizationHelper.GetString("RenameFailedWithError", new object[] { error.Message }));
        }
        finally
        {
            _renameHandoffArrows = null;
            item.SetPendingRenameName(null);
            tab.ViewModel.EndRename();
            _isCommittingRename = false;
        }
    }

    private bool TryCommitGridRenameOnItemClick(MouseButtonEventArgs e)
    {
        if (e.Handled || e.ChangedButton != MouseButton.Left || !_isRenaming || _isCommittingRename ||
            _renamingDataGridRow == null || e.OriginalSource is not DependencyObject source ||
            BoxSelectionHitTest.IsInteractiveSource(source))
            return false;

        var item = VirtualTreeUtil.FindAncestor<DataGridRow>(source)?.Item as FileSystemItem ??
            VirtualTreeUtil.FindAncestor<ListViewItem>(source)?.Content as FileSystemItem;
        if (item == null || ReferenceEquals(item, _renamingItem)) return false;

        _suppressDelayedRenameOnMouseUp = true;
        _ = CommitDataGridRenameAsync(itemClick: true);
        return true;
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
        _ = CompleteGridRenameRightClickAsync(grid, tab, item, column, window, point);
        return true;
    }

    private async Task CompleteGridRenameRightClickAsync(DataGrid grid, ExplorerTab tab,
        FileSystemItem item, int column, Window window, Point point)
    {
        // Covers the commit; ShowFile/FolderContextMenu takes its own lease
        // before this one is released, keeping the target stable through Closed.
        using var refreshLease = tab.ViewModel.DeferItemsViewRefresh();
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
}

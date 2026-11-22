using System.Runtime.CompilerServices;
using System.Collections.Specialized;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using FastExplorer.Models;

namespace FastExplorer.Helpers;

// Keep the operation cursor separate from selection and recycled containers.
// A temporary move of keyboard focus to the grid must not discard this identity.
internal static class FileListDirectionalNavigation
{
    private sealed class State
    {
        internal FileSystemItem? Item;
        internal string? Path;
        internal object? Context;
        internal int Revision;
        internal int? RemovedIndex;
        internal FileSystemItem? RemovedSelection;
        internal FileSystemItem? RangeAnchor;
        internal FileSystemItem? RangeEnd;
        internal bool UpdatingRange;
        internal bool RangeSelectionChanged;
    }
    private static readonly ConditionalWeakTable<ItemsControl, State> States = new();

    internal static void Track(ItemsControl list, SelectionChangedEventArgs change)
    {
        var state = GetState(list);
        if (state.UpdatingRange) state.RangeSelectionChanged = true;
        else state.RangeAnchor = null;
        // The VM can clear selection before DataGrid sees the Remove notification.
        // Keep that identity until the view supplies its removed display index,
        // including when Ctrl navigation left the cursor on a surviving row.
        if (list.DataContext is ExplorerTab tab)
            foreach (var removed in change.RemovedItems.OfType<FileSystemItem>())
                if (!tab.ViewModel.Items.Contains(removed)) state.RemovedSelection = removed;
    }

    private static State GetState(ItemsControl list) => States.GetValue(list, owner =>
    {
        var state = new State();
        Remember(owner, state, ((Selector)owner).SelectedItem as FileSystemItem);
        owner.AddHandler(UIElement.GotKeyboardFocusEvent, new KeyboardFocusChangedEventHandler((_, _) =>
        {
            if (FocusedItem(owner) is not { } item || !owner.Items.Contains(item)) return;
            Remember(owner, state, item);
            state.Revision++; // A later keyboard move supersedes a pending sort/mouse restore.
        }), true);
        ((INotifyCollectionChanged)owner.Items).CollectionChanged += (_, change) =>
        {
            if (change.Action == NotifyCollectionChangedAction.Reset) state.RangeAnchor = null;
            if (!ReferenceEquals(state.Context, owner.DataContext)) { Remember(owner, state, null); return; }
            if (change.Action == NotifyCollectionChangedAction.Reset && owner.Items.Count == 0 &&
                owner.DataContext is ExplorerTab emptyTab && emptyTab.ViewModel.Items.Count == 0)
            {
                Remember(owner, state, null);
                ++state.Revision;
                if (owner is DataGrid empty) empty.CurrentCell = default;
                return;
            }
            if (change.Action == NotifyCollectionChangedAction.Remove)
            {
                if ((state.RemovedSelection != null && change.OldItems!.Contains(state.RemovedSelection)) ||
                    (state.Item != null && change.OldItems!.Contains(state.Item) &&
                    owner.DataContext is ExplorerTab tab && !tab.ViewModel.Items.Contains(state.Item)))
                {
                    state.RemovedIndex = change.OldStartingIndex;
                    state.Item = null;
                    state.Path = null; // Never resolve a deleted recycle entry by its original path.
                    ++state.Revision;
                }
                else if (state.RemovedIndex is int index && change.OldStartingIndex < index)
                    state.RemovedIndex = Math.Max(change.OldStartingIndex, index - change.OldItems!.Count);
            }
            if (state.RemovedIndex == null) return;
            // Collection notification runs inside DataGrid's own removal handling.
            // Wait until selection/currency and recycled containers have settled.
            // The preview key path below also repairs synchronously if input wins.
            owner.Dispatcher.BeginInvoke(DispatcherPriority.Input, new Action(() => RepairRemoval(owner, state)));
        };
        return state;
    });

    private static void Remember(ItemsControl list, State state, FileSystemItem? item)
    {
        if (!ReferenceEquals(state.Context, list.DataContext)) state.RangeAnchor = null;
        state.Item = item;
        state.Path = item?.FullPath;
        state.Context = list.DataContext;
        state.RemovedIndex = null;
        state.RemovedSelection = null;
    }

    private static FileSystemItem? VisibleItem(ItemsControl list, string? path) => path == null ? null :
        list.Items.OfType<FileSystemItem>().Where(i => string.Equals(i.FullPath, path, StringComparison.OrdinalIgnoreCase))
            .Take(2).ToArray() is { Length: 1 } matches ? matches[0] : null;

    private static void RepairRemoval(ItemsControl list, State state)
    {
        if (state.RemovedIndex is not int index) return;
        if (!ReferenceEquals(state.Context, list.DataContext)) { Remember(list, state, null); return; }
        var selector = (Selector)list;
        var selected = selector.SelectedItem as FileSystemItem;
        var item = selected != null && list.Items.Contains(selected) ? selected :
            list.Items.Count > 0 ? list.Items[Math.Clamp(index, 0, list.Items.Count - 1)] as FileSystemItem : null;
        Remember(list, state, item);
        ++state.Revision; // Invalidate pending mouse/sort restores for the deleted row.
        if (item == null)
        {
            if (list is DataGrid empty) empty.CurrentCell = default;
            return;
        }
        if (selected == null || !list.Items.Contains(selected)) selector.SelectedItem = item;
        bool editing = Keyboard.FocusedElement is TextBoxBase or PasswordBox or ComboBox;
        // Setting CurrentCell can itself focus a cell when an editor is inside
        // the grid. Leave that edit's currency alone until list input resumes.
        if (!(list.IsKeyboardFocusWithin && editing) && list is DataGrid grid && Column(grid) is { } column)
            grid.CurrentCell = new DataGridCellInfo(item, column);
        // Currency may be updated in an inactive pane; physical focus must stay
        // with the user, including editors and modal dialogs.
        if (list.IsLoaded && list.IsVisible && list.IsKeyboardFocusWithin &&
            !editing) FocusItem(list, item);
    }

    private static FileSystemItem? Cursor(ItemsControl list, State state)
    {
        if (!ReferenceEquals(state.Context, list.DataContext)) Remember(list, state, null);
        var focused = FocusedItem(list);
        if (focused != null && list.Items.Contains(focused)) return focused;
        if (state.Item != null && list.Items.Contains(state.Item) &&
            string.Equals(state.Item.FullPath, state.Path, StringComparison.OrdinalIgnoreCase)) return state.Item;
        if (VisibleItem(list, state.Path) is { } remembered) return remembered;
        // CurrentCell is an explicitly established cell. ICollectionView.CurrentItem,
        // in contrast, may point at the first item even before any user operation.
        if (list is DataGrid grid && grid.CurrentCell.Item is FileSystemItem current && list.Items.Contains(current)) return current;
        return ((Selector)list).SelectedItem is FileSystemItem selected && list.Items.Contains(selected) ? selected : null;
    }

    private static DependencyObject? Parent(DependencyObject element) => element is Visual
        ? VisualTreeHelper.GetParent(element) : LogicalTreeHelper.GetParent(element);

    private static FileSystemItem? FocusedItem(ItemsControl list)
    {
        for (var element = Keyboard.FocusedElement as DependencyObject; element != null && element != list; element = Parent(element))
        {
            if (element is DataGridRow row && ItemsControl.ItemsControlFromItemContainer(row) == list) return row.Item as FileSystemItem;
            if (element is ListViewItem item && ItemsControl.ItemsControlFromItemContainer(item) == list) return item.Content as FileSystemItem;
        }
        return null;
    }

    internal static void PrepareMouse(ItemsControl list, bool header, FileSystemItem? pressedItem = null)
    {
        var state = GetState(list);
        state.RangeAnchor = null;
        Remember(list, state, pressedItem != null && list.Items.Contains(pressedItem) ? pressedItem : Cursor(list, state));
        int revision = ++state.Revision;
        if (header || pressedItem == null) return;
        var path = state.Path;
        var pressed = state.Item;
        // Rectangle selection consumes non-name cell presses before the native
        // cell handler. Restore only its cursor after that handler has run.
        list.Dispatcher.BeginInvoke(DispatcherPriority.Input, new Action(() =>
        {
            if (revision != state.Revision || !list.IsLoaded || !list.IsVisible || !list.IsKeyboardFocusWithin ||
                FocusedItem(list) != null || Keyboard.FocusedElement is TextBoxBase or PasswordBox or ComboBox) return;
            if ((pressed != null && list.Items.Contains(pressed) ? pressed : VisibleItem(list, path)) is { } item) FocusItem(list, item);
        }));
    }

    internal static Action CaptureSort(ItemsControl list)
    {
        var state = GetState(list);
        Remember(list, state, Cursor(list, state));
        var path = state.Path;
        var captured = state.Item;
        int revision = ++state.Revision;
        return () =>
        {
            if (revision != state.Revision || !list.IsLoaded || !list.IsVisible || !list.IsKeyboardFocusWithin) return;
            if (Keyboard.FocusedElement is TextBoxBase or PasswordBox or ComboBox) return;
            var item = captured != null && list.Items.Contains(captured) ? captured : VisibleItem(list, path);
            if (item != null) FocusItem(list, item);
        };
    }

    internal static bool HandleFocusedList(DependencyObject scope, Key key, ModifierKeys modifiers, KeyEventArgs? input = null,
        Action<Selector>? selectionChanged = null)
    {
        if (key is not (Key.Up or Key.Down) || (modifiers & ModifierKeys.Alt) != 0) return false;
        ItemsControl? list = null;
        for (var element = Keyboard.FocusedElement as DependencyObject; element != null; element = Parent(element))
        {
            if (element is TextBoxBase or PasswordBox or ComboBox or MenuItem) return false;
            if (element == scope)
            {
                if (list == null) return false;
                FolderSortStateBehavior.InvalidateRestore(list);
                if (modifiers == ModifierKeys.Shift && ExtendSelection(list, key, selectionChanged)) return true;
                GetState(list).RangeAnchor = null;
                if (input != null && modifiers == ModifierKeys.None && list is DataGrid grid &&
                    MoveGridCursor(grid, key))
                    return true;
                var originalFocus = Keyboard.FocusedElement;
                if (StartWithoutCursor(list, key, modifiers)) return true;
                // Changing focus during preview does not change the original key
                // route. Deliver the first arrow to the restored cell exactly once.
                if (input != null && !ReferenceEquals(originalFocus, Keyboard.FocusedElement) && Keyboard.FocusedElement is UIElement target)
                {
                    target.RaiseEvent(new KeyEventArgs(input.KeyboardDevice, input.InputSource, input.Timestamp, key)
                        { RoutedEvent = Keyboard.KeyDownEvent });
                    return true;
                }
                return false;
            }
            if (list == null && element is DataGrid or ListView && ((ItemsControl)element).DataContext is ExplorerTab)
                list = (ItemsControl)element;
        }
        return false;
    }

    internal static bool RecoverFromWindow(ItemsControl list, KeyEventArgs e, Action<Selector>? selectionChanged = null)
    {
        if (e.Key is not (Key.Up or Key.Down) || (Keyboard.Modifiers & ModifierKeys.Alt) != 0 ||
            Keyboard.FocusedElement is not Window window || Window.GetWindow(list) != window || !list.IsVisible) return false;
        // This key's preview route never reaches the list.
        FolderSortStateBehavior.InvalidateRestore(list);
        if (Keyboard.Modifiers == ModifierKeys.Shift && ExtendSelection(list, e.Key, selectionChanged)) return true;
        GetState(list).RangeAnchor = null;
        if (Keyboard.Modifiers == ModifierKeys.None && list is DataGrid grid && MoveGridCursor(grid, e.Key))
            return true;
        Keyboard.Focus(list);
        if (!StartWithoutCursor(list, e.Key, Keyboard.Modifiers) && Keyboard.FocusedElement is UIElement target && target != list)
        {
            // The original key route starts at Window and cannot reach the cell
            // restored above. Deliver its bubbling phase to WPF's normal handler.
            target.RaiseEvent(new KeyEventArgs(e.KeyboardDevice, PresentationSource.FromVisual(list)!, e.Timestamp, e.Key)
                { RoutedEvent = Keyboard.KeyDownEvent });
        }
        return true;
    }

    internal static bool IsUpdatingRange(Selector list) =>
        States.TryGetValue(list, out var state) && state.UpdatingRange;

    private static bool ExtendSelection(ItemsControl list, Key key, Action<Selector>? selectionChanged)
    {
        var selected = list switch
        {
            DataGrid { SelectionMode: DataGridSelectionMode.Extended } grid => grid.SelectedItems,
            ListView { SelectionMode: SelectionMode.Extended } view => view.SelectedItems,
            _ => null
        };
        if (selected == null) return false;
        var state = GetState(list);
        ++state.Revision;
        RepairRemoval(list, state);
        if (list.Items.Count == 0) return true;

        var selector = (Selector)list;
        var cursor = FocusedItem(list);
        if (cursor == null || !list.Items.Contains(cursor))
        {
            // After focus leaves the row, an explicitly selected item takes
            // precedence over an old mouse cursor in an unrelated row.
            cursor = Cursor(list, state);
            if (selected.Count > 0 && !selected.Contains(cursor))
                cursor = selector.SelectedItem as FileSystemItem;
        }

        int cursorIndex = cursor == null ? -1 : list.Items.IndexOf(cursor);
        int anchorIndex = state.RangeAnchor != null && ReferenceEquals(cursor, state.RangeEnd)
            ? list.Items.IndexOf(state.RangeAnchor)
            : -1;
        int targetIndex = cursorIndex < 0
            ? (key == Key.Up ? list.Items.Count - 1 : 0)
            : NextRangeIndex(list, cursorIndex, key);
        if (anchorIndex < 0) anchorIndex = cursorIndex < 0 ? targetIndex : cursorIndex;
        if (list.Items[anchorIndex] is not FileSystemItem anchor || list.Items[targetIndex] is not FileSystemItem target)
            return false;

        state.UpdatingRange = true;
        state.RangeSelectionChanged = false;
        try
        {
            // Establish currency and focus before updating the selected rows.
            FocusItem(list, target);
            var desired = new HashSet<object>();
            for (int i = Math.Min(anchorIndex, targetIndex); i <= Math.Max(anchorIndex, targetIndex); i++)
                desired.Add(list.Items[i]);
            foreach (var item in selected.Cast<object>().ToArray())
                if (!desired.Remove(item)) selected.Remove(item);
            foreach (var item in desired) selected.Add(item);
            state.RangeAnchor = anchor;
            state.RangeEnd = target;
        }
        finally
        {
            state.UpdatingRange = false;
            if (state.RangeSelectionChanged) selectionChanged?.Invoke(selector);
        }
        return true;
    }

    private static int NextRangeIndex(ItemsControl list, int index, Key key)
    {
        if (list is ListView view)
        {
            if (view.ItemContainerGenerator.ContainerFromIndex(index) == null)
            {
                view.ScrollIntoView(list.Items[index]);
                view.UpdateLayout();
            }
            if (view.ItemContainerGenerator.ContainerFromIndex(index) is ListViewItem item && Parent(item) is WrapPanel)
            {
                var direction = key == Key.Up ? FocusNavigationDirection.Up : FocusNavigationDirection.Down;
                for (var next = item.PredictFocus(direction); next != null && next != view; next = Parent(next))
                    if (next is ListViewItem adjacent && ItemsControl.ItemsControlFromItemContainer(adjacent) == view)
                    {
                        int adjacentIndex = view.ItemContainerGenerator.IndexFromContainer(adjacent);
                        if (adjacentIndex >= 0) return adjacentIndex;
                        break;
                    }
                return index;
            }
        }
        return Math.Clamp(index + (key == Key.Down ? 1 : -1), 0, list.Items.Count - 1);
    }

    internal static bool MoveGridCursor(DataGrid grid, Key key, FileSystemItem? origin = null)
    {
        var state = GetState(grid);
        RepairRemoval(grid, state);
        if (grid.Items.Count == 0) return true;
        var cursor = origin != null && grid.Items.Contains(origin) ? origin : Cursor(grid, state);
        int index = cursor == null
            ? (key == Key.Down ? 0 : grid.Items.Count - 1)
            : Math.Clamp(grid.Items.IndexOf(cursor) + (key == Key.Down ? 1 : -1), 0, grid.Items.Count - 1);
        if (grid.Items[index] is not FileSystemItem target) return false;
        SelectGridCursor(grid, state, target);
        return true;
    }

    private static void SelectGridCursor(DataGrid grid, State state, object target)
    {
        ++state.Revision;
        FolderSortStateBehavior.InvalidateRestore(grid);
        FocusItem(grid, target);
        if (grid.SelectedItems.Count != 1 || !ReferenceEquals(grid.SelectedItem, target))
        {
            // CurrentCell/focus changes can restore the old WPF selection.
            // Publish the intended selection after establishing the new cell.
            if (!grid.SelectedItems.Contains(target)) grid.SelectedItems.Add(target);
            foreach (var selected in grid.SelectedItems.Cast<object>().ToArray())
                if (!ReferenceEquals(selected, target)) grid.SelectedItems.Remove(selected);
        }
    }

    private static bool StartWithoutCursor(ItemsControl list, Key key, ModifierKeys modifiers)
    {
        var state = GetState(list);
        RepairRemoval(list, state);
        if (FocusedItem(list) is { } current && list.Items.Contains(current)) return false;
        if (list.Items.Count == 0) return true;
        // Sort restoration may still be queued. Re-establish the cell and let
        // DataGrid handle modifiers, range anchors and movement in its own view.
        var previous = Cursor(list, state);
        if (previous != null)
        {
            FocusItem(list, previous);
            return false;
        }
        var target = list.Items[key == Key.Up ? list.Items.Count - 1 : 0];
        if ((modifiers & ModifierKeys.Control) == 0) ((Selector)list).SelectedItem = target;
        FocusItem(list, target);
        return true;
    }

    internal static void FocusItem(ItemsControl list, object item)
    {
        if (!list.Items.Contains(item)) return;
        if (item is FileSystemItem file) Remember(list, GetState(list), file);
        if (list is DataGrid grid)
        {
            var column = Column(grid);
            if (column == null) return;
            grid.CurrentCell = new DataGridCellInfo(item, column);
            DependencyObject? content = column.GetCellContent(item);
            if (content == null)
            {
                grid.ScrollIntoView(item, column);
                grid.UpdateLayout();
                content = column.GetCellContent(item);
            }
            while (content != null && content is not DataGridCell) content = Parent(content);
            if (content is DataGridCell cell) cell.Focus();
        }
        else if (list is ListView view)
        {
            view.ScrollIntoView(item);
            view.UpdateLayout();
            if (view.ItemContainerGenerator.ContainerFromItem(item) is ListViewItem container) container.Focus();
        }
    }

    private static DataGridColumn? Column(DataGrid grid) => grid.CurrentColumn is { Visibility: Visibility.Visible } current ? current :
        grid.Columns.Where(c => c.Visibility == Visibility.Visible).OrderBy(c => c.DisplayIndex).FirstOrDefault();
}

using System.Runtime.CompilerServices;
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
    private sealed class State { internal string? Path; internal int Revision; }
    private static readonly ConditionalWeakTable<ItemsControl, State> States = new();

    private static State GetState(ItemsControl list) => States.GetValue(list, owner =>
    {
        var state = new State();
        owner.AddHandler(UIElement.GotKeyboardFocusEvent, new KeyboardFocusChangedEventHandler((_, _) =>
        {
            if (FocusedItem(owner) is not { } item) return;
            state.Path = item.FullPath;
            state.Revision++; // A later keyboard move supersedes a pending sort/mouse restore.
        }), true);
        return state;
    });

    private static FileSystemItem? VisibleItem(ItemsControl list, string? path) => path == null ? null :
        list.Items.OfType<FileSystemItem>().FirstOrDefault(i => string.Equals(i.FullPath, path, StringComparison.OrdinalIgnoreCase));

    private static FileSystemItem? Cursor(ItemsControl list, State state)
    {
        var focused = FocusedItem(list);
        if (focused != null && list.Items.Contains(focused)) return focused;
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
        state.Path = (pressedItem != null && list.Items.Contains(pressedItem) ? pressedItem : Cursor(list, state))?.FullPath;
        int revision = ++state.Revision;
        if (header || pressedItem == null) return;
        var path = state.Path;
        // Rectangle selection consumes non-name cell presses before the native
        // cell handler. Restore only its cursor after that handler has run.
        list.Dispatcher.BeginInvoke(DispatcherPriority.Input, new Action(() =>
        {
            if (revision != state.Revision || !list.IsLoaded || !list.IsVisible || !list.IsKeyboardFocusWithin ||
                FocusedItem(list) != null || Keyboard.FocusedElement is TextBoxBase or PasswordBox or ComboBox) return;
            if (VisibleItem(list, path) is { } item) FocusItem(list, item);
        }));
    }

    internal static Action CaptureSort(ItemsControl list)
    {
        var state = GetState(list);
        state.Path = Cursor(list, state)?.FullPath;
        var path = state.Path;
        int revision = ++state.Revision;
        return () =>
        {
            if (revision != state.Revision || !list.IsLoaded || !list.IsVisible || !list.IsKeyboardFocusWithin) return;
            if (Keyboard.FocusedElement is TextBoxBase or PasswordBox or ComboBox) return;
            var item = VisibleItem(list, path);
            if (item != null) FocusItem(list, item);
        };
    }

    internal static bool HandleFocusedList(DependencyObject scope, Key key, ModifierKeys modifiers)
    {
        if (key is not (Key.Up or Key.Down) || (modifiers & ModifierKeys.Alt) != 0) return false;
        ItemsControl? list = null;
        for (var element = Keyboard.FocusedElement as DependencyObject; element != null; element = Parent(element))
        {
            if (element is TextBoxBase or PasswordBox or ComboBox or MenuItem) return false;
            if (element == scope) return list != null && StartWithoutCursor(list, key, modifiers);
            if (list == null && element is DataGrid or ListView && ((ItemsControl)element).DataContext is ExplorerTab)
                list = (ItemsControl)element;
        }
        return false;
    }

    internal static bool RecoverFromWindow(ItemsControl list, KeyEventArgs e)
    {
        if (e.Key is not (Key.Up or Key.Down) || (Keyboard.Modifiers & ModifierKeys.Alt) != 0 ||
            Keyboard.FocusedElement is not Window window || Window.GetWindow(list) != window || !list.IsVisible) return false;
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

    private static bool StartWithoutCursor(ItemsControl list, Key key, ModifierKeys modifiers)
    {
        var state = GetState(list);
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
        if (list is DataGrid grid)
        {
            var column = grid.CurrentColumn is { Visibility: Visibility.Visible } current ? current :
                grid.Columns.Where(c => c.Visibility == Visibility.Visible).OrderBy(c => c.DisplayIndex).FirstOrDefault();
            if (column == null) return;
            grid.CurrentCell = new DataGridCellInfo(item, column);
            grid.ScrollIntoView(item, column);
            grid.UpdateLayout();
            DependencyObject? content = column.GetCellContent(item);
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
}

using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using FastExplorer.Models;

namespace FastExplorer.Helpers;

// Selection and CurrentItem can survive a background click. Only a focused
// item container (or the identity captured before a header click) is a cursor.
internal static class FileListDirectionalNavigation
{
    private sealed class State { internal string? Path; internal int Revision; }
    private static readonly ConditionalWeakTable<ItemsControl, State> States = new();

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

    internal static void PrepareMouse(ItemsControl list, bool header)
    {
        var state = States.GetOrCreateValue(list);
        state.Revision++;
        state.Path = header ? FocusedItem(list)?.FullPath ?? state.Path : null;
    }

    internal static Action CaptureSort(ItemsControl list)
    {
        var state = States.GetOrCreateValue(list);
        state.Path = FocusedItem(list)?.FullPath ?? state.Path;
        var path = state.Path;
        int revision = ++state.Revision;
        return () =>
        {
            if (revision != state.Revision || !list.IsLoaded || !list.IsVisible || !list.IsKeyboardFocusWithin) return;
            var item = list.Items.OfType<FileSystemItem>().FirstOrDefault(i => string.Equals(i.FullPath, path, StringComparison.OrdinalIgnoreCase));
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

    private static bool StartWithoutCursor(ItemsControl list, Key key, ModifierKeys modifiers)
    {
        if (FocusedItem(list) is { } current && list.Items.Contains(current)) return false;
        if (list.Items.Count == 0) return true;
        var state = States.GetOrCreateValue(list);
        // Sort restoration may still be queued. Re-establish the cell and let
        // DataGrid handle modifiers, range anchors and movement in its own view.
        var previous = list.Items.OfType<FileSystemItem>().FirstOrDefault(i => state.Path != null &&
            string.Equals(i.FullPath, state.Path, StringComparison.OrdinalIgnoreCase));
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

using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;

namespace FastExplorer.Helpers;

internal static class FileListBoundaryNavigation
{
    private sealed class SelectionState { internal object? Anchor; internal bool Updating; }
    private static readonly ConditionalWeakTable<ItemsControl, SelectionState> States = new();

    internal static bool HandleFocusedList(DependencyObject scope, Key key, ModifierKeys modifiers)
    {
        if (key is not (Key.Home or Key.End)) return false;
        ItemsControl? list = null;
        for (DependencyObject? element = Keyboard.FocusedElement as DependencyObject; element != null;
             element = element is Visual ? VisualTreeHelper.GetParent(element) : LogicalTreeHelper.GetParent(element))
        {
            if (element == scope) return list != null && Handle(list, key, modifiers);
            if (list == null && element is ListView or DataGrid) list = (ItemsControl)element;
        }
        return false;
    }

    internal static bool Handle(ItemsControl control, Key key, ModifierKeys modifiers)
    {
        if (key is not (Key.Home or Key.End) || (modifiers & ModifierKeys.Alt) != 0 || !control.IsKeyboardFocusWithin)
            return false;
        // 編集欄・セル内の入力コントロールには標準の文字カーソル操作を残す。
        for (DependencyObject? element = Keyboard.FocusedElement as DependencyObject; element != null && element != control;
             element = element is Visual ? VisualTreeHelper.GetParent(element) : LogicalTreeHelper.GetParent(element))
            if (element is TextBoxBase or PasswordBox or ComboBox) return false;
        if (control is not ListView && control is not DataGrid) return false;
        if (control.Items.Count == 0) return true;

        var state = States.GetValue(control, owner =>
        {
            var selection = new SelectionState();
            owner.AddHandler(Selector.SelectionChangedEvent, new SelectionChangedEventHandler((_, _) =>
            {
                if (!selection.Updating) selection.Anchor = null;
            }));
            return selection;
        });
        int targetIndex = key == Key.Home ? 0 : control.Items.Count - 1;
        var target = control.Items[targetIndex];
        var selected = control is ListView list ? list.SelectedItems : ((DataGrid)control).SelectedItems;
        var primary = control is ListView listView ? listView.SelectedItem : ((DataGrid)control).CurrentCell.Item;
        if (primary == null || !control.Items.Contains(primary)) primary = ((Selector)control).SelectedItem;
        bool range = (modifiers & ModifierKeys.Shift) != 0 &&
            (control is ListView lv ? lv.SelectionMode == SelectionMode.Extended : ((DataGrid)control).SelectionMode == DataGridSelectionMode.Extended);
        state.Anchor ??= primary ?? target;
        int anchorIndex = control.Items.IndexOf(state.Anchor);
        if (anchorIndex < 0) anchorIndex = targetIndex;
        state.Updating = true;
        try
        {
            selected.Clear();
            if (range)
                for (int i = Math.Min(anchorIndex, targetIndex); i <= Math.Max(anchorIndex, targetIndex); i++) selected.Add(control.Items[i]);
            else { ((Selector)control).SelectedItem = target; state.Anchor = target; }

            if (control is ListView view)
            {
                view.ScrollIntoView(target);
                view.UpdateLayout();
                if (view.ItemContainerGenerator.ContainerFromItem(target) is ListViewItem item) item.Focus();
            }
            else if (control is DataGrid grid)
            {
                var column = grid.CurrentColumn is { Visibility: Visibility.Visible } current ? current :
                    grid.Columns.Where(c => c.Visibility == Visibility.Visible).OrderBy(c => c.DisplayIndex).FirstOrDefault();
                if (column != null) grid.CurrentCell = new DataGridCellInfo(target, column);
                grid.ScrollIntoView(target, column);
                grid.UpdateLayout();
                DependencyObject? cell = column?.GetCellContent(target);
                while (cell != null && cell is not DataGridCell) cell = VisualTreeHelper.GetParent(cell);
                if (cell is DataGridCell realized) realized.Focus();
                else if (grid.ItemContainerGenerator.ContainerFromItem(target) is DataGridRow row) row.Focus();
            }
        }
        finally { state.Updating = false; }
        return true;
    }
}

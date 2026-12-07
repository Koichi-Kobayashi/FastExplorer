using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using FastExplorer.Models;
using FastExplorer.ViewModels.Pages;

namespace FastExplorer.Helpers;

// Dialog closure can leave keyboard focus on Window. Keep the originating list,
// rather than a row/cell that deletion and the watcher may remove.
internal sealed class FileListDialogFocus(FrameworkElement list, ExplorerTab tab, Window owner)
{
    internal Window Owner => owner;

    internal static void RevealFolders(Window owner, ExplorerViewModel model, string[] paths) =>
        RevealItems(owner, model, paths, directoriesOnly: true);

    internal static void RevealItems(Window owner, ExplorerViewModel model, string[] paths, bool directoriesOnly = false, bool focus = true)
    {
        ItemsControl? Find(DependencyObject root)
        {
            if (root is ItemsControl { IsVisible: true, IsLoaded: true, DataContext: ExplorerTab tab } control &&
                control is DataGrid or ListView && ReferenceEquals(tab.ViewModel, model)) return control;
            for (int i = 0; i < VisualTreeHelper.GetChildrenCount(root); i++)
                if (Find(VisualTreeHelper.GetChild(root, i)) is { } match) return match;
            return null;
        }
        if (Find(owner) is not { } list || model.HasPendingSessionEdits) return;
        var items = list.Items.OfType<FileSystemItem>().Where(item => (!directoriesOnly || item.IsDirectory) &&
            paths.Contains(item.FullPath, StringComparer.OrdinalIgnoreCase)).ToArray();
        if (items.Length == 0) return;
        // Supersede a sort/refresh restoration queued before this completion.
        FolderSortStateBehavior.InvalidateRestore(list);
        model.BeginSelectionStatusUpdate();
        try
        {
            if (list is DataGrid grid) grid.ScrollIntoView(items[0]);
            else ((ListView)list).ScrollIntoView(items[0]);
            if (focus && owner.IsActive)
            {
                System.Windows.Input.Keyboard.Focus(list);
                FileListDirectionalNavigation.FocusItem(list, items[0]);
            }
            var selection = list is DataGrid data ? data.SelectedItems : ((ListView)list).SelectedItems;
            selection.Clear();
            foreach (var item in items) selection.Add(item);
            model.SelectedItem = items[0];
        }
        finally { model.EndSelectionStatusUpdate(); }
    }

    internal static FileListDialogFocus? Capture(ExplorerViewModel model)
    {
        for (DependencyObject? element = Keyboard.FocusedElement as DependencyObject; element != null;
             element = element is Visual ? VisualTreeHelper.GetParent(element) : LogicalTreeHelper.GetParent(element))
        {
            if (element is TextBoxBase or PasswordBox or ComboBox) return null;
            if (element is DataGrid or ListView
#if FASTDATAGRID_DETAILS
                or FastDataGrid.FastDataGrid
#endif
               )
            {
                var control = (FrameworkElement)element;
                return control.DataContext is ExplorerTab tab && ReferenceEquals(tab.ViewModel, model) &&
                    Window.GetWindow(control) is { } owner
                    ? new FileListDialogFocus(control, tab, owner) : null;
            }
        }
        return null;
    }

    internal async Task RestoreAsync()
    {
        await owner.Dispatcher.InvokeAsync(() =>
        {
            // Never activate another window, follow a changed tab, or steal from an editor
            // the user has focused while the asynchronous dialog was finishing.
            if (!owner.IsActive || !list.IsLoaded || !list.IsVisible || !list.IsEnabled ||
                !ReferenceEquals(list.DataContext, tab) || Window.GetWindow(list) != owner) return;
            var focused = Keyboard.FocusedElement;
            if (focused != null && !ReferenceEquals(focused, owner) && !list.IsKeyboardFocusWithin) return;
            for (DependencyObject? element = focused as DependencyObject; element != null && element != list;
                 element = element is Visual ? VisualTreeHelper.GetParent(element) : LogicalTreeHelper.GetParent(element))
                if (element is TextBoxBase or PasswordBox or ComboBox) return;
            // Also promote a restored cell to the stable list before deletion removes that row.
            Keyboard.Focus(list);
        }, DispatcherPriority.Input);
    }
}

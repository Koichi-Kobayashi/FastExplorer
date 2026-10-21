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
internal sealed class FileListDialogFocus(ItemsControl list, ExplorerTab tab, Window owner)
{
    internal Window Owner => owner;

    internal static FileListDialogFocus? Capture(ExplorerViewModel model)
    {
        for (DependencyObject? element = Keyboard.FocusedElement as DependencyObject; element != null;
             element = element is Visual ? VisualTreeHelper.GetParent(element) : LogicalTreeHelper.GetParent(element))
        {
            if (element is TextBoxBase or PasswordBox or ComboBox) return null;
            if (element is DataGrid or ListView)
            {
                var control = (ItemsControl)element;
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

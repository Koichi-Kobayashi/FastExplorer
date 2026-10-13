using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;

namespace FastExplorer.Helpers;

internal static class DialogEscape
{
    internal static void Attach(Window window, Action cancel)
    {
        bool composing = false;
        TextCompositionManager.AddPreviewTextInputStartHandler(window, (_, _) => composing = true);
        TextCompositionManager.AddPreviewTextInputHandler(window, (_, _) => composing = false);
        window.PreviewKeyDown += (_, e) =>
        {
            if (e.Key != Key.Escape) return;
            if (composing)
            {
                composing = false;
                return;
            }
            if (HasOpenControl(window) || window.OwnedWindows.Cast<Window>().Any(w => w.IsVisible)) return;
            if (FindDialog(window) is { } dialog)
            {
                dialog.Hide(Wpf.Ui.Controls.ContentDialogResult.None);
                e.Handled = true;
                return;
            }
            e.Handled = true;
            cancel();
        };
    }

    private static bool HasOpenControl(DependencyObject node) => HasOpenControl(node, new HashSet<DependencyObject>());

    private static bool HasOpenControl(DependencyObject node, HashSet<DependencyObject> visited)
    {
        if (!visited.Add(node)) return false;
        if (node is ComboBox { IsDropDownOpen: true } or ContextMenu { IsOpen: true } ||
            node is FrameworkElement { ContextMenu.IsOpen: true }) return true;
        if (node is Popup { IsOpen: true } popup)
        {
            popup.SetCurrentValue(Popup.IsOpenProperty, false);
            return true;
        }
        if (node is Visual)
            for (int i = 0; i < VisualTreeHelper.GetChildrenCount(node); i++)
                if (HasOpenControl(VisualTreeHelper.GetChild(node, i), visited)) return true;
        foreach (var child in LogicalTreeHelper.GetChildren(node).OfType<DependencyObject>())
            if (HasOpenControl(child, visited)) return true;
        return false;
    }

    private static Wpf.Ui.Controls.ContentDialog? FindDialog(DependencyObject node) => FindDialog(node, new HashSet<DependencyObject>());

    private static Wpf.Ui.Controls.ContentDialog? FindDialog(DependencyObject node, HashSet<DependencyObject> visited)
    {
        if (!visited.Add(node)) return null;
        if (node is Wpf.Ui.Controls.ContentDialogHost { Content: Wpf.Ui.Controls.ContentDialog dialog }) return dialog;
        if (node is Visual)
            for (int i = 0; i < VisualTreeHelper.GetChildrenCount(node); i++)
                if (FindDialog(VisualTreeHelper.GetChild(node, i), visited) is { } found) return found;
        foreach (var child in LogicalTreeHelper.GetChildren(node).OfType<DependencyObject>())
            if (FindDialog(child, visited) is { } found) return found;
        return null;
    }
}

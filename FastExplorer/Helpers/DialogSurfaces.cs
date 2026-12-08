using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;

namespace FastExplorer.Helpers;

/// <summary>Application-colour surfaces, shared by window and hosted dialogs.</summary>
internal static class DialogSurfaces
{
    internal static void Attach(Control dialog)
    {
        dialog.Loaded -= OnLoaded;
        dialog.Loaded += OnLoaded;
    }

    private static void OnLoaded(object sender, RoutedEventArgs e)
    {
        var dialog = (Control)sender;
        // Use the stock template's content part to scope the decoration to its
        // own surface grid. Do not touch the content, commands, or focus tree.
        string part = dialog is Wpf.Ui.Controls.MessageBox ? "ContentPresenter" : "PART_ContentScroll";
        if (dialog.Template.FindName(part, dialog) is not FrameworkElement content) return;
        if (VisualTreeHelper.GetParent(content) is not Grid grid) return;
        bool message = dialog is Wpf.Ui.Controls.MessageBox;
        if (!message && VisualTreeHelper.GetParent(grid) is Grid surface) grid = surface;
        foreach (var border in grid.Children.OfType<Border>())
        {
            if (message && Grid.GetRowSpan(border) == 2)
            {
                // The stock overlay spans caption and body; reserve it for the caption.
                Grid.SetRowSpan(border, 1);
                border.SetResourceReference(Border.BackgroundProperty, "TabAndNavigationBackgroundBrush");
                border.SetResourceReference(Border.BorderBrushProperty, "ControlStrokeColorDefaultBrush");
                border.BorderThickness = new Thickness(0, 0, 0, 1);
            }
            else if (Grid.GetRow(border) == (message ? 2 : 1))
            {
                border.SetResourceReference(Border.BackgroundProperty, "FileDetailsHeaderBackgroundBrush");
                border.SetResourceReference(Border.BorderBrushProperty, "ControlStrokeColorDefaultBrush");
            }
            else if (!message && Grid.GetRow(border) == 0)
                border.SetResourceReference(Border.BackgroundProperty, "FileDetailsBackgroundBrush");
        }
    }
}

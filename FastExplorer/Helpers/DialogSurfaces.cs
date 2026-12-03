using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;

namespace FastExplorer.Helpers;

/// <summary>Application-colour surfaces, shared by window and hosted dialogs.</summary>
internal static class DialogSurfaces
{
    internal static void UpdatePalette(ResourceDictionary resources, Color body)
    {
        // Keep the selected hue. A little more separation is needed near black.
        bool dark = 0.299 * body.R + 0.587 * body.G + 0.114 * body.B < 128;
        Color Blend(byte target, double amount) => Color.FromArgb(body.A,
            (byte)Math.Round(body.R + (target - body.R) * amount),
            (byte)Math.Round(body.G + (target - body.G) * amount),
            (byte)Math.Round(body.B + (target - body.B) * amount));
        void Set(string key, Color color)
        {
            var brush = new SolidColorBrush(color);
            brush.Freeze();
            resources[key] = brush;
        }
        Set("DialogTitleBarBackgroundBrush", Blend(0, dark ? 0.25 : 0.08));
        Set("DialogFooterBackgroundBrush", Blend(dark ? (byte)255 : (byte)0, dark ? 0.035 : 0.03));
    }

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
                // メッセージボックスのボタン領域には一覧のヘッダー色を使い、本文と区別する。
                border.SetResourceReference(Border.BackgroundProperty, message ? "FileDetailsHeaderBackgroundBrush" : "DialogFooterBackgroundBrush");
                border.SetResourceReference(Border.BorderBrushProperty, "ControlStrokeColorDefaultBrush");
            }
            else if (!message && Grid.GetRow(border) == 0)
                border.SetResourceReference(Border.BackgroundProperty, "ApplicationBackgroundBrush");
        }
    }
}

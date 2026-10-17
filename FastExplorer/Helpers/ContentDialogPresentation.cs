using System.Windows.Controls;
using System.Windows.Media;
using Wpf.Ui.Controls;

namespace FastExplorer.Helpers;

internal static class ContentDialogPresentation
{
    internal static Task<ContentDialogResult> ShowThemedAsync(this ContentDialog dialog)
    {
        ApplyTheme(dialog);
        dialog.SetResourceReference(Control.BackgroundProperty, "ApplicationBackgroundBrush");
        dialog.SetResourceReference(Control.ForegroundProperty, "TextFillColorPrimaryBrush");
        // Keep the selected application colour visible behind the error text.
        dialog.Resources["ContentDialogTopOverlay"] = Brushes.Transparent;
        return dialog.ShowAsync();
    }

    internal static void ApplyTheme(ContentDialog dialog)
    {
        // Settings are blocked while this modal picker is open. Resolve the
        // current theme at each opening and keep the overrides local to it.
        void Map(string source, params string[] targets)
        {
            if (dialog.TryFindResource(source) is not Brush brush) return;
            foreach (var target in targets) dialog.Resources[target] = brush;
        }

        Map("ApplicationBackgroundBrush", "ContentDialogTopOverlay");
        Map("ControlFillColorDefaultBrush", "ContentDialogBackground", "ButtonBackground", "CheckBoxBackground");
        Map("ControlFillColorSecondaryBrush", "ButtonBackgroundPointerOver", "ButtonBackgroundPressed",
            "CheckBoxCheckBackgroundFillUncheckedPointerOver", "CheckBoxCheckBackgroundFillUncheckedPressed");
        Map("ControlStrokeColorDefaultBrush", "ContentDialogBorderBrush", "ContentDialogSeparatorBorderBrush",
            "ControlElevationBorderBrush", "ButtonBorderBrushPressed", "CheckBoxBorderBrush", "CheckBoxCheckBorderBrush");
        Map("TextFillColorPrimaryBrush", "ContentDialogForeground", "ButtonForeground", "ButtonForegroundPressed", "CheckBoxForeground");

        // Accent controls keep their accent fill; their text/checkmark must
        // contrast with that fill rather than the custom dialog background.
        void AccentForeground(string background, params string[] targets)
        {
            if (dialog.TryFindResource(background) is not SolidColorBrush brush) return;
            var color = brush.Color;
            var foreground = 0.299 * color.R + 0.587 * color.G + 0.114 * color.B >= 128 ? Brushes.Black : Brushes.White;
            foreach (var target in targets) dialog.Resources[target] = foreground;
        }
        AccentForeground("AccentButtonBackground", "AccentButtonForeground", "AccentButtonForegroundPointerOver");
        AccentForeground("AccentButtonBackgroundPressed", "AccentButtonForegroundPressed");
        AccentForeground("CheckBoxCheckBackgroundFillChecked", "CheckBoxCheckGlyphForeground");
    }
}

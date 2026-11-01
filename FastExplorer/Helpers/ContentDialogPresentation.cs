using System.Windows.Controls;
using Wpf.Ui.Controls;

namespace FastExplorer.Helpers;

internal static class ContentDialogPresentation
{
    internal static Task<ContentDialogResult> ShowThemedAsync(this ContentDialog dialog)
    {
        ApplyTheme(dialog);
        return dialog.ShowAsync();
    }

    internal static void ApplyTheme(ContentDialog dialog)
    {
        // Leave buttons and checkboxes on WPF-UI's live theme resources.
        // Copying brushes into dialog.Resources freezes the theme at opening.
        dialog.SetResourceReference(Control.BackgroundProperty, "ApplicationBackgroundBrush");
        dialog.SetResourceReference(Control.ForegroundProperty, "TextFillColorPrimaryBrush");
        DialogSurfaces.Attach(dialog);
    }
}

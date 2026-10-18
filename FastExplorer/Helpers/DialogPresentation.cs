using System.Windows;

namespace FastExplorer.Helpers;

internal static class DialogPresentation
{
    internal static Window? ActiveOwner() => Application.Current?.Windows.Cast<Window>()
        .FirstOrDefault(window => window.IsActive) ?? Application.Current?.MainWindow;

    internal static void Initialize(Window dialog)
    {
        dialog.Owner = ActiveOwner();
        dialog.WindowStartupLocation = WindowStartupLocation.CenterOwner;
        // WPF resolves application resources for windows automatically. Copying
        // them here would shadow subsequent colour/theme changes with a snapshot.
        ApplyColours();
        // FluentWindow's native backdrop initialization can replace Background
        // with the library default after the constructor has finished.
        dialog.SourceInitialized += (_, _) => ApplyColours();

        void ApplyColours()
        {
            dialog.SetResourceReference(Window.BackgroundProperty, "ApplicationBackgroundBrush");
            dialog.SetResourceReference(Window.ForegroundProperty, "TextFillColorPrimaryBrush");
        }
    }

}

using System.Windows;
using Wpf.Ui.Appearance;

namespace FastExplorer.Helpers;

internal static class DialogPresentation
{
    internal static Window? ActiveOwner() => Application.Current?.Windows.Cast<Window>()
        .FirstOrDefault(window => window.IsActive) ?? Application.Current?.MainWindow;

    internal static void Initialize(Window dialog)
    {
        dialog.Owner = ActiveOwner();
        dialog.WindowStartupLocation = WindowStartupLocation.CenterOwner;
        ApplicationThemeManager.Apply(dialog);
    }

}

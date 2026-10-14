using System.Windows;
using System.Windows.Media;
using MessageBox = Wpf.Ui.Controls.MessageBox;
using MessageBoxResult = Wpf.Ui.Controls.MessageBoxResult;

namespace FastExplorer.Helpers;

internal static class MessageBoxPresentation
{
    internal static Task<MessageBoxResult> ShowCenteredAsync(this MessageBox messageBox)
    {
        // Center on the originating application window, including nested editors.
        var owner = messageBox.Owner ?? DialogPresentation.ActiveOwner();
        while (owner?.Owner is { } parent) owner = parent;
        messageBox.Owner = owner;
        messageBox.WindowStartupLocation = owner is null
            ? WindowStartupLocation.CenterScreen : WindowStartupLocation.CenterOwner;
        // Resolve the application's live resources instead of copying a theme snapshot.
        // The stock top overlay would otherwise cover the selected application colour.
        messageBox.SetResourceReference(Window.BackgroundProperty, "ApplicationBackgroundBrush");
        messageBox.SetResourceReference(Window.ForegroundProperty, "TextFillColorPrimaryBrush");
        messageBox.Resources["MessageBoxTopOverlay"] = Brushes.Transparent;
        return messageBox.ShowDialogAsync();
    }
}

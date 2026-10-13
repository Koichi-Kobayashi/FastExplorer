using System.Windows;
using Wpf.Ui.Appearance;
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
        messageBox.WindowStartupLocation = WindowStartupLocation.CenterOwner;
        ApplicationThemeManager.Apply(messageBox);
        return messageBox.ShowDialogAsync();
    }
}

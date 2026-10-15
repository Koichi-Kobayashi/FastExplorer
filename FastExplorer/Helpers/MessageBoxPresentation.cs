using System.Windows;
using System.Windows.Media;
using MessageBox = Wpf.Ui.Controls.MessageBox;
using MessageBoxResult = Wpf.Ui.Controls.MessageBoxResult;

namespace FastExplorer.Helpers;

internal static class MessageBoxPresentation
{
    internal static Task<MessageBoxResult> ShowCenteredAsync(this MessageBox messageBox)
    {
        messageBox.Title = ResolveTitle(messageBox.Title);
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

    internal static string ResolveTitle(string? title)
    {
        var application = LocalizationHelper.GetString("ApplicationTitle", "Fast Explorer");
        if (string.IsNullOrWhiteSpace(title)) return application;
        // Only exact generic titles are branded. Specific and already branded titles
        // pass through unchanged, even if they contain a generic word such as Error.
        // Legacy callers supply Japanese defaults when a RESW entry is missing.
        foreach (var (key, fallback, legacy) in new[]
        {
            ("Information", "Information", "情報"), ("Confirmation", "Confirmation", "確認"),
            ("Warning", "Warning", "警告"), ("Error", "Error", "エラー"),
            ("UpdateAvailableTitle", "Update Available", "更新のお知らせ")
        })
        {
            var label = LocalizationHelper.GetString(key, fallback);
            if (title == label || title == key || title == fallback || title == legacy)
                return application + " - " + label;
        }
        return title;
    }
}

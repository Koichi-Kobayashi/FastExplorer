using System.Windows;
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
        return ShowAsync(messageBox, owner);
    }

    internal static Task<MessageBoxResult> ShowCenteredOnOwnerAsync(this MessageBox messageBox, Window? owner)
    {
        // A window can close while its update check is in flight.
        if (owner is { IsVisible: false })
            return Task.FromResult(MessageBoxResult.None);

        // The Wpf.Ui constructor sets Topmost; modal ownership provides the stacking here.
        messageBox.Topmost = false;
        return ShowAsync(messageBox, owner);
    }

    private static Task<MessageBoxResult> ShowAsync(MessageBox messageBox, Window? owner)
    {
        messageBox.Title = ResolveTitle(messageBox.Title);
        messageBox.Owner = owner;
        messageBox.WindowStartupLocation = owner is null
            ? WindowStartupLocation.CenterScreen : WindowStartupLocation.CenterOwner;
        // Resolve the application's live resources instead of copying a theme snapshot.
        messageBox.SetResourceReference(Window.BackgroundProperty, "ApplicationBackgroundBrush");
        messageBox.SetResourceReference(Window.ForegroundProperty, "TextFillColorPrimaryBrush");
        DialogSurfaces.Attach(messageBox);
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

using System.Windows;
using FastExplorer.Services;
using MessageBox = Wpf.Ui.Controls.MessageBox;
using MessageBoxButton = Wpf.Ui.Controls.MessageBoxButton;
using MessageBoxResult = Wpf.Ui.Controls.MessageBoxResult;

namespace FastExplorer.Helpers;

internal static class RenameFeedback
{
    internal static async Task<FileSystemService.RenameResult> RunAsync(FileSystemService service,
        string source, string newName, Window? owner, Action? beforeFirstError = null)
    {
        var result = await service.RenameItemWithHistoryAsync(source, newName);
        if (!result.Success) beforeFirstError?.Invoke();
        while (!result.Success)
        {
            var retry = result.Retry;
            var choice = await ShowAsync(owner, result.Error ?? LocalizationHelper.GetString("RenameFailed"), retry != null);
            if (retry == null || choice != MessageBoxResult.Primary) break;
            result = await retry();
        }
        return result;
    }

    internal static Task<MessageBoxResult> ShowAsync(Window? owner, string message, bool canRetry = false)
    {
        var dialog = new MessageBox
        {
            Title = LocalizationHelper.GetString("RenameTitle", "名前の変更"),
            Content = message,
            PrimaryButtonText = canRetry ? LocalizationHelper.GetString("RenameRetry") : string.Empty,
            IsPrimaryButtonEnabled = canRetry,
            CloseButtonText = canRetry ? LocalizationHelper.GetString("Cancel") : "OK",
            DefaultFocusedButton = MessageBoxButton.Close,
            Owner = owner
        };
        return dialog.ShowCenteredAsync();
    }
}

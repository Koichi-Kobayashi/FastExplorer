using Wpf.Ui.Controls;
using MessageBox = Wpf.Ui.Controls.MessageBox;
using MessageBoxResult = Wpf.Ui.Controls.MessageBoxResult;
using MessageBoxButton = Wpf.Ui.Controls.MessageBoxButton;

namespace FastExplorer.Helpers;

internal static class OverwriteConfirmation
{
    internal static void Configure(MessageBox dialog)
    {
        dialog.PrimaryButtonText = LocalizationHelper.GetString("Yes", "はい");
        dialog.SecondaryButtonText = LocalizationHelper.GetString("YesToAll", "すべて『はい』");
        dialog.CloseButtonText = LocalizationHelper.GetString("No", "いいえ");
        dialog.DefaultFocusedButton = MessageBoxButton.Close;
    }

    internal static void Configure(ContentDialog dialog)
    {
        dialog.PrimaryButtonText = LocalizationHelper.GetString("Yes", "はい");
        dialog.SecondaryButtonText = LocalizationHelper.GetString("YesToAll", "すべて『はい』");
        dialog.CloseButtonText = LocalizationHelper.GetString("No", "いいえ");
        dialog.DefaultButton = ContentDialogButton.Close;
    }

    // 閉じるボタンとウィンドウ終了はどちらもNoneになるため、許可には使わない。
    internal static string GetDecision(MessageBoxResult result) => result switch
    {
        MessageBoxResult.Primary => "Yes",
        MessageBoxResult.Secondary => "YesToAll",
        _ => "No"
    };

    internal static string GetDecision(ContentDialogResult result) => result switch
    {
        ContentDialogResult.Primary => "Yes",
        ContentDialogResult.Secondary => "YesToAll",
        _ => "No"
    };
}

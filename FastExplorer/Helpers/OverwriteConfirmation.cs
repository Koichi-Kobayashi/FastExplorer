using Wpf.Ui.Controls;
using MessageBox = Wpf.Ui.Controls.MessageBox;
using MessageBoxResult = Wpf.Ui.Controls.MessageBoxResult;
using MessageBoxButton = Wpf.Ui.Controls.MessageBoxButton;
using System.Windows.Input;

namespace FastExplorer.Helpers;

internal static class OverwriteConfirmation
{
    internal static void Configure(MessageBox dialog)
    {
        dialog.PrimaryButtonText = LocalizationHelper.GetString("Yes", "はい");
        dialog.SecondaryButtonText = LocalizationHelper.GetString("YesToAll", "すべて『はい』");
        dialog.CloseButtonText = LocalizationHelper.GetString("No", "いいえ");
        dialog.DefaultFocusedButton = MessageBoxButton.Close;
        if (dialog is OverwriteMessageBox)
            dialog.Content = WithCancel(dialog.Content, () => ((System.Windows.Window)dialog).Close());
    }

    internal static void Configure(ContentDialog dialog)
    {
        dialog.PrimaryButtonText = LocalizationHelper.GetString("Yes", "はい");
        dialog.SecondaryButtonText = LocalizationHelper.GetString("YesToAll", "すべて『はい』");
        dialog.CloseButtonText = LocalizationHelper.GetString("No", "いいえ");
        dialog.DefaultButton = ContentDialogButton.Close;
        if (dialog is OverwriteContentDialog)
            dialog.Content = WithCancel(dialog.Content, () => dialog.Hide());
    }

    private static System.Windows.Controls.StackPanel WithCancel(object content, Action cancel)
    {
        var panel = new System.Windows.Controls.StackPanel();
        panel.Children.Add(new System.Windows.Controls.ContentPresenter { Content = content });
        var button = new System.Windows.Controls.Button
        {
            Content = LocalizationHelper.GetString("Cancel", "キャンセル"),
            HorizontalAlignment = System.Windows.HorizontalAlignment.Right,
            Margin = new System.Windows.Thickness(0, 12, 0, 0),
            Padding = new System.Windows.Thickness(12, 4, 12, 4)
        };
        button.Click += (_, _) => cancel();
        panel.Children.Add(button);
        return panel;
    }

    // None alone never means Skip. Only an explicit No button can choose Skip.
    internal static string GetDecision(OverwriteMessageBox dialog, MessageBoxResult result)
        => dialog.Skipped ? "No" : GetDecision(result);

    internal static string GetDecision(OverwriteContentDialog dialog, ContentDialogResult result)
        => dialog.Skipped ? "No" : GetDecision(result);

    internal static string GetDecision(MessageBoxResult result) => result switch
    {
        MessageBoxResult.Primary => "Yes",
        MessageBoxResult.Secondary => "YesToAll",
        _ => "Cancel"
    };

    internal static string GetDecision(ContentDialogResult result) => result switch
    {
        ContentDialogResult.Primary => "Yes",
        ContentDialogResult.Secondary => "YesToAll",
        _ => "Cancel"
    };
}

internal sealed class OverwriteMessageBox : MessageBox
{
    public OverwriteMessageBox() => SetResourceReference(StyleProperty, typeof(MessageBox));
    internal bool Skipped { get; private set; }
    protected override void OnButtonClick(MessageBoxButton button)
    {
        Skipped = button == MessageBoxButton.Close;
        base.OnButtonClick(button);
    }
    protected override void OnPreviewKeyDown(KeyEventArgs e)
    {
        if (e.Key == Key.Escape)
        {
            e.Handled = true;
            Skipped = false;
            ((System.Windows.Window)this).Close();
            return;
        }
        base.OnPreviewKeyDown(e);
    }
}

internal sealed class OverwriteContentDialog : ContentDialog
{
    internal OverwriteContentDialog(ContentDialogHost host) : base(host)
        => SetResourceReference(StyleProperty, typeof(ContentDialog));
    internal bool Skipped { get; private set; }
    protected override void OnButtonClick(ContentDialogButton button)
    {
        Skipped = button == ContentDialogButton.Close;
        base.OnButtonClick(button);
    }
    protected override void OnPreviewKeyDown(KeyEventArgs e)
    {
        if (e.Key == Key.Escape)
        {
            e.Handled = true;
            Skipped = false;
            Hide();
            return;
        }
        base.OnPreviewKeyDown(e);
    }
}

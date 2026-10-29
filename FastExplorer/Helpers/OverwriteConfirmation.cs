using System.Windows;
using System.Windows.Input;
using FastExplorer.Services;
using Wpf.Ui.Controls;
using MessageBox = Wpf.Ui.Controls.MessageBox;
using MessageBoxButton = Wpf.Ui.Controls.MessageBoxButton;

namespace FastExplorer.Helpers;

internal static class OverwriteConfirmation
{
    internal static string Title => LocalizationHelper.GetString("ConflictTitle", "ファイルの置換またはスキップ");

    internal static void Configure(OverwriteContentDialog dialog, ConflictPrompt prompt)
    {
        dialog.Title = Title;
        dialog.PrimaryButtonText = dialog.SecondaryButtonText = string.Empty;
        dialog.CloseButtonText = LocalizationHelper.GetString("Cancel", "キャンセル");
        dialog.DefaultButton = ContentDialogButton.Close;
        dialog.DialogMaxWidth = Math.Max(280, Math.Min(800, (Application.Current?.MainWindow?.ActualWidth ?? 900) - 80));
        dialog.DialogMaxHeight = Math.Max(180, (Application.Current?.MainWindow?.ActualHeight ?? 800) - 80);
        dialog.Resolution = new ConflictResolutionView(prompt, answer => { dialog.Decision = answer; dialog.Hide(); });
        dialog.Resolution.MaxWidth = Math.Max(220, dialog.DialogMaxWidth - 80);
        dialog.Content = new System.Windows.Controls.ScrollViewer { Content = dialog.Resolution,
            MaxHeight = Math.Max(100, dialog.DialogMaxHeight - 160),
            VerticalScrollBarVisibility = System.Windows.Controls.ScrollBarVisibility.Auto,
            HorizontalScrollBarVisibility = System.Windows.Controls.ScrollBarVisibility.Disabled };
    }

    internal static void Configure(OverwriteMessageBox dialog, ConflictPrompt prompt)
    {
        dialog.Title = Title;
        dialog.PrimaryButtonText = dialog.SecondaryButtonText = string.Empty;
        dialog.CloseButtonText = LocalizationHelper.GetString("Cancel", "キャンセル");
        dialog.DefaultFocusedButton = MessageBoxButton.Close;
        dialog.MaxWidth = Math.Max(320, Math.Min(850, SystemParameters.WorkArea.Width - 80));
        dialog.MaxHeight = Math.Max(240, SystemParameters.WorkArea.Height - 80);
        dialog.Resolution = new ConflictResolutionView(prompt, answer => { dialog.Decision = answer; ((Window)dialog).Close(); });
        dialog.Resolution.MaxWidth = dialog.MaxWidth - 100;
        dialog.Content = new System.Windows.Controls.ScrollViewer { Content = dialog.Resolution,
            MaxHeight = Math.Max(100, dialog.MaxHeight - 180),
            VerticalScrollBarVisibility = System.Windows.Controls.ScrollBarVisibility.Auto,
            HorizontalScrollBarVisibility = System.Windows.Controls.ScrollBarVisibility.Disabled };
    }
}

// Only this root confirmation cancels the transfer. Escape in the comparison returns to its parent view.
internal sealed class OverwriteMessageBox : MessageBox
{
    public OverwriteMessageBox() => SetResourceReference(StyleProperty, typeof(MessageBox));
    internal string Decision { get; set; } = "Cancel";
    internal ConflictResolutionView? Resolution { get; set; }
    protected override void OnClosed(EventArgs e) { Resolution?.StopLoading(); base.OnClosed(e); }
    protected override void OnPreviewKeyDown(KeyEventArgs e)
    {
        if (e.Key == Key.Escape)
        {
            e.Handled = true;
            if (Resolution?.GoBack() != true) ((Window)this).Close();
            return;
        }
        base.OnPreviewKeyDown(e);
    }
}

internal sealed class OverwriteContentDialog : ContentDialog
{
    internal OverwriteContentDialog(ContentDialogHost host) : base(host)
        => SetResourceReference(StyleProperty, typeof(ContentDialog));
    internal string Decision { get; set; } = "Cancel";
    internal ConflictResolutionView? Resolution { get; set; }
    protected override void OnClosed(ContentDialogResult result) { Resolution?.StopLoading(); base.OnClosed(result); }
    protected override void SetInitialFocus()
    {
        if (GetTemplateChild("CloseButton") is System.Windows.Controls.Button cancel) cancel.Focus();
        else base.SetInitialFocus();
    }
    protected override void OnPreviewKeyDown(KeyEventArgs e)
    {
        if (e.Key == Key.Escape)
        {
            e.Handled = true;
            if (Resolution?.GoBack() != true) Hide();
            return;
        }
        base.OnPreviewKeyDown(e);
    }
}

using System.Windows;
using System.Windows.Input;
using FastExplorer.Services;
using MessageBox = Wpf.Ui.Controls.MessageBox;
using MessageBoxButton = Wpf.Ui.Controls.MessageBoxButton;

namespace FastExplorer.Helpers;

internal sealed class PermanentDeleteConfirmation : MessageBox
{
    internal PermanentDeleteConfirmation(DeleteTarget.Selection[] selection)
    {
        SetResourceReference(StyleProperty, typeof(MessageBox));
        var kind = selection.Length != 1 ? "Multiple" : selection[0].IsDirectory ? "Folder" : "File";
        Title = LocalizationHelper.GetString("ShiftDeleteTitle" + kind);
        Content = LocalizationHelper.GetString("ShiftDeleteMessage" + kind,
            new object[] { selection.Length == 1 ? (object)selection[0].Name : selection.Length }) +
            "\n\n" + LocalizationHelper.GetString("ShiftDeleteWarning");
        PrimaryButtonText = LocalizationHelper.GetString("Yes");
        CloseButtonText = LocalizationHelper.GetString("No");
        DefaultFocusedButton = MessageBoxButton.Close;
    }

    public override void OnApplyTemplate()
    {
        base.OnApplyTemplate();
        if (GetTemplateChild("PART_MessageBoxPrimaryButton") is System.Windows.Controls.Button yes)
            yes.IsDefault = false;
        if (GetTemplateChild("PART_MessageBoxCloseButton") is System.Windows.Controls.Button no)
            no.IsDefault = true;
    }

    protected override void OnPreviewKeyDown(KeyEventArgs e)
    {
        if (e.Key == Key.Escape)
        {
            e.Handled = true;
            ((Window)this).Close();
            return;
        }
        base.OnPreviewKeyDown(e);
    }
}

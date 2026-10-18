using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Threading;
using FastExplorer.Helpers;
using FastExplorer.ViewModels.Pages;
using Wpf.Ui.Controls;

namespace FastExplorer.Views.Windows;

public partial class FileSortDialog : FluentWindow
{
    private readonly FileSortDialogViewModel _viewModel;

    public FileSortDialog(FileSortDialogViewModel viewModel)
    {
        InitializeComponent();
        _viewModel = viewModel;
        DataContext = viewModel;
        DialogPresentation.Initialize(this);
        DialogEscape.Attach(this, () => DialogResult = false);
        Loaded += (_, _) => Dispatcher.BeginInvoke(DispatcherPriority.Input, new Action(() =>
        {
            if (!IsVisible) return;
            if (FolderList.SelectedIndex < 0 && FolderList.Items.Count > 0) FolderList.SelectedIndex = 0;
            FolderList.UpdateLayout();
            var target = FolderList.ItemContainerGenerator.ContainerFromItem(FolderList.SelectedItem) as ListBoxItem;
            Keyboard.Focus((IInputElement?)target ?? FolderList);
        }));
    }

    private void Move_Click(object sender, RoutedEventArgs e)
    {
        if (_viewModel.SelectedFolder != null) DialogResult = true;
    }
}

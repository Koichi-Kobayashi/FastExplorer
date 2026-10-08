using System.Windows.Controls;
using FastExplorer.ViewModels.Pages;

namespace FastExplorer.Views.Pages.SettingsPage;

public partial class ContextCommandPicker : UserControl
{
    public ContextCommandPicker(ContextCommandPickerViewModel viewModel)
    {
        InitializeComponent();
        DataContext = viewModel;
    }
}

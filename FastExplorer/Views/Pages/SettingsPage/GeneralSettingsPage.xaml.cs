using System.Windows.Controls;
using FastExplorer.ViewModels.Pages;

namespace FastExplorer.Views.Pages.SettingsPage;

public partial class GeneralSettingsPage : UserControl
{
    public SettingsViewModel ViewModel { get; }
    public GeneralSettingsPage(SettingsViewModel viewModel)
    {
        ViewModel = viewModel;
        DataContext = this;
        InitializeComponent();
    }
}
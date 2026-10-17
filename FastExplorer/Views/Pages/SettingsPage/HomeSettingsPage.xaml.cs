using System.Windows.Controls;
using FastExplorer.ViewModels.Pages;

namespace FastExplorer.Views.Pages.SettingsPage;

public partial class HomeSettingsPage : UserControl
{
    public SettingsViewModel ViewModel { get; }
    public HomeSettingsPage(SettingsViewModel viewModel)
    {
        ViewModel = viewModel;
        DataContext = this;
        InitializeComponent();
    }
}
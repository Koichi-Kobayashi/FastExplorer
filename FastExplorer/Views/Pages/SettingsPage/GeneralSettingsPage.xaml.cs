using System.Windows;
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
        Loaded += async (_, _) =>
        {
            _owner = Window.GetWindow(this);
            if (_owner != null) _owner.Activated += Activated;
            await ViewModel.RefreshStartupAsync();
        };
        Unloaded += (_, _) =>
        {
            if (_owner != null) _owner.Activated -= Activated;
            _owner = null;
        };
    }

    private Window? _owner;
    private async void Activated(object? sender, EventArgs e) => await ViewModel.RefreshStartupAsync();

    private async void StartupClicked(object sender, RoutedEventArgs e)
    {
        await ViewModel.RefreshStartupAsync(StartupToggle.IsChecked == true);
    }
}
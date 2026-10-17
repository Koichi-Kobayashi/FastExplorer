namespace FastExplorer.ViewModels.Pages;

public partial class SettingsViewModel
{
    public bool KeepRunningInBackground
    {
        get => _windowSettingsService.GetSettings().KeepRunningInBackground;
        set => _windowSettingsService.SetKeepRunningInBackground(value);
    }
}

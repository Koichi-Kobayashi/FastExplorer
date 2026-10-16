using FastExplorer.Models;

namespace FastExplorer.ViewModels.Pages;

public partial class SettingsViewModel
{
    public BackgroundTabRefreshMode BackgroundTabRefreshMode
    {
        get => _windowSettingsService.GetSettings().BackgroundTabRefreshMode;
        set => _windowSettingsService.SetBackgroundTabRefreshMode(value);
    }

    public int BackgroundTabRefreshThreshold
    {
        get => _windowSettingsService.GetSettings().BackgroundTabRefreshThreshold;
        set => _windowSettingsService.SetBackgroundTabRefreshThreshold(value);
    }

    public bool IsBackgroundTabThresholdEnabled => BackgroundTabRefreshMode == BackgroundTabRefreshMode.WhenManyTabs;
}

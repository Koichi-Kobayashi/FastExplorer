using FastExplorer.Helpers;
using FastExplorer.Services;
using Windows.ApplicationModel;

namespace FastExplorer.ViewModels.Pages;

public partial class SettingsViewModel
{
    private readonly SemaphoreSlim _startupLock = new(1);
    private StartupTaskState? _startupState;
    private bool _startupBusy;
    internal Func<bool, bool?, Task<StartupTaskState?>> StartupAccess { get; set; } = SignInStartup.SyncAsync;

    public bool KeepRunningInBackground
    {
        get => _windowSettingsService.GetSettings().KeepRunningInBackground;
        set => _windowSettingsService.SetKeepRunningInBackground(value);
    }

    public bool StartupEnabled => _startupState is StartupTaskState.Enabled or StartupTaskState.EnabledByPolicy;
    public bool CanChangeStartup => !_startupBusy && KeepRunningInBackground &&
        _startupState is StartupTaskState.Disabled or StartupTaskState.Enabled;

    public string StartupDescription
    {
        get
        {
            var help = _startupState switch
            {
                StartupTaskState.DisabledByUser => "StartupWindows",
                StartupTaskState.EnabledByPolicy or StartupTaskState.DisabledByPolicy => "StartupPolicy",
                null when !_startupBusy => "StartupUnavailable",
                _ => null
            };
            return LocalizationHelper.GetString("StartupDescription") +
                (help == null ? "" : Environment.NewLine + LocalizationHelper.GetString(help));
        }
    }

    internal async Task RefreshStartupAsync(bool? request = null)
    {
        // Preserve an explicit disable even if the parent is immediately turned on again.
        var resident = KeepRunningInBackground;
        await _startupLock.WaitAsync();
        try
        {
            _startupBusy = true;
            OnPropertyChanged(nameof(CanChangeStartup));
            _startupState = await StartupAccess(resident && KeepRunningInBackground, request);
        }
        finally
        {
            _startupBusy = false;
            _startupLock.Release();
            OnPropertyChanged(nameof(StartupEnabled));
            OnPropertyChanged(nameof(CanChangeStartup));
            OnPropertyChanged(nameof(StartupDescription));
        }
    }
}

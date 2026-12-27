using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;
using FastExplorer.Views.Windows;
using System.Windows;

namespace FastExplorer;

public partial class App
{
    internal ResidentWindowService? Resident { get; private set; }

    internal bool WaitingForFirstShow { get; set; }
    private IDisposable? _prewarmLease;

    private async void ShowPrewarmed(MainWindow window, WindowSettingsService settings, string? path)
    {
        try
        {
            // Acknowledge the exclusive claim before doing first-layout work.
            await System.Windows.Threading.Dispatcher.Yield(System.Windows.Threading.DispatcherPriority.Normal);
            if (Dispatcher.HasShutdownStarted || Resident == null) return;
            _prewarmLease?.Dispose();
            _prewarmLease = null;
            settings.ReloadBeforeFirstShow();
            WaitingForFirstShow = false;
            _startupPath = path?.Trim().Trim('"');
            StartupDirectoryPrefetch.Shared.Prepare(settings.GetSettings(), _startupPath, false);
            await window.ShowInitialPageAsync(typeof(ExplorerPage));
            window.Activate();
            _restartCheckpoint?.Start();
            StartVisibleWork(_resumeTicket != null);
        }
        catch (Exception ex)
        {
            TryLogUnhandledException("ShowPrewarmed", ex);
            Shutdown();
        }
    }

    private void InitializeResident()
    {
        if (MainWindow is not MainWindow window) return;
        window.ContentRendered += Ready;
        void Ready(object? sender, EventArgs e)
        {
            if (!window.IsVisible || WaitingForFirstShow) return;
            window.ContentRendered -= Ready;
            StandbyLease.Ready();
        }
        var settings = (WindowSettingsService)Services.GetService(typeof(WindowSettingsService))!;
        ExplorerPageViewModel Page() => (ExplorerPageViewModel)Services.GetService(typeof(ExplorerPageViewModel))!;
        Resident = new ResidentWindowService(window, settings, paused => Page().SetWindowSuspended(paused), path => NavigateResident(window, Page(), path),
            describeWindow: () => WaitingForFirstShow ? new ResidentTraySummary("Fast Explorer", "", 0, false) : ResidentTraySummary.From(Page()));
    }

    private static async void NavigateResident(MainWindow window, ExplorerPageViewModel page, string path)
    {
        try
        {
            window.Navigate(typeof(ExplorerPage));
            await page.OpenResidentPathAsync(path);
        }
        catch { /* 一覧の通常のナビゲーションがエラーを通知する。常駐の受信処理は継続する。 */ }
    }

    internal void PrepareForExit() => Resident?.PrepareForExit();
}

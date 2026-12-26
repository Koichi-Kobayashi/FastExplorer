using System.IO;
using System.Text.Json;
using System.Windows;
using System.Windows.Interop;
using System.Windows.Threading;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Windows;
using Microsoft.Extensions.Logging;

namespace FastExplorer;

public partial class App
{
    private StoreRestartSession? _storeRestart;
    private StoreRestartSession? _resumeTicket;
    private HwndSource? _restartSource;
    private DispatcherTimer? _restartCheckpoint;
    private bool _systemEndPending, _systemEndConfirmed;
    private bool _restartWasResident;
    private bool _storeRestartRequired;
    private bool _restartActivationRejected;
    private int _restartActivePane;
    private static readonly JsonSerializerOptions RestartJsonOptions = new(WindowSettingsService.ReadOptions);

    private bool InitializeStoreRestart(string[] args, ref WindowSettings? settings)
    {
        bool resuming = args.Length > 0 && args[0] == StoreRestartSession.Argument;
        _storeRestartRequired = StoreAutoUpdater.IsPackaged() || resuming;
        if (!_storeRestartRequired) return true;
        try
        {
            if (resuming && args.Length != 2) throw new ArgumentException("Invalid Store restart arguments.");
            string directory = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "FastExplorer", "restart");
            if (resuming)
            {
                _resumeTicket = new StoreRestartSession(directory, args[1]);
                var snapshot = _resumeTicket.Read();
                settings = JsonSerializer.Deserialize<WindowSettings>(snapshot.SettingsJson, RestartJsonOptions)
                    ?? throw new InvalidDataException("Restart settings are empty.");
                WaitingForFirstShow = snapshot.Prewarmed;
                if (WaitingForFirstShow) settings = LoadStartupSettings();
                _restartWasResident = snapshot.WasResident && !WaitingForFirstShow;
                _restartActivePane = snapshot.ActivePane;
            }
            // Rotate the token on every launch. Replaying a consumed activation cannot
            // restore a newer session, even after the restarted process exits.
            _storeRestart = new StoreRestartSession(directory);
            RegisterStoreRestart();
            return true;
        }
        catch (Exception ex)
        {
            LogRestartFailure(ex, "Initializing Store restart failed (invalid, consumed, or already active ticket).");
            _storeRestart?.Dispose();
            _resumeTicket?.Dispose();
            _storeRestart = null;
            // Do not open an extra default window for a duplicate/failed restart activation.
            return !resuming;
        }
    }

    internal bool RegisterStoreRestart()
    {
        if (_storeRestart == null) return !_storeRestartRequired;
        try
        {
            int result = _storeRestart.Register();
            if (result < 0) System.Runtime.InteropServices.Marshal.ThrowExceptionForHR(result);
            return true;
        }
        catch (Exception ex) { LogRestartFailure(ex, "RegisterApplicationRestart failed."); return false; }
    }

    internal bool SaveStoreRestartSession()
    {
        if (_storeRestart == null) return !_storeRestartRequired;
        try
        {
            if (MainWindow is not MainWindow window) throw new InvalidOperationException("Explorer window is unavailable.");
            var service = (WindowSettingsService)Services.GetService(typeof(WindowSettingsService))!;
            if (WaitingForFirstShow)
            {
                _storeRestart.Save(new("{}", true, Prewarmed: true));
                return true;
            }
            // Clone: checkpointing must not mutate shared preferences or write another window's session.
            var settings = JsonSerializer.Deserialize<WindowSettings>(
                JsonSerializer.Serialize(service.GetSettings(), RestartJsonOptions), RestartJsonOptions)!;
            var page = (ExplorerPageViewModel)Services.GetService(typeof(ExplorerPageViewModel))!;
            page.SaveTabSession(settings);
            settings.IsSplitPaneEnabled = page.IsSplitPaneEnabled;
            window.CaptureRestartPlacement(settings);
            _storeRestart.Save(new(JsonSerializer.Serialize(settings, RestartJsonOptions), Resident?.IsResident == true, page.ActivePane));
            return true;
        }
        catch (Exception ex) { LogRestartFailure(ex, "Saving Store restart session failed; previous checkpoint retained."); return false; }
    }

    internal bool CanEndForStoreUpdate()
    {
        var history = Services.GetService(typeof(UndoRedoService)) as UndoRedoService;
        if (history?.IsExecuting == true || BackgroundFileWork.IsRunning) return false;
        if (!WaitingForFirstShow && Services.GetService(typeof(ExplorerPageViewModel)) is ExplorerPageViewModel page &&
            page.Tabs.Concat(page.LeftPaneTabs).Concat(page.RightPaneTabs).Any(t => t.ViewModel.HasPendingSessionEdits))
            return false;
        // The settings window can own an update explicitly requested by its user.
        // Other dialogs still veto an external update; a progress owner has already
        // committed its focused input when its update button was invoked.
        var updateOwners = Windows.OfType<Helpers.StoreUpdateProgressDialog>().Where(w => w.IsVisible)
            .Select(w => w.Owner).ToHashSet();
        return !Windows.OfType<Window>().Any(w => w != MainWindow && w.IsVisible &&
            w is not Helpers.StoreUpdateProgressDialog && !updateOwners.Contains(w));
    }

    private void AttachStoreRestart()
    {
        if (_storeRestart == null || MainWindow == null) return;
        _restartSource = HwndSource.FromHwnd(new WindowInteropHelper(MainWindow).EnsureHandle());
        // A separate hook stays active while the shell context menu temporarily disables MainWindow's hook.
        _restartSource?.AddHook(StoreRestartMessage);
        _restartCheckpoint = new DispatcherTimer(TimeSpan.FromSeconds(15), DispatcherPriority.ApplicationIdle,
            (_, _) => { if (!_systemEndConfirmed) SaveStoreRestartSession(); }, Dispatcher);
        if (WaitingForFirstShow) _restartCheckpoint.Stop();
        if (_restartActivePane == 2 && Services.GetService(typeof(ExplorerPageViewModel)) is ExplorerPageViewModel page)
            page.ActivePane = 2;
        if (_restartWasResident && Resident?.TryHide() != true)
            LogRestartFailure(new InvalidOperationException("Tray registration failed."), "Restarted window remains visible.");
        if (SaveStoreRestartSession())
        {
            try { _resumeTicket?.Consume(); }
            catch (Exception ex) { LogRestartFailure(ex, "Consuming the restored Store restart ticket failed."); }
        }
    }

    private IntPtr StoreRestartMessage(IntPtr hwnd, int message, IntPtr wParam, IntPtr lParam, ref bool handled)
    {
        if (message == 0x0011) // WM_QUERYENDSESSION: do not wait in the native callback.
        {
            bool safe = CanEndForStoreUpdate();
            bool saved = SaveStoreRestartSession();
            RegisterStoreRestart();
            _systemEndPending = safe && saved;
            handled = true;
            return _systemEndPending ? new IntPtr(1) : IntPtr.Zero;
        }
        if (message == 0x0016) // WM_ENDSESSION, including a canceled update/logoff.
        {
            _systemEndPending = false;
            _systemEndConfirmed = wParam != IntPtr.Zero;
            if (_systemEndConfirmed)
            {
                SaveStoreRestartSession();
                PrepareForExit(); // Bypass tray minimization.
            }
        }
        if (message == 0x0010) // WM_CLOSE fallback; capture before OnClosing mutates settings.
        {
            SaveStoreRestartSession();
            if (_systemEndPending || _systemEndConfirmed) PrepareForExit();
        }
        return IntPtr.Zero; // Let WPF perform its normal shutdown.
    }

    private void StopStoreRestart()
    {
        _restartCheckpoint?.Stop();
        if (_restartSource is { IsDisposed: false }) _restartSource.RemoveHook(StoreRestartMessage);
        // Also retain registration for Store's WM_CLOSE-only fallback. Normal process exit
        // does not trigger Restart Manager; no relaunch is scheduled by this application.
        _storeRestart?.Dispose();
        _resumeTicket?.Dispose();
    }

    private static void LogRestartFailure(Exception ex, string message)
    {
        try { (Services.GetService(typeof(ILoggerFactory)) as ILoggerFactory)?
            .CreateLogger("FastExplorer.StoreRestart").LogError(ex, "{Message}", message); }
        catch { /* Logging must not prevent shutdown. */ }
    }
}

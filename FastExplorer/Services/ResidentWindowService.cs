using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Interop;
using System.Windows.Threading;

namespace FastExplorer.Services;

internal interface IResidentTray : IDisposable
{
    bool IsRegistered { get; }
}

/// <summary>閉じる操作を待機に切り替え、同じウィンドウを再利用する。</summary>
internal sealed class ResidentWindowService : IDisposable
{
    private readonly Window _window;
    private readonly WindowSettingsService _settings;
    private readonly Action<bool> _suspend;
    private readonly Action<string> _navigate;
    private readonly Func<Window, Action, Action, IResidentTray> _createTray;
    private ResidentActivation? _activation;
    private IResidentTray? _tray;
    private HwndSource? _source;
    private bool _exitRequested, _disposed;
    internal bool IsResident { get; private set; }
    private static readonly uint TaskbarCreated = RegisterWindowMessage("TaskbarCreated");

    internal ResidentWindowService(Window window, WindowSettingsService settings, Action<bool> suspend, Action<string> navigate,
        Func<Window, Action, Action, IResidentTray>? createTray = null)
    {
        _window = window; _settings = settings; _suspend = suspend; _navigate = navigate;
        _createTray = createTray ?? ((parent, restore, exit) => new WpfUiResidentTray(parent, restore, exit));
        settings.KeepRunningInBackgroundChanged += SettingChanged;
        window.Closed += WindowClosed;
    }

    internal bool TryHide()
    {
        if (_disposed || _exitRequested || !_settings.GetSettings().KeepRunningInBackground) return false;
        try
        {
            _tray ??= _createTray(_window, () => Restore(), RequestExit);
            if (!_tray.IsRegistered) { ReleaseResources(); return false; }
            _activation ??= new ResidentActivation(ActivateAsync);
            if (_activation.Completion.IsCompleted) { ReleaseResources(); return false; }
            if (_source == null && PresentationSource.FromVisual(_window) is HwndSource source)
            {
                _source = source;
                source.AddHook(WindowMessage);
            }
            _suspend(true);
            _window.Hide();
            IsResident = true;
            _activation.SetAvailable(true);
            return true;
        }
        catch
        {
            IsResident = false;
            ReleaseResources();
            _suspend(false);
            return false; // 再表示手段を用意できないときは、通常どおり閉じる。
        }
    }

    private Task<bool> ActivateAsync(string? path, CancellationToken ct)
        => _window.Dispatcher.InvokeAsync(() =>
        {
            if (ct.IsCancellationRequested || _exitRequested || _disposed || !IsResident || !_settings.GetSettings().KeepRunningInBackground) return false;
            Restore(path);
            return true;
        }, DispatcherPriority.Normal, ct).Task;

    internal void Restore(string? path = null)
    {
        if (_disposed) return;
        _activation?.SetAvailable(false);
        IsResident = false;
        _window.Show();
        if (_window.WindowState == WindowState.Minimized) _window.WindowState = WindowState.Normal;
        _suspend(false);
        _window.Activate();
        if (!string.IsNullOrWhiteSpace(path)) _navigate(path.Trim().Trim('"'));
    }

    internal void PrepareForExit()
    {
        _exitRequested = true;
        _activation?.SetAvailable(false);
    }

    internal void RequestExit()
    {
        if (_disposed) return;
        PrepareForExit();
        // MainWindowの既存のファイル処理完了待ちを通って完全終了する。
        _window.Close();
    }

    private void SettingChanged(object? sender, EventArgs e)
    {
        if (!_window.Dispatcher.CheckAccess()) { _ = _window.Dispatcher.InvokeAsync(() => SettingChanged(sender, e)); return; }
        if (_disposed || _settings.GetSettings().KeepRunningInBackground) return;
        if (IsResident) RequestExit();
        else ReleaseResources();
    }

    private IntPtr WindowMessage(IntPtr hwnd, int message, IntPtr wParam, IntPtr lParam, ref bool handled)
    {
        if (TaskbarCreated != 0 && message == TaskbarCreated && _tray != null)
            _ = _window.Dispatcher.InvokeAsync(() =>
            {
                if (_disposed || _tray == null) return;
                try
                {
                    _tray.Dispose(); _tray = _createTray(_window, () => Restore(), RequestExit);
                    if (!_tray.IsRegistered && IsResident) Restore();
                }
                catch { _tray = null; if (IsResident) Restore(); }
            });
        return IntPtr.Zero;
    }

    private void WindowClosed(object? sender, EventArgs e) => Dispose();
    private void ReleaseResources()
    {
        _activation?.Dispose(); _activation = null;
        _tray?.Dispose(); _tray = null;
        _source?.RemoveHook(WindowMessage); _source = null;
    }

    public void Dispose()
    {
        if (_disposed) return;
        _disposed = true;
        IsResident = false;
        _settings.KeepRunningInBackgroundChanged -= SettingChanged;
        _window.Closed -= WindowClosed;
        ReleaseResources();
    }
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern uint RegisterWindowMessage(string message);
}

using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Interop;
using System.Windows.Threading;

namespace FastExplorer.Services;

internal interface IResidentTray : IDisposable
{
    bool IsRegistered { get; }
    void RefreshPreview() { }
}

/// <summary>閉じる操作を待機に切り替え、同じウィンドウを再利用する。</summary>
internal sealed class ResidentWindowService : IDisposable
{
    private readonly Window _window;
    private readonly WindowSettingsService _settings;
    private readonly Action<bool> _suspend;
    private readonly Action<string> _navigate;
    private readonly Func<Window, Action, Action, IResidentTray> _createTray;
    private Action<string?>? _firstShow;
    private ResidentActivation? _activation;
    private IResidentTray? _tray;
    private StandbyLease? _lease;

    private void Retire(StandbyLease owner)
    {
        if (_window.Dispatcher.HasShutdownStarted) return;
        _ = _window.Dispatcher.InvokeAsync(() =>
        {
            // 要求が届くまでに復帰した、または次の待機に入った窓は終了しない。
            if (_lease == owner && IsResident && !_window.IsVisible && !_updating && !_disposed && !_exitRequested)
                RequestExit();
        });
    }
    private HwndSource? _source;
    private bool _exitRequested, _disposed, _updating;
    internal bool IsResident { get; private set; }
    private static readonly uint TaskbarCreated = RegisterWindowMessage("TaskbarCreated");

    internal ResidentWindowService(Window window, WindowSettingsService settings, Action<bool> suspend, Action<string> navigate,
        Func<Window, Action, Action, IResidentTray>? createTray = null, Func<ResidentTraySummary>? describeWindow = null)
    {
        _window = window; _settings = settings; _suspend = suspend; _navigate = navigate;
        _createTray = createTray ?? ((parent, restore, exit) => new WpfUiResidentTray(parent, restore, exit, describeWindow));
        settings.KeepRunningInBackgroundChanged += SettingChanged;
        window.Closed += WindowClosed;
    }

    internal bool TryPrewarm(Action<string?> firstShow)
    {
        _firstShow = firstShow;
        // WPF-UI resolves its tray owner via PresentationSource.FromVisual.
        // EnsureHandle alone creates an HWND without attaching the visual.
        try
        {
            var source = HwndSource.FromHwnd(new WindowInteropHelper(_window).EnsureHandle());
            source.RootVisual ??= _window;
            return TryHide();
        }
        catch (Exception ex)
        {
            System.Diagnostics.Trace.WriteLine(ex);
            return false;
        }
    }

    internal bool TryHide()
    {
        if (_disposed || _exitRequested || _updating || !_settings.GetSettings().KeepRunningInBackground) return false;
        try
        {
            if (IsResident) return true;
            _lease = StandbyLease.Claim(Retire);
            if (_lease == null) return false;
            _tray ??= _createTray(_window, () => Restore(), RequestExit);
            if (!_tray.IsRegistered) { ReleaseResources(); return false; }
            _tray.RefreshPreview();
            _activation ??= new ResidentActivation(ActivateAsync);
            if (_activation.Completion.IsCompleted) { ReleaseResources(); return false; }
            if (_source == null && PresentationSource.FromVisual(_window) is HwndSource source)
            {
                _source = source;
                source.AddHook(WindowMessage);
            }
            if (_firstShow == null)
            {
                _suspend(true);
                _window.Hide();
            }
            IsResident = true;
            _activation.SetAvailable(true);
            return true;
        }
        catch
        {
            IsResident = false;
            ReleaseResources();
            if (_firstShow == null) _suspend(false);
            return false; // 再表示手段を用意できないときは、通常どおり閉じる。
        }
    }

    private Task<bool> ActivateAsync(string? path, CancellationToken ct)
        => _window.Dispatcher.InvokeAsync(() =>
        {
            if (ct.IsCancellationRequested || _exitRequested || _disposed || _updating || !IsResident || !_settings.GetSettings().KeepRunningInBackground) return false;
            Restore(path);
            return true;
        }, DispatcherPriority.Normal, ct).Task;

    internal void Restore(string? path = null)
    {
        if (_disposed || _updating || _exitRequested || !IsResident) return;
        _activation?.SetAvailable(false);
        // 表示に戻ったら待機枠だけ返す。既存のトレイとプレビューは次回の非表示でも再利用する。
        _lease?.Dispose(); _lease = null;
        IsResident = false;
        if (_firstShow is { } show)
        {
            _firstShow = null;
            show(path);
            return;
        }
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

    internal void SetUpdating(bool updating)
    {
        if (_disposed) return;
        _updating = updating;
        _activation?.SetAvailable(!updating && !_exitRequested && IsResident);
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
        // 非表示のウィンドウへ届くWM_CLOSEは、更新プログラム等からの終了要求。
        // 通常の閉じるボタンと同じように再び隠すと、exeの置き換えを妨げる。
        // メッセージはWPFへ渡し、MainWindowの保存・ファイル処理完了待ちを通す。
        if (message == 0x0010 && IsResident)
            PrepareForExit();

        // QUERYENDSESSIONではまだ更新やログオフが取り消される可能性がある。
        // 確定通知だけで常駐を解除し、WPFの通常の終了処理へ渡す。
        if (message == 0x0016 && wParam != IntPtr.Zero)
            PrepareForExit();

        if (TaskbarCreated != 0 && message == TaskbarCreated && _tray != null)
            _ = _window.Dispatcher.InvokeAsync(() =>
            {
                if (_disposed || _tray == null) return;
                try
                {
                    _tray.Dispose(); _tray = _createTray(_window, () => Restore(), RequestExit);
                    if (!_tray.IsRegistered && IsResident) TrayLost();
                }
                catch { _tray = null; if (IsResident) TrayLost(); }
            });
        return IntPtr.Zero;
    }

    private void TrayLost()
    {
        if (_firstShow != null) RequestExit();
        else Restore();
    }

    private void WindowClosed(object? sender, EventArgs e) => Dispose();
    private void ReleaseResources()
    {
        _lease?.Dispose(); _lease = null;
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

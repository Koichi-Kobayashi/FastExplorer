using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Threading;
using System.Windows.Interop;
using FastExplorer.Helpers;

namespace FastExplorer.Services;

/// <summary>実ウィンドウ・トレイ・プレビューで同じ識別色を使う。</summary>
internal static class WindowIdentity
{
    private sealed class Identity
    {
        internal SolidColorBrush Brush { get; }
        internal ImageSource? Preview { get; set; }
        internal WindowIdentityRegistry? Registry { get; }
        private readonly WindowIdentityRegistry.Lease? _lease;
        internal Identity(Window window, WindowIdentityRegistry? registry)
        {
            try
            {
                Registry = registry ?? SharedRegistry.Value;
                _lease = Registry.Register();
            }
            catch (Exception ex) when (ex is UnauthorizedAccessException or System.IO.IOException or System.Security.SecurityException or System.ComponentModel.Win32Exception)
            {
                System.Diagnostics.Debug.WriteLine($"Window identification unavailable: {ex.Message}");
            }
            double hue = (_lease?.Slot ?? ((Environment.ProcessId >> 2) + Interlocked.Increment(ref _sequence))) * 137.507764 % 360;
            Brush = new SolidColorBrush(ColorHelper.FromHsv(hue, 0.7, 0.85));
            Brush.Freeze();
            window.Closed += (_, _) => _lease?.Dispose();
        }
        internal bool HasRegistration => _lease != null;
        internal void BindWindow(IntPtr handle) => _lease?.BindWindow(handle);
    }
    private static int _sequence;
    private static readonly Lazy<WindowIdentityRegistry> SharedRegistry = new(() => new WindowIdentityRegistry());
    private static readonly ConditionalWeakTable<Window, Identity> Identities = new();
    private static Identity For(Window window) => Identities.GetValue(window, w => new Identity(w, null));
    internal static SolidColorBrush BrushFor(Window window) => For(window).Brush;
    internal static ImageSource? PreviewFor(Window window) => For(window).Preview;
    internal static void StorePreview(Window window, ImageSource preview) => For(window).Preview = preview;

    internal static Border Attach(Window window, Grid root, WindowSettingsService settings, WindowIdentityRegistry? registry = null,
        TimeSpan? recoveryInterval = null)
    {
        var identity = Identities.GetValue(window, w => new Identity(w, registry));
        var border = new Border
        {
            BorderBrush = identity.Brush, BorderThickness = new Thickness(2),
            IsHitTestVisible = false, Focusable = false
        };
        Grid.SetRowSpan(border, Math.Max(1, root.RowDefinitions.Count));
        Grid.SetColumnSpan(border, Math.Max(1, root.ColumnDefinitions.Count));
        Panel.SetZIndex(border, 10000);
        root.Children.Add(border);
        int windowCount = 1;
        var retry = new DispatcherTimer(DispatcherPriority.Background, window.Dispatcher) { Interval = TimeSpan.FromMilliseconds(100) };
        void Update(object? sender, EventArgs e)
        {
            retry.Stop();
            if (identity.HasRegistration)
            {
                if (identity.Registry!.TryGetCount(out int count)) windowCount = count;
                else retry.Start();
            }
            border.Visibility = settings.GetSettings().ShowWindowBorder && windowCount > 1 ? Visibility.Visible : Visibility.Collapsed;
            border.CornerRadius = new CornerRadius(window.WindowState == WindowState.Maximized ? 0 : 8);
        }
        retry.Tick += Update;
        // 通常の起動・終了はメッセージで即時反映。強制終了や通知不達だけ低頻度で補う。
        var timer = new DispatcherTimer(recoveryInterval ?? TimeSpan.FromSeconds(30), DispatcherPriority.Background, Update, window.Dispatcher);
        HwndSource? source = null;
        IntPtr Hook(IntPtr hwnd, int message, IntPtr wParam, IntPtr lParam, ref bool handled)
        {
            if ((uint)message == identity.Registry?.ChangeMessage) Update(null, EventArgs.Empty);
            return IntPtr.Zero;
        }
        void Connect(object? sender, EventArgs e)
        {
            source = HwndSource.FromHwnd(new WindowInteropHelper(window).Handle);
            source?.AddHook(Hook);
            if (source != null) identity.BindWindow(source.Handle);
            Update(null, EventArgs.Empty);
        }
        window.SourceInitialized += Connect;
        if (new WindowInteropHelper(window).Handle != IntPtr.Zero) Connect(null, EventArgs.Empty);
        settings.WindowBorderChanged += Update;
        window.StateChanged += Update;
        window.Closed += (_, _) =>
        {
            timer.Stop(); timer.Tick -= Update;
            retry.Stop(); retry.Tick -= Update;
            source?.RemoveHook(Hook);
            window.SourceInitialized -= Connect;
            settings.WindowBorderChanged -= Update; window.StateChanged -= Update;
        };
        Update(null, EventArgs.Empty);
        return border;
    }
}

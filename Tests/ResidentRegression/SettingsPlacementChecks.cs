using System.Windows;
using System.Windows.Threading;
using FastExplorer.Services;

internal static class SettingsPlacementChecks
{
    internal static int Run(string root)
    {
        int checks = 0;
        void Check(bool value, string message)
        {
            checks++;
            if (!value) throw new InvalidOperationException(message);
        }
        void Settle()
        {
            for (int i = 0; i < 3; i++)
            {
                var frame = new DispatcherFrame();
                Dispatcher.CurrentDispatcher.BeginInvoke(DispatcherPriority.Background, () => frame.Continue = false);
                Dispatcher.PushFrame(frame);
            }
        }
        Window Create(WindowSettingsService service)
        {
            var window = new Window
            {
                Width = 800, Height = 600, MinWidth = 760, MinHeight = 520,
                Style = new Style(typeof(Window)),
                WindowStartupLocation = WindowStartupLocation.CenterOwner,
                ShowInTaskbar = false, ShowActivated = false
            };
            SettingsWindowPlacement.Attach(window, service);
            return window;
        }

        string file = System.IO.Path.Combine(root, "settings-placement.json");
        var settings = new WindowSettingsService(file);
        var window = Create(settings);
        Check(window.WindowStartupLocation == WindowStartupLocation.CenterOwner, "Older settings must retain centered startup.");
        try
        {
            window.Show(); Settle();
            window.Width = 900; window.Height = 630;
            window.Left = SystemParameters.WorkArea.Left + 30;
            window.Top = SystemParameters.WorkArea.Top + 40;
            Settle();
        }
        finally { window.Close(); }
        var saved = new WindowSettingsService(file).GetSettings().SettingsWindowPlacement;
        Check(saved?.IsValid == true, "Closing must persist valid native placement in JSON.");
        Check(settings.GetSettings().Width == 1100 && double.IsNaN(settings.GetSettings().Left), "Settings placement must not alter main-window geometry.");

        window = Create(new WindowSettingsService(file));
        Check(window.WindowStartupLocation == WindowStartupLocation.Manual, "Saved placement must override centered startup.");
        try
        {
            window.Show(); Settle();
            Check(Math.Abs(window.Width - 900) < 2 && Math.Abs(window.Height - 630) < 2, "Reopening must restore the saved normal dimensions.");
            Check(Math.Abs(window.Left - (SystemParameters.WorkArea.Left + 30)) < 2 && Math.Abs(window.Top - (SystemParameters.WorkArea.Top + 40)) < 2, "Reopening must restore position instead of centering.");
            window.WindowState = WindowState.Maximized; Settle();
            window.WindowState = WindowState.Minimized; Settle();
        }
        finally { window.Close(); }
        saved = new WindowSettingsService(file).GetSettings().SettingsWindowPlacement;
        Check(saved!.IsMaximized, "Minimizing a maximized window must retain maximized restoration.");
        window = Create(new WindowSettingsService(file));
        try
        {
            window.Show(); Settle();
            Check(window.WindowState == WindowState.Maximized, "Reopening must restore maximization without starting minimized.");
            window.WindowState = WindowState.Normal; Settle();
            Check(Math.Abs(window.Width - 900) < 2 && Math.Abs(window.Height - 630) < 2, "Maximization must not overwrite the saved normal dimensions.");
            window.WindowState = WindowState.Minimized; Settle();
        }
        finally { window.Close(); }
        saved = new WindowSettingsService(file).GetSettings().SettingsWindowPlacement;
        Check(!saved!.IsMaximized, "Minimizing a normal window must restore normal state.");

        var invalidService = new WindowSettingsService(System.IO.Path.Combine(root, "invalid-placement.json"));
        invalidService.GetSettings().SettingsWindowPlacement = new SavedWindowPlacement { Left = 30, Right = 10, Top = 0, Bottom = 500 };
        window = Create(invalidService);
        Check(window.WindowStartupLocation == WindowStartupLocation.CenterOwner, "Invalid saved bounds must fall back to centered startup.");
        window.Close();

        var missingMonitor = new WindowSettingsService(System.IO.Path.Combine(root, "missing-monitor.json"));
        missingMonitor.GetSettings().SettingsWindowPlacement = new SavedWindowPlacement { Left = -90000, Top = -90000, Right = -89100, Bottom = -89370 };
        window = Create(missingMonitor);
        try
        {
            window.Show(); Settle();
            var virtualScreen = new Rect(SystemParameters.VirtualScreenLeft, SystemParameters.VirtualScreenTop, SystemParameters.VirtualScreenWidth, SystemParameters.VirtualScreenHeight);
            Check(virtualScreen.IntersectsWith(new Rect(window.Left, window.Top, window.ActualWidth, window.ActualHeight)), "A removed monitor must not leave the settings window off screen.");
        }
        finally { window.Close(); }
        return checks;
    }
}

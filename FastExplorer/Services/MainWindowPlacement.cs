using System.Windows;

namespace FastExplorer.Services;

internal static class MainWindowPlacement
{
    internal static void Apply(Window window, WindowSettings settings, Rect desktop, double minWidth, double minHeight)
    {
        if (double.IsFinite(settings.Width) && settings.Width >= minWidth) window.Width = settings.Width;
        if (double.IsFinite(settings.Height) && settings.Height >= minHeight) window.Height = settings.Height;
        var left = settings.Left;
        var top = settings.Top;
        if (double.IsFinite(left) && double.IsFinite(top) && desktop.Contains(new Point(left, top)))
        {
            window.Left = left;
            window.Top = top;
            window.WindowStartupLocation = WindowStartupLocation.Manual;
        }
        else window.WindowStartupLocation = WindowStartupLocation.CenterScreen;
    }
}

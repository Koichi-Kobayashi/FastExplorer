using System.Windows;
using System.Windows.Controls;
using FastExplorer.Helpers;
using Wpf.Ui.Tray.Controls;

namespace FastExplorer.Services;

internal sealed class WpfUiResidentTray : IResidentTray
{
    private readonly NotifyIcon _icon;
    private readonly MenuItem _open = new(), _exit = new();
    private readonly Action _restore;
    public bool IsRegistered => _icon.IsRegistered;

    internal WpfUiResidentTray(Window window, Action restore, Action exit)
    {
        _restore = restore;
        var menu = new ContextMenu();
        menu.SetResourceReference(Control.BackgroundProperty, "ApplicationBackgroundBrush");
        menu.SetResourceReference(Control.ForegroundProperty, "TextFillColorPrimaryBrush");
        _open.Click += (_, _) => restore();
        _exit.Click += (_, _) => exit();
        menu.Items.Add(_open); menu.Items.Add(new Separator()); menu.Items.Add(_exit);
        _icon = new NotifyIcon { Icon = window.Icon, TooltipText = "FastExplorer", Menu = menu };
        _icon.LeftClick += LeftClick;
        _icon.LeftDoubleClick += LeftClick;
        UpdateLabels();
        try { _icon.Register(); }
        catch { _icon.Dispose(); throw; }
        LocalizationHelper.LanguageChanged += LanguageChanged;
    }

    private void LanguageChanged(object? sender, string language) => UpdateLabels();
    private void LeftClick([System.Diagnostics.CodeAnalysis.NotNull] NotifyIcon sender, RoutedEventArgs e) => _restore();
    private void UpdateLabels()
    {
        _open.Header = LocalizationHelper.GetString("ResidentShowWindow");
        _exit.Header = LocalizationHelper.GetString("ResidentExit");
    }
    public void Dispose()
    {
        LocalizationHelper.LanguageChanged -= LanguageChanged;
        if (_icon.Menu != null) _icon.Menu.IsOpen = false;
        _icon.Dispose();
    }
}

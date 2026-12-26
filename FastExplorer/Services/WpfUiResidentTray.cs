using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using FastExplorer.Helpers;
using Wpf.Ui.Tray.Controls;

namespace FastExplorer.Services;

internal sealed class WpfUiResidentTray : IResidentTray
{
    // WPF-UI copies FocusOnLeftClick to its manager only on first render.
    // Register through that path even though the icon isn't in the visual tree.
    private sealed class ResidentIcon : NotifyIcon
    {
        internal void RegisterWithoutFocus()
        {
            using var context = new DrawingVisual().RenderOpen();
            base.OnRender(context);
        }
    }

    private readonly ResidentIcon _icon;
    private readonly MenuItem _open = new(), _exit = new();
    private readonly ContextMenu _menu;
    private readonly Image _previewImage = new() { Stretch = Stretch.Uniform, MaxHeight = 200 };
    private readonly TextBlock _title = new() { FontWeight = FontWeights.SemiBold, TextTrimming = TextTrimming.CharacterEllipsis };
    private readonly TextBlock _path = new() { TextWrapping = TextWrapping.Wrap, MaxHeight = 60, Margin = new Thickness(0, 4, 0, 0) };
    private readonly TextBlock _details = new() { FontSize = 12, Margin = new Thickness(0, 4, 0, 0) };
    private readonly Window _window;
    private readonly Func<ResidentTraySummary> _describe;
    private readonly Action _restore;
    public bool IsRegistered => _icon.IsRegistered;

    internal WpfUiResidentTray(Window window, Action restore, Action exit, Func<ResidentTraySummary>? describe = null)
    {
        _window = window;
        _previewImage.Source = WindowIdentity.PreviewFor(window);
        _describe = describe ?? (() => new ResidentTraySummary(window.Title, "", 0, false));
        _restore = restore;
        _menu = new ContextMenu();
        _menu.SetResourceReference(Control.BackgroundProperty, "ApplicationBackgroundBrush");
        _menu.SetResourceReference(Control.ForegroundProperty, "TextFillColorPrimaryBrush");
        var content = new StackPanel { Width = 320 };
        content.Children.Add(_title);
        content.Children.Add(_path);
        content.Children.Add(_details);
        content.Children.Add(new Border
        {
            Child = _previewImage, BorderBrush = WindowIdentity.BrushFor(window), BorderThickness = new Thickness(2),
            CornerRadius = new CornerRadius(4), Margin = new Thickness(0, 10, 0, 0)
        });
        var preview = new MenuItem { Header = content, IsHitTestVisible = false, Focusable = false, StaysOpenOnClick = true };
        _open.Click += (_, _) => restore();
        _exit.Click += (_, _) => exit();
        _menu.Items.Add(preview); _menu.Items.Add(new Separator());
        _menu.Items.Add(_open); _menu.Items.Add(_exit);
        // メニュー表示時は用意済みの画像と説明を使う。撮影やShellへの更新は行わない。
        _icon = new ResidentIcon { FocusOnLeftClick = false, Icon = CreateBadgedIcon(), TooltipText = "FastExplorer", Menu = _menu };
        _icon.LeftClick += LeftClick;
        _icon.LeftDoubleClick += LeftClick;
        UpdateLabels();
        try { _icon.RegisterWithoutFocus(); }
        catch { _icon.Dispose(); throw; }
        LocalizationHelper.LanguageChanged += LanguageChanged;
    }

    private void LanguageChanged(object? sender, string language) => UpdateLabels();
    private void LeftClick([System.Diagnostics.CodeAnalysis.NotNull] NotifyIcon sender, RoutedEventArgs e) => _restore();

    private void UpdateLabels()
    {
        var summary = _describe();
        _title.Text = string.IsNullOrWhiteSpace(summary.Title) ? "FastExplorer" : summary.Title;
        _path.Text = summary.Path;
        _path.ToolTip = summary.Path;
        _details.Text = string.Format(LocalizationHelper.GetString("ResidentTabCount", "{0} tabs"), summary.TabCount)
            + (summary.IsSplitPane ? " · " + LocalizationHelper.GetString("ResidentSplitPane", "Split panes") : "");
        _open.Header = LocalizationHelper.GetString("ResidentShowWindow");
        _exit.Header = LocalizationHelper.GetString("ResidentExitThisWindow", "Exit this window completely");
        string tooltip = $"FastExplorer · {_details.Text}\n{_title.Text}\n{summary.Path}";
        if (tooltip.Length > 127)
        {
            int length = char.IsHighSurrogate(tooltip[125]) ? 125 : 126;
            tooltip = tooltip[..length] + "…";
        }
        _icon.TooltipText = tooltip;
    }

    public void RefreshPreview()
    {
        UpdateLabels();
        // 隠す直前に小さな静止画を作り、非表示中は再描画もディスク保存も行わない。
        if (!_window.IsVisible || _window.WindowState == WindowState.Minimized ||
            _window.ActualWidth <= 0 || _window.ActualHeight <= 0) return;
        try
        {
            double scale = Math.Min(320 / _window.ActualWidth, 200 / _window.ActualHeight);
            int width = Math.Max(1, (int)Math.Ceiling(_window.ActualWidth * scale));
            int height = Math.Max(1, (int)Math.Ceiling(_window.ActualHeight * scale));
            var visual = new DrawingVisual();
            using (var drawing = visual.RenderOpen())
            {
                var bounds = new Rect(0, 0, width, height);
                drawing.DrawRectangle(_window.TryFindResource("ApplicationBackgroundBrush") as Brush ?? SystemColors.WindowBrush, null, bounds);
                drawing.DrawRectangle(new VisualBrush(_window), null, bounds);
            }
            var bitmap = new RenderTargetBitmap(width, height, 96, 96, PixelFormats.Pbgra32);
            bitmap.Render(visual); bitmap.Freeze();
            _previewImage.Source = bitmap;
            WindowIdentity.StorePreview(_window, bitmap);
        }
        catch (Exception ex) { System.Diagnostics.Debug.WriteLine($"Tray preview capture failed: {ex}"); }
    }

    private ImageSource CreateBadgedIcon()
    {
        var visual = new DrawingVisual();
        using (var drawing = visual.RenderOpen())
        {
            if (_window.Icon != null) drawing.DrawImage(_window.Icon, new Rect(0, 0, 32, 32));
            drawing.DrawEllipse(WindowIdentity.BrushFor(_window), new Pen(Brushes.White, 1.5), new Point(25, 25), 6, 6);
        }
        var bitmap = new RenderTargetBitmap(32, 32, 96, 96, PixelFormats.Pbgra32);
        bitmap.Render(visual); bitmap.Freeze();
        return bitmap;
    }

    public void Dispose()
    {
        LocalizationHelper.LanguageChanged -= LanguageChanged;
        _menu.IsOpen = false;
        _previewImage.Source = null;
        _icon.Dispose();
    }
}

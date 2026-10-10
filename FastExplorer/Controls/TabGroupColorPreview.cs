using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using Wpf.Ui.Appearance;
using Wpf.Ui.Controls;
using Button = Wpf.Ui.Controls.Button;

namespace FastExplorer.Controls;

/// <summary>Temporary visual color overrides; the shared group and saved session remain unchanged.</summary>
internal sealed class TabGroupColorPreview(TabView view, TabGroup group, FrameworkElement target) : IDisposable
{
    private readonly Dictionary<(DependencyObject Element, DependencyProperty Property), Func<Brush>> _restore = new();
    private Color _color;
    private EventHandler? _refresh;
    private bool _disposed;
    private FrameworkElement _target = target;
    private static bool HighContrast => SystemParameters.HighContrast || ApplicationThemeManager.IsHighContrast();

    internal void SetColor(Color color)
    {
        if (_disposed) return;
        _color = color;
        if (_refresh == null) { _refresh = (_, _) => Refresh(); view.LayoutUpdated += _refresh; }
        Refresh();
    }

    internal void Retarget(FrameworkElement current)
    {
        _target = current;
        if (_refresh != null) Refresh();
    }

    private void Set(DependencyObject element, DependencyProperty property, Color color, Func<Brush> restore)
    {
        _restore.TryAdd((element, property), restore);
        if (element.GetValue(property) is not SolidColorBrush current || current.Color != color)
            element.SetCurrentValue(property, new SolidColorBrush(color));
    }

    private void Accent(DependencyObject element, DependencyProperty property) =>
        Set(element, property, _color, () => new SolidColorBrush(group.Color));

    private void Refresh()
    {
        if (_disposed) return;
        if (view.TabGroups?.Any(g => ReferenceEquals(g, group)) != true) { Dispose(); return; }
        // The Side marker has a OneWay binding; SetCurrentValue preserves that expression.
        if (_target is System.Windows.Controls.Button { Content: Grid side })
            foreach (var dot in side.Children.OfType<Border>().Where(b => b.Width == 8 && b.Height == 8)) Accent(dot, Border.BackgroundProperty);
        if (view.Template?.FindName("PART_GroupHeaders", view) is not Panel headers) return;
        var header = headers.Children.OfType<Button>().FirstOrDefault(h => ReferenceEquals(h.Tag, group));
        if (header == null) return;
        Accent(header, Control.BorderBrushProperty);
        Accent(header, Button.MouseOverBorderBrushProperty);
        Accent(header, Button.PressedBorderBrushProperty);
        if (header.Content is StackPanel content && content.Children.OfType<Border>().FirstOrDefault() is Border marker)
            Accent(marker, Border.BackgroundProperty);
        if (view.Template.FindName("PART_GroupBackgrounds", view) is not Panel backgrounds || header.ActualWidth <= 0 || HighContrast) return;
        var center = header.TranslatePoint(new Point(header.ActualWidth / 2, header.ActualHeight / 2), backgrounds);
        foreach (var background in backgrounds.Children.OfType<Border>())
        {
            if (!new Rect(background.TranslatePoint(new Point(), backgrounds), background.RenderSize).Contains(center)) continue;
            Set(background, Border.BackgroundProperty, Tint(_color, .12), () => HighContrast ? SystemColors.WindowBrush : new SolidColorBrush(Tint(group.Color, .12)));
            Set(background, Border.BorderBrushProperty, Tint(_color, .28), () => HighContrast ? SystemColors.WindowTextBrush : new SolidColorBrush(Tint(group.Color, .28)));
        }
    }

    private static Color Tint(Color color, double opacity) => Color.FromArgb((byte)(color.A * opacity), color.R, color.G, color.B);

    public void Dispose()
    {
        if (_disposed) return;
        _disposed = true;
        if (_refresh != null) view.LayoutUpdated -= _refresh;
        foreach (var entry in _restore) entry.Key.Element.SetCurrentValue(entry.Key.Property, entry.Value());
        _restore.Clear();
    }
}

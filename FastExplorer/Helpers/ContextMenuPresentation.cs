using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;

namespace FastExplorer.Helpers;

internal static class ContextMenuPresentation
{
    internal static void Apply(ContextMenu menu, FrameworkElement source)
    {
        var background = source.TryFindResource("ApplicationBackgroundBrush") as Brush ?? Brushes.White;
        var border = source.TryFindResource("ControlStrokeColorDefaultBrush") as Brush ?? Brushes.LightGray;
        var foreground = source.TryFindResource("TextFillColorPrimaryBrush") as Brush ?? Brushes.Black;
        menu.Background = background; menu.BorderBrush = border; menu.Foreground = foreground;
        ApplyScope(menu, background, border, foreground);
        Map(source, menu, "ControlFillColorSecondaryBrush", "MenuBarItemBackgroundSelected", "MenuBarItemBackgroundPressed");
        Map(source, menu, "TextFillColorDisabledBrush", "TextFillColorDisabledBrush");
    }

    // Popupのテンプレートが作られる前に、Flyout用リソースも同じテーマへ接続する。
    internal static void ApplyScope(FrameworkElement scope, Brush background, Brush border, Brush foreground)
    {
        foreach (var key in new[] { "ContextMenuBackground", "FlyoutBackground" }) scope.Resources[key] = background;
        foreach (var key in new[] { "ContextMenuBorderBrush", "FlyoutBorderBrush" }) scope.Resources[key] = border;
        foreach (var key in new[] { "MenuBarItemTextForeground", "MenuBarItemTextForegroundPressed", "TextFillColorPrimaryBrush" }) scope.Resources[key] = foreground;
    }

    private static void Map(FrameworkElement source, FrameworkElement target, string key, params string[] aliases)
    {
        if (source.TryFindResource(key) is not Brush brush) return;
        foreach (var alias in aliases) target.Resources[alias] = brush;
    }
}

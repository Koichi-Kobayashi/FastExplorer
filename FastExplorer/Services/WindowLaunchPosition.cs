using System.Globalization;
using System.Windows;

namespace FastExplorer.Services;

internal static class WindowLaunchPosition
{
    internal static string Format(Point point) =>
        string.Create(CultureInfo.InvariantCulture, $"{point.X:R},{point.Y:R}");

    internal static bool TryParse(string? value, out Point point)
    {
        point = default;
        var parts = value?.Split(',');
        if (parts?.Length != 2 ||
            !double.TryParse(parts[0], NumberStyles.Float, CultureInfo.InvariantCulture, out var x) ||
            !double.TryParse(parts[1], NumberStyles.Float, CultureInfo.InvariantCulture, out var y) ||
            !double.IsFinite(x) || !double.IsFinite(y)) return false;
        point = new Point(x, y);
        return true;
    }
}

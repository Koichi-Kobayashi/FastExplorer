using System.Windows;
using System.Windows.Controls;

namespace FastExplorer.Controls;

/// <summary>Resolve header gaps to the nearest tab, just like the tab surface itself.</summary>
internal static class TabDropHitTest
{
    public static T? FindNearestContainer<T>(ItemsControl owner, Point position) where T : FrameworkElement
    {
        T? nearest = null;
        double nearestDistance = double.MaxValue;
        for (int i = 0; i < owner.Items.Count; i++)
        {
            if (owner.ItemContainerGenerator.ContainerFromIndex(i) is not T item || !item.IsVisible)
                continue;
            var origin = item.TranslatePoint(new Point(), owner);
            double dx = Math.Max(0, Math.Max(origin.X - position.X, position.X - origin.X - item.ActualWidth));
            double dy = Math.Max(0, Math.Max(origin.Y - position.Y, position.Y - origin.Y - item.ActualHeight));
            double distance = dx * dx + dy * dy;
            if (distance < nearestDistance)
            {
                nearestDistance = distance;
                nearest = item;
            }
        }
        return nearest;
    }
}

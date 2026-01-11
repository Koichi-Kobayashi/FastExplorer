using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Text;
using System.Windows.Input;
using System.Windows.Media;

namespace FastExplorer.DevTools;

public static class RouteKeyTracer
{
    /// <summary>
    /// RouteKeyTracer.AttachRouteByName<DataGrid>(
    ///     this,
    ///     "SplitFileDataGrid",
    ///     Key.F5);
    /// </summary>
    /// <typeparam name="T"></typeparam>
    /// <param name="root"></param>
    /// <param name="elementName"></param>
    /// <param name="targetKey"></param>
    public static void AttachRouteByName<T>(
        FrameworkElement root,
        string elementName,
        Key targetKey)
        where T : FrameworkElement
    {
        root.Dispatcher.InvokeAsync(() =>
        {
            var leaf = FindByName<T>(root, elementName);
            if (leaf == null)
            {
                Debug.WriteLine($"[RouteTracer] {elementName} not found.");
                return;
            }

            AttachRoute(root, leaf, targetKey);
        }, System.Windows.Threading.DispatcherPriority.Loaded);
    }

    public static void AttachRoute(
        FrameworkElement root,
        FrameworkElement leaf,
        Key targetKey)
    {
        // Attach after Loaded so we can observe the final Handled state
        root.Dispatcher.InvokeAsync(() =>
        {
            DependencyObject? cur = leaf;
            while (cur != null)
            {
                if (cur is FrameworkElement fe)
                {
                    fe.AddHandler(
                        UIElement.PreviewKeyDownEvent,
                        new KeyEventHandler((s, e) =>
                        {
                            if (e.Key != targetKey)
                                return;

                            Debug.WriteLine(
                                $"[Route] Key={e.Key,-4} Handled={e.Handled,-5} " +
                                $"At={fe.GetType().Name,-22} Name={fe.Name}");
                        }),
                        handledEventsToo: true);
                }

                cur = VisualTreeHelper.GetParent(cur);
            }
        }, System.Windows.Threading.DispatcherPriority.Loaded);
    }

    private static T? FindByName<T>(DependencyObject root, string name)
        where T : FrameworkElement
    {
        var count = VisualTreeHelper.GetChildrenCount(root);
        for (int i = 0; i < count; i++)
        {
            var child = VisualTreeHelper.GetChild(root, i);

            if (child is T fe && fe.Name == name)
                return fe;

            var found = FindByName<T>(child, name);
            if (found != null)
                return found;
        }
        return null;
    }
}

using System.Windows;
using System.Windows.Controls;
using Chappy.Wpf.Controls.Util;

namespace FastExplorer.Controls;

internal static class TabHeaderViewport
{
    internal static bool Contains(FrameworkElement header, Orientation orientation)
    {
        if (!header.IsVisible || !header.IsArrangeValid ||
            VirtualTreeUtil.FindAncestor<ScrollContentPresenter>(header) is not { IsArrangeValid: true } viewport)
            return false;

        var origin = header.TranslatePoint(new Point(), viewport);
        bool horizontal = orientation == Orientation.Horizontal;
        double start = horizontal ? origin.X : origin.Y;
        double length = horizontal ? header.ActualWidth : header.ActualHeight;
        double available = horizontal ? viewport.ActualWidth : viewport.ActualHeight;
        return length > 0 && available > 0 && start >= -0.5 && start + length <= available + 0.5;
    }
}

using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using Chappy.Wpf.Controls.Util;

namespace FastExplorer.Controls;

/// <summary>Fixed header action area, excluded from header double-click gestures.</summary>
public sealed class TabActionArea : Grid
{
    public static bool IsActionSource(DependencyObject? source) =>
        VirtualTreeUtil.FindAncestor<ButtonBase>(source) != null ||
        VirtualTreeUtil.FindAncestor<TabActionArea>(source) != null;
}

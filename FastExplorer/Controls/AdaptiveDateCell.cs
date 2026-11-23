using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using Chappy.Wpf.Controls.Util;

namespace FastExplorer.Controls;

public sealed class AdaptiveDateCell : Panel
{
    private ScrollContentPresenter? _viewport;
    private double _availableWidth = double.PositiveInfinity;

    public AdaptiveDateCell()
    {
        Loaded += (_, _) =>
        {
            _viewport = VirtualTreeUtil.FindAncestor<ScrollContentPresenter>(this);
            if (_viewport == null) return;
            LayoutUpdated += UpdateVisibleWidth;
            UpdateVisibleWidth(this, EventArgs.Empty);
        };
        Unloaded += (_, _) =>
        {
            LayoutUpdated -= UpdateVisibleWidth;
            _viewport = null;
            _availableWidth = double.PositiveInfinity;
            InvalidateArrange();
        };
    }

    protected override Size MeasureOverride(Size availableSize)
    {
        if (InternalChildren.Count != 2) return default;
        foreach (UIElement child in InternalChildren)
            child.Measure(new Size(double.PositiveInfinity, availableSize.Height));

        // Auto-fit continues to use the full date value, independent of clipping.
        return new Size(Math.Min(availableSize.Width, InternalChildren[0].DesiredSize.Width),
            Math.Max(InternalChildren[0].DesiredSize.Height, InternalChildren[1].DesiredSize.Height));
    }

    protected override Size ArrangeOverride(Size finalSize)
    {
        if (InternalChildren.Count != 2) return finalSize;
        var full = InternalChildren[0];
        var compact = InternalChildren[1];
        var width = Math.Min(finalSize.Width, _availableWidth);
        var showCompact = width < full.DesiredSize.Width;
        full.Visibility = showCompact ? Visibility.Hidden : Visibility.Visible;
        compact.Visibility = showCompact ? Visibility.Visible : Visibility.Hidden;
        var bounds = new Rect(0, 0, width, finalSize.Height);
        full.Arrange(bounds);
        compact.Arrange(bounds);
        return finalSize;
    }

    private void UpdateVisibleWidth(object? sender, EventArgs e)
    {
        if (_viewport == null || !IsVisible || !_viewport.IsAncestorOf(this)) return;
        var left = TranslatePoint(new Point(), _viewport).X;
        var width = Math.Clamp(_viewport.ActualWidth - left, 0, ActualWidth);
        if (width == _availableWidth) return;
        _availableWidth = width;
        InvalidateArrange();
    }
}

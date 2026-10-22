using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;

namespace FastExplorer.Controls;

/// <summary>Keeps native live resizing stable when pane layout rounds by a pixel.</summary>
public sealed class LivePaneGridSplitter : GridSplitter
{
    private sealed record Resize(Grid Grid, ColumnDefinition Left, ColumnDefinition Right,
        GridLength LeftWidth, GridLength RightWidth, double LeftMin, double LeftMax);
    private Resize? _resize;

    static LivePaneGridSplitter()
    {
        // Derived class handlers run before GridSplitter captures its resize
        // definitions. Use its native fixed/star mode during the gesture so a
        // change to the available width does not cancel a star/star resize.
        EventManager.RegisterClassHandler(typeof(LivePaneGridSplitter), DragStartedEvent,
            new DragStartedEventHandler((sender, _) => ((LivePaneGridSplitter)sender).BeginResize()));
        EventManager.RegisterClassHandler(typeof(LivePaneGridSplitter), DragDeltaEvent,
            new DragDeltaEventHandler((sender, _) => ((LivePaneGridSplitter)sender).UpdateConstraints()));
        EventManager.RegisterClassHandler(typeof(LivePaneGridSplitter), DragCompletedEvent,
            new DragCompletedEventHandler((sender, e) => ((LivePaneGridSplitter)sender).FinishResize(e.Canceled)));
    }

    public LivePaneGridSplitter()
    {
        Unloaded += (_, _) => { CancelDrag(); FinishResize(true); };
    }

    private void BeginResize()
    {
        if (_resize != null || ShowsPreview || ResizeDirection != GridResizeDirection.Columns ||
            ResizeBehavior != GridResizeBehavior.PreviousAndNext || Parent is not Grid grid) return;
        int index = Grid.GetColumn(this);
        if (index < 1 || index + 1 >= grid.ColumnDefinitions.Count) return;
        var left = grid.ColumnDefinitions[index - 1];
        var right = grid.ColumnDefinitions[index + 1];
        if (!left.Width.IsStar || !right.Width.IsStar) return;
        _resize = new Resize(grid, left, right, left.Width, right.Width, left.MinWidth, left.MaxWidth);
        left.SetCurrentValue(ColumnDefinition.WidthProperty, new GridLength(left.ActualWidth));
        UpdateConstraints();
    }

    private void UpdateConstraints()
    {
        if (_resize is not { } resize) return;
        double total = AvailableWidth(resize);
        // Native fixed/star mode constrains only the fixed column. Preserve the
        // opposite column's explicit limits as well, including after rounding.
        resize.Left.SetCurrentValue(ColumnDefinition.MinWidthProperty, Math.Max(resize.LeftMin, total - resize.Right.MaxWidth));
        resize.Left.SetCurrentValue(ColumnDefinition.MaxWidthProperty, Math.Max(resize.Left.MinWidth,
            Math.Min(resize.LeftMax, Math.Max(0, total - resize.Right.MinWidth))));
    }

    private static double AvailableWidth(Resize resize) => Math.Max(0,
        resize.Grid.ActualWidth - resize.Grid.ColumnDefinitions.Where(c => c != resize.Left && c != resize.Right).Sum(c => c.ActualWidth));

    private void FinishResize(bool canceled)
    {
        if (_resize is not { } resize) return;
        _resize = null;
        double total = AvailableWidth(resize);
        double left = Math.Clamp(resize.Left.Width.Value, 0, total);
        resize.Left.SetCurrentValue(ColumnDefinition.MinWidthProperty, resize.LeftMin);
        resize.Left.SetCurrentValue(ColumnDefinition.MaxWidthProperty, resize.LeftMax);
        resize.Left.SetCurrentValue(ColumnDefinition.WidthProperty, canceled || total <= 0 ? resize.LeftWidth : new GridLength(left, GridUnitType.Star));
        resize.Right.SetCurrentValue(ColumnDefinition.WidthProperty, canceled || total <= 0 ? resize.RightWidth : new GridLength(total - left, GridUnitType.Star));
    }

    protected override void OnKeyDown(KeyEventArgs e)
    {
        base.OnKeyDown(e);
        if (e.Key == Key.Escape && _resize != null) { FinishResize(true); CancelDrag(); }
    }

    protected override void OnLostKeyboardFocus(KeyboardFocusChangedEventArgs e)
    {
        base.OnLostKeyboardFocus(e);
        FinishResize(true);
    }
}

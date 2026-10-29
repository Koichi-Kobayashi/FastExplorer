using System.Diagnostics;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using Chappy.Wpf.Controls.Behaviors;

internal static partial class Program
{
    private static void CheckDragStartGestures(DataGrid grid, DataGridRow row, object state,
        Action<DataGridRow> down, Action<DataGridRow> up)
    {
        var flags = BindingFlags.Static | BindingFlags.NonPublic;
        var behavior = typeof(DataGridDragDropBehavior);
        var forward = behavior.GetMethod("HandlePendingMouseMove", flags)!;
        var start = state.GetType().GetField("MouseDownPos")!;
        int builds = 0;
        DataGridDragDropBehavior.SetBuildPayload(grid, items => { builds++; return null; });
        void Move(double dx, double dy, int pause = 0)
        {
            // The source is a different pane; only the input-monitor path can
            // forward this event to the pressed grid. Use real WPF coordinates.
            var e = new MouseEventArgs(Mouse.PrimaryDevice, 0)
                { RoutedEvent = Mouse.PreviewMouseMoveEvent, Source = new DataGrid() };
            var pos = e.GetPosition(grid);
            start.SetValue(state, new Point(pos.X - dx, pos.Y - dy));
            if (pause != 0) Thread.Sleep(pause);
            forward.Invoke(null, [e, MouseButtonState.Pressed]);
        }
        double x = SystemParameters.MinimumHorizontalDragDistance;
        double y = SystemParameters.MinimumVerticalDragDistance;
        down(row);
        Move(x / 2, y / 2);
        Assert(builds == 0, "A sub-threshold click started a drag.");
        up(row);
        Move(x * 2, 0);
        Assert(builds == 0, "MouseUp left a pending drag.");

        foreach (var distance in new[] { new Point(x, 0), new Point(0, y), new Point(grid.ActualWidth + 400, 0) })
        {
            down(row);
            int before = builds;
            var watch = Stopwatch.StartNew();
            Move(distance.X, distance.Y);
            Assert(builds == before + 1 && watch.ElapsedMilliseconds < 500,
                "A fast move, including a jump outside the source pane, did not start immediately.");
            Move(distance.X, distance.Y);
            Assert(builds == before + 1, "One press started more than one drag.");
            up(row);
        }
        down(row);
        Move(x, 0, pause: 550);
        Assert(builds == 4, "A slow drag no longer starts.");
        up(row);

        down(row);
        var released = new MouseEventArgs(Mouse.PrimaryDevice, 0)
            { RoutedEvent = Mouse.PreviewMouseMoveEvent, Source = new DataGrid() };
        Assert(released.LeftButton == MouseButtonState.Released, "Run this regression with the mouse button released.");
        // Exercise the registered InputManager hook, including outside-grid routing.
        InputManager.Current.ProcessInput(released);
        Move(x * 2, 0);
        Assert(builds == 4, "A missed MouseUp left a stale drag candidate.");
        up(row);

        down(row);
        DataGridDragDropBehavior.SetIsEnabled(grid, false);
        Move(x * 2, 0);
        Assert(builds == 4, "Disabling the behavior left a pending drag.");
        DataGridDragDropBehavior.SetIsEnabled(grid, true);
        Console.WriteLine($"PASS: immediate horizontal/vertical thresholds ({x}/{y} DIPs), fast pane jump, slow drag, click and pending-input cleanup.");
    }
}

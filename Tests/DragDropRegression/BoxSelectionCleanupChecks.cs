using System.Reflection;
using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Interop;
using FastExplorer.Views.Pages;

internal static partial class Program
{
    private static void CheckBoxSelectionCleanup()
    {
        var flags = BindingFlags.Instance | BindingFlags.NonPublic;
        var type = typeof(ExplorerPage);
        foreach (bool details in new[] { false, true })
        {
            var page = RuntimeHelpers.GetUninitializedObject(type);
            var clickSelection = type.GetField("_cellClickSelection", flags)!;
            clickSelection.SetValue(page, Activator.CreateInstance(clickSelection.FieldType, nonPublic: true));
            Control view = details ? new DataGrid() : new ListView();
            using var host = new HwndSource(new HwndSourceParameters("Box selection capture cleanup")
                { Width = 400, Height = 250, WindowStyle = unchecked((int)0x90000000) });
            host.RootVisual = view;
            view.Measure(new Size(400, 250)); view.Arrange(new Rect(0, 0, 400, 250));
            void Set(string name, object? value) => type.GetField(name, flags)!.SetValue(page, value);
            void Arm()
            {
                Set("_isBoxSelecting", true);
                Set(details ? "_boxSelectDataGrid" : "_boxSelectListView", view);
                Assert(view.CaptureMouse(), "Regression fixture must capture the mouse.");
            }
            void CheckReleased(string scenario)
            {
                Assert(!view.IsMouseCaptured && !(bool)type.GetField("_isBoxSelecting", flags)!.GetValue(page)! &&
                    type.GetField("_boxSelectListView", flags)!.GetValue(page) == null &&
                    type.GetField("_boxSelectDataGrid", flags)!.GetValue(page) == null,
                    $"{scenario}: stale box selection intercepts file and tab clicks ({details}).");
            }
            try
            {
                Arm();
                Set("_suppressDelayedRenameOnMouseUp", true);
                var up = new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Left)
                    { RoutedEvent = UIElement.PreviewMouseLeftButtonUpEvent };
                type.GetMethod("ListView_PreviewMouseLeftButtonUp", flags)!.Invoke(page, [view, up]);
                CheckReleased("Rename suppression on MouseUp");

                Arm();
                up.Handled = true;
                type.GetMethod("ExplorerPage_PreviewMouseLeftButtonUp_ResetDragSuppress", flags)!.Invoke(page, [view, up]);
                CheckReleased("Already handled MouseUp");

                Arm();
                // No button is held: recover even if MouseUp was lost outside the application.
                var move = new MouseEventArgs(Mouse.PrimaryDevice, 0) { RoutedEvent = UIElement.PreviewMouseMoveEvent };
                Assert(move.LeftButton == MouseButtonState.Released, "Run this regression with the mouse button released.");
                type.GetMethod("ListView_PreviewMouseMove", flags)!.Invoke(page, [view, move]);
                CheckReleased("Missed MouseUp");

                Arm();
                var lost = new MouseEventArgs(Mouse.PrimaryDevice, 0)
                    { RoutedEvent = Mouse.LostMouseCaptureEvent, Source = view };
                type.GetMethod("ExplorerPage_LostBoxSelectionCapture", flags)!.Invoke(page, [view, lost]);
                CheckReleased("Capture stolen or view replaced");

                Arm();
                var other = new Button();
                host.RootVisual = other;
                Assert(other.CaptureMouse(), "Another input control must be able to capture the mouse.");
                type.GetMethod("EndBoxSelection", flags)!.Invoke(page, null);
                Assert(other.IsMouseCaptured, "Box-selection cleanup released another control's capture.");
                other.ReleaseMouseCapture();
            }
            finally { view.ReleaseMouseCapture(); host.RootVisual = null; }
        }
        Console.WriteLine("PASS: ListView/DataGrid capture cleanup after suppressed, handled and missed MouseUp, capture loss and replacement.");
    }
}

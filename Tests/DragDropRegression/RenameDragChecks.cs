using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using Chappy.Wpf.Controls.Behaviors;
using FastExplorer.Views.Pages;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Services;

internal static partial class Program
{
    private static void CheckRenameDragSelection(DataGrid grid, DataGridRow row, object state,
        Action<DataGridRow> down, Action<DataGridRow> up)
    {
        var flags = BindingFlags.Instance | BindingFlags.NonPublic;
        var pageType = typeof(ExplorerPage);
        // The routed Escape handler also checks FastDataGrid connections, which
        // are initialized by the real page constructor even in a DataGrid test.
        var page = new ExplorerPage(new ExplorerPageViewModel(new FileSystemService()));
        var suspend = pageType.GetMethod("SuspendFileDragForRename", flags)!;
        var resume = pageType.GetMethod("ResumeFileDragAfterRename", flags)!;
        var forward = typeof(DataGridDragDropBehavior).GetMethod("HandlePendingMouseMove", BindingFlags.Static | BindingFlags.NonPublic)!;
        int builds = 0;
        DataGridDragDropBehavior.SetBuildPayload(grid, _ => { builds++; return null; });

        // Put a real TextBox inside the existing row/cell routed-event tree.
        var cell = FindCell(row)!;
        var original = cell.Content;
        var editor = new TextBox { Text = "日本語-file-123.txt" };
        cell.Content = editor;
        grid.UpdateLayout();
        try
        {
            foreach (var (initiallyEnabled, cancelWithEscape) in new[] { (true, false), (true, true), (false, false) })
            {
                DataGridDragDropBehavior.SetIsEnabled(grid, initiallyEnabled);
                if (initiallyEnabled) down(row); // Include a stale pre-edit press.
                suspend.Invoke(page, [grid]);
                Assert(!DataGridDragDropBehavior.GetIsEnabled(grid), "Rename left shared file dragging enabled.");
                Assert(editor.CaptureMouse(), "Text editor must retain its mouse capture.");
                foreach (bool handled in new[] { false, true })
                {
                    var press = new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Left)
                    { RoutedEvent = UIElement.PreviewMouseLeftButtonDownEvent, Handled = handled };
                    editor.RaiseEvent(press);
                    Assert(press.Handled == handled, "Parent file drag processing consumed the editor press.");
                    var move = new MouseEventArgs(Mouse.PrimaryDevice, 0)
                    { RoutedEvent = Mouse.PreviewMouseMoveEvent, Source = editor };
                    state.GetType().GetField("MouseDownPos")!.SetValue(state, new Point(-1000, -1000));
                    forward.Invoke(null, [move, MouseButtonState.Pressed]);
                    editor.RaiseEvent(move);
                    pageType.GetField("_isRenaming", flags)!.SetValue(page, true);
                    pageType.GetMethod("ListViewItem_PreviewMouseMove", flags)!.Invoke(page, [row, move]);
                    Assert(builds == 0 && !move.Handled && editor.IsMouseCaptured,
                        "Rename drag intercepted text input, stole capture or built a file payload.");
                }
                editor.ReleaseMouseCapture();
                pageType.GetField("_renameTextBox", flags)!.SetValue(page, editor);
                if (cancelWithEscape)
                {
                    KeyEventHandler handler = (sender, args) =>
                        pageType.GetMethod("RenameTextBox_PreviewKeyDown", flags)!.Invoke(page, [sender, args]);
                    editor.PreviewKeyDown += handler;
                    try
                    {
                        var escape = new KeyEventArgs(Keyboard.PrimaryDevice, PresentationSource.FromVisual(editor)!, 0, Key.Escape)
                            { RoutedEvent = Keyboard.PreviewKeyDownEvent };
                        editor.RaiseEvent(escape);
                        Assert(escape.Handled, "Rename editor did not consume Escape.");
                    }
                    finally { editor.PreviewKeyDown -= handler; }
                }
                else
                    pageType.GetMethod("EndRename", flags)!.Invoke(page, [false, false]);
                Assert(DataGridDragDropBehavior.GetIsEnabled(grid) == initiallyEnabled,
                    "Rename did not restore the original drag behavior state.");
            }
        }
        finally
        {
            editor.ReleaseMouseCapture();
            resume.Invoke(page, null);
            cell.Content = original;
            DataGridDragDropBehavior.SetIsEnabled(grid, true);
        }
        down(row);
        state.GetType().GetField("MouseDownPos")!.SetValue(state, new Point(-1000, -1000));
        forward.Invoke(null, [new MouseEventArgs(Mouse.PrimaryDevice, 0)
            { RoutedEvent = Mouse.PreviewMouseMoveEvent }, MouseButtonState.Pressed]);
        Assert(builds == 1, "Normal file drag did not resume after rename.");
        up(row);
        Console.WriteLine("PASS: rename editor routed input bypasses file payload/Handled/capture changes; pending press cleared and normal drag restored.");
    }

    private static DataGridCell? FindCell(DependencyObject parent)
    {
        if (parent is DataGridCell cell) return cell;
        for (int i = 0; i < VisualTreeHelper.GetChildrenCount(parent); i++)
            if (FindCell(VisualTreeHelper.GetChild(parent, i)) is { } found) return found;
        return null;
    }
}

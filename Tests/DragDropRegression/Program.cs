using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using Chappy.Wpf.Controls.Behaviors;
using FastExplorer.ViewModels.Pages;

internal static class Program
{
    [STAThread]
    private static void Main()
    {
        var noOp = typeof(ExplorerPageViewModel).GetMethod("IsNoOpDrop", BindingFlags.Static | BindingFlags.NonPublic)!;
        var cases = new (string Source, string Destination, bool Expected)[]
        {
            (@"D:\Test\file.txt", @"D:\Test", true),
            (@"D:\Test\file.txt", @"d:\TEST\", true),
            (@"D:\Test\file.txt", @"D:\Test\Sub\..", true),
            (@"D:\Test\Folder\", @"D:\Test", true),
            (@"D:\Test\Folder", @"d:\test\folder\", true),
            (@"D:\file.txt", @"D:\", true),
            (@"D:\Test\file.txt", @"D:\Test\Sub", false),
            (@"D:\Test\file.txt", @"D:\Other", false),
            (@"D:\Test\file.txt", @"C:\Test", false),
            (@"\\server\share\Test\file.txt", @"\\server\share\Test\", true),
        };
        foreach (var test in cases)
        {
            Assert((bool)noOp.Invoke(null, [test.Source, test.Destination])! == test.Expected,
                $"Drop path: {test.Source} -> {test.Destination}");
        }

        // Raise real WPF routed events: an external drop must not reach a second handler.
        CheckDrop(DataFormats.FileDrop, useDelegate: true);
        CheckDrop("FileSystemItem", useDelegate: true);
        CheckDrop(DataFormats.FileDrop, useDelegate: false);
        CheckDrop("FileSystemItems", useDelegate: false);
        Console.WriteLine("PASS: 10 path cases and 4 WPF drop routing cases.");
    }

    private static void CheckDrop(string format, bool useDelegate)
    {
        var grid = new DataGrid();
        int delegates = 0, downstream = 0, completions = 0;
        DataGridDragDropBehavior.SetIsEnabled(grid, true);
        try
        {
            if (useDelegate)
                DataGridDragDropBehavior.SetDropHandler(grid, (_, _) => delegates++);
            DataGridDragDropBehavior.SetOnDropComplete(grid, () => completions++);
            grid.Drop += (_, _) => downstream++;
            var data = new DataObject();
            data.SetData(format, new[] { @"D:\Test\file.txt" });
            var args = (DragEventArgs)Activator.CreateInstance(typeof(DragEventArgs),
                BindingFlags.Instance | BindingFlags.NonPublic, null,
                [data, DragDropKeyStates.None, DragDropEffects.Move | DragDropEffects.Copy, grid, new Point()], null)!;
            args.RoutedEvent = DragDrop.DropEvent;
            grid.RaiseEvent(args);
            Assert(delegates == (useDelegate ? 1 : 0), $"Delegate count: {format}");
            Assert(downstream == (useDelegate ? 0 : 1), $"Downstream count: {format}");
            Assert(completions == (useDelegate ? 1 : 0), $"Completion count: {format}");
            Assert(args.Handled == useDelegate, $"Handled: {format}");
        }
        finally
        {
            DataGridDragDropBehavior.SetIsEnabled(grid, false);
        }
    }

    private static void Assert(bool condition, string message)
    {
        if (!condition) throw new InvalidOperationException(message);
    }
}

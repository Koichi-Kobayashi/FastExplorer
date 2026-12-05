using System.Collections;
using System.IO;
using System.Reflection;
using System.Windows;
using FastExplorer.Models;
using FastExplorer.Views.Pages;

internal static partial class Program
{
    private static void CheckFastGridFileDragDrop(ExplorerPage page, ExplorerTab tab, FrameworkElement trial, string folder)
    {
        const BindingFlags hiddenStatic = BindingFlags.NonPublic | BindingFlags.Static;
        var gridType = trial.GetType();
        var source = (IReadOnlyList<FileSystemItem>)gridType.GetProperty("ItemsSource")!.GetValue(trial)!;
        var getBounds = gridType.GetMethod("GetVisibleCellBounds")!;
        var hitName = typeof(ExplorerPage).GetMethod("HitDetailsFileName", hiddenStatic)!;
        var getDestination = typeof(ExplorerPage).GetMethod("GetDetailsDropDestination", hiddenStatic)!;
        var buildData = typeof(ExplorerPage).GetMethod("BuildDetailsDragPayload", hiddenStatic)!;
        var drop = typeof(ExplorerPage).GetMethod("DropFileItemsAsync", BindingFlags.Instance | BindingFlags.NonPublic)!;
        var columns = (IList)gridType.GetProperty("Columns")!.GetValue(trial)!;
        var folderRow = Row("subfolder");
        var firstRow = Row("item0.txt");
        var secondRow = Row("item1.txt");
        var first = source[firstRow];
        var second = source[secondRow];
        var destination = source[folderRow].FullPath;
        gridType.GetMethod("ScrollToOffsets")!.Invoke(trial, [0d, 0d]);
        trial.UpdateLayout();
        Pump();

        Assert(trial.AllowDrop, "The trial control receives WPF file drops.");
        Assert((int)hitName.Invoke(null, [trial, Cell(folderRow, 0)])! == folderRow &&
            (int)hitName.Invoke(null, [trial, Cell(folderRow, 1)])! == -1,
            "Only the name cell starts a file drag; the adjacent cell remains available for marquee selection.");
        Assert(Destination(Cell(folderRow, 0)) == destination && Destination(Cell(folderRow, 1)) == folder &&
            Destination(Cell(firstRow, 0)) == folder && Destination(new Point(trial.ActualWidth - 35, 41)) == folder &&
            Destination(new Point(15, 10)) is null,
            "The folder name targets that folder, the body targets the current folder, and the header rejects a drop.");

        var move = columns.GetType().GetMethod("Move")!;
        move.Invoke(columns, [1, 2]);
        try
        {
            Pump();
            Assert(Destination(Cell(folderRow, 0)) == destination && Destination(Cell(folderRow, 1)) == folder,
                "Reordering metadata columns preserves the Name cell's folder drop target.");
        }
        finally { move.Invoke(columns, [2, 1]); }
        Pump();

        gridType.GetMethod("SetSelectedRows")!.Invoke(trial, [new[] { firstRow, secondRow }, secondRow]);
        var multiple = Payload(firstRow);
        Assert(Paths(multiple).SequenceEqual(new[] { first.FullPath, second.FullPath }, StringComparer.OrdinalIgnoreCase),
            "Dragging a selected name exposes all selected paths through the native FileDrop format.");
        Assert(Paths(Payload(folderRow)).SequenceEqual([destination]), "An unselected folder produces a single shell path.");

        Assert(Transfer(multiple, folder, DragDropKeyStates.None, out var noEffect) == false && noEffect == DragDropEffects.None,
            "Dropping back in the source folder does not duplicate files.");
        Assert(Transfer(multiple, destination, DragDropKeyStates.ControlKey, out var copyEffect) && copyEffect == DragDropEffects.Copy &&
            File.Exists(first.FullPath) && File.Exists(second.FullPath) &&
            File.Exists(Path.Combine(destination, first.Name)) && File.Exists(Path.Combine(destination, second.Name)),
            "Ctrl-drop copies both real files to the target folder and keeps the originals.");

        var externalPath = Path.Combine(destination, "external-drop.txt");
        var movedPath = Path.Combine(folder, "external-drop.txt");
        File.WriteAllText(externalPath, "External file drop");
        var external = new DataObject(DataFormats.FileDrop, new[] { externalPath });
        Assert(Transfer(external, folder, DragDropKeyStates.ShiftKey, out var externalEffect) &&
            externalEffect == DragDropEffects.None && !File.Exists(externalPath) && File.ReadAllText(movedPath) == "External file drop",
            "A shell-only payload moves the real file and leaves ownership of the move with FastExplorer.");

        int Row(string name) => Enumerable.Range(0, source.Count).First(index => source[index].Name == name);
        Point Cell(int row, int column)
        {
            var bounds = (Rect)getBounds.Invoke(trial, [row, column])!;
            return new Point(bounds.Left + 8, bounds.Top + 8);
        }

        string? Destination(Point point) => (string?)getDestination.Invoke(null, [trial, source, tab.ViewModel, point]);
        IDataObject Payload(int row) => (IDataObject)buildData.Invoke(null, [trial, tab.ViewModel, source, row])!;
        static string[] Paths(IDataObject data) => (string[])data.GetData(DataFormats.FileDrop, false)!;

        bool Transfer(IDataObject data, string target, DragDropKeyStates keys, out DragDropEffects reportedEffect)
        {
            object?[] args = [data, target, keys, DragDropEffects.Copy | DragDropEffects.Move, null];
            var task = (Task<bool>)drop.Invoke(page, args)!;
            reportedEffect = (DragDropEffects)args[4]!;
            Await(task);
            return task.GetAwaiter().GetResult();
        }
    }
}

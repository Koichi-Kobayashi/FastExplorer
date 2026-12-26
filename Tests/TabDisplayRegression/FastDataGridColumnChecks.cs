using System.Collections;
using System.ComponentModel;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Input;

using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;

internal static partial class Program
{
    private static void CheckFastGridColumns(Window window, FrameworkElement trial, ExplorerTab tab,
        ListCollectionView view, WindowSettingsService service)
    {
        const BindingFlags hidden = BindingFlags.Instance | BindingFlags.NonPublic;
        var type = trial.GetType();
        var model = tab.ViewModel;
        var columns = (IList)Property("Columns")!;
        var name = columns[0]!;
        var size = columns[1]!;
        var fileType = columns[2]!;
        var tags = columns[4]!;
        Assert(columns.Cast<object>().Select(Id).SequenceEqual(["name", "size", "type", "modified", "tags"]),
            "The trial uses the standard detail column order and draws the icon in the name column.");
        Assert(Read(fileType, new FileSystemItem { Extension = ".txt" }) == ".txt" &&
            Read(tags, new FileSystemItem { TagsText = "重要, 確認済み" }) == "重要, 確認済み",
            "The type and tags columns read the extension and tag names from the existing file model.");
        var iconSize = name.GetType().GetProperty("LeadingImageSize")!;
        Assert(name.GetType().GetProperty("LeadingImageSelector")!.GetValue(name) is Delegate,
            "The name column reserves space for the Shell icon.");
        var getTextBounds = type.GetMethod("GetVisibleCellTextBounds")!;

        var settings = service.GetSettings();
        var previousLines = (settings.ShowHorizontalGridLines, settings.ShowVerticalGridLines);
        try
        {
            foreach (var (horizontal, vertical, expected) in new[]
            {
                (false, false, DataGridGridLinesVisibility.None), (true, false, DataGridGridLinesVisibility.Horizontal),
                (false, true, DataGridGridLinesVisibility.Vertical), (true, true, DataGridGridLinesVisibility.All)
            })
            {
                service.SetGridLines(horizontal, vertical);
                Pump();
                Assert(Equals(Property("GridLinesVisibility"), expected) && Equals(Property("ShowHeaderColumnSeparators"), true),
                    "Header separators remain visible while detail rows follow the grid line settings.");
            }
        }
        finally { service.SetGridLines(previousLines.Item1, previousLines.Item2); }

        var zoom = typeof(ExplorerPage).GetMethod("TryZoomFastDetails", BindingFlags.NonPublic | BindingFlags.Static)!;
        var originalSize = model.DetailsIconSize;
        var originalHeight = model.ListViewItemHeight;
        var originalDensity = model.DisplayDensity;
        Assert(!(bool)zoom.Invoke(null, [model, ModifierKeys.None, 120])!, "Unmodified wheel movement does not zoom.");
        Assert((bool)zoom.Invoke(null, [model, ModifierKeys.Control, 120])!, "Ctrl+wheel up is handled.");
        Pump();
        Assert((double)iconSize.GetValue(name)! > originalSize && (double)Property("RowHeight")! > originalHeight &&
            Equals(trial.GetValue(Control.FontSizeProperty), model.ListViewFontSize), "Zoom changes text, row height and the name icon.");
        var enlarged = (double)Property("RowHeight")!;
        Assert((bool)zoom.Invoke(null, [model, ModifierKeys.Control, -120])!, "Ctrl+wheel down is handled.");
        Pump();
        Assert((double)Property("RowHeight")! < enlarged, "Ctrl+wheel down shrinks the detail list.");
        model.ApplyDisplayDensity(originalDensity);

        window.Width = 1350;
        window.Activate();
        trial.Focus();
        type.GetMethod("ScrollToOffsets")!.Invoke(trial, [0d, 0d]);
        window.UpdateLayout();
        Pump();
        var cell = (Rect)type.GetMethod("GetVisibleCellBounds")!.Invoke(trial, [0, 0])!;
        var text = (Rect)getTextBounds.Invoke(trial, [0, 0])!;
        Assert(text.Left > cell.Left && text.Right == cell.Right, "The editor can align with the text beside the icon.");

        var begin = type.GetMethod("TryBeginColumnHeaderPress", hidden)!;
        var update = type.GetMethod("UpdateColumnHeaderPress", hidden)!;
        var finish = type.GetMethod("CompleteColumnHeaderPress", hidden)!;
        var headerPress = type.GetField("headerPress", hidden)!;
        var far = new Point(480, 12);
        var near = new Point(365, 12);
        var drag = Begin(far);
        update.Invoke(trial, [drag, near]);
        Await((Task)finish.Invoke(trial, [drag, near])!);
        Pump();
        Assert(ReferenceEquals(columns[0], name) && ReferenceEquals(columns[1], fileType) && ReferenceEquals(columns[2], size) && model.SortColumn == "Name",
            "Dragging a header moves the column without changing the sort or displacing Name.");

        var fileA = (FileSystemItem)view.GetItemAt(2);
        var fileB = (FileSystemItem)view.GetItemAt(3);
        type.GetMethod("SetSelectedRows")!.Invoke(trial, [new[] { 2, 3 }, 3]);
        Sort(ListSortDirection.Ascending);
        Sort(ListSortDirection.Descending);
        Assert(view.IndexOf(fileA) > view.IndexOf(fileB), "The existing FastExplorer comparison orders size ties naturally.");
        Assert(model.SelectedItems.Count == 2 && model.SelectedItems.Contains(fileA) && model.SelectedItems.Contains(fileB) &&
            ReferenceEquals(model.SelectedItem, fileB), "Sorting preserves selected items and the primary item.");
        var move = columns.GetType().GetMethod("Move")!;
        move.Invoke(columns, [1, 2]);
        Pump();
        CheckSort(2, fileType, nameof(FileSystemItem.Extension));
        CheckSort(4, tags, nameof(FileSystemItem.TagsText));
        model.SortByColumn("Name");
        Await(model.PendingSort);
        Pump();

        object Begin(Point position)
        {
            Assert((bool)begin.Invoke(trial, [position])!, "The header press is accepted.");
            if (headerPress.GetValue(trial) is { } captured) return captured;
            // A synthetic press does not own the native mouse. Seed the accepted press to exercise the release path.
            var hit = type.GetMethod("HitTestCell")!.Invoke(trial, [position])!;
            var index = (int)hit.GetType().GetProperty("Column")!.GetValue(hit)!;
            var pressType = type.GetNestedType("ColumnHeaderPress", BindingFlags.NonPublic)!;
            var simulated = Activator.CreateInstance(pressType, index, position)!;
            headerPress.SetValue(trial, simulated);
            return simulated;
        }

        void Sort(ListSortDirection expected)
        {
            var bounds = (Rect)type.GetMethod("GetVisibleCellBounds")!.Invoke(trial, [0, columns.IndexOf(size)])!;
            var point = new Point(bounds.Left + 12, 12);
            var press = Begin(point);
            Await((Task)finish.Invoke(trial, [press, point])!);
            Await(model.PendingSort);
            Pump();
            Assert(model.SortColumn == "Size" && Equals(Property("SortIndicatorDirection"), expected) &&
                ReferenceEquals(Property("SortIndicatorColumn"), size), "The header click updates FastExplorer's sort and arrow.");
        }

        void CheckSort(int index, object column, string member)
        {
            var bounds = (Rect)type.GetMethod("GetVisibleCellBounds")!.Invoke(trial, [0, index])!;
            var point = new Point(bounds.Left + 12, 12);
            var press = Begin(point);
            Await((Task)finish.Invoke(trial, [press, point])!);
            Await(model.PendingSort);
            Pump();
            Assert(model.SortColumn == member && ReferenceEquals(Property("SortIndicatorColumn"), column),
                "The added header uses the existing FastExplorer sort and shows its arrow.");
        }

        static string? Read(object column, FileSystemItem item) => (string?)column.GetType()
            .GetMethod("Read", BindingFlags.Instance | BindingFlags.NonPublic)!
            .Invoke(column, [item, System.Globalization.CultureInfo.CurrentCulture, typeof(string)]);

        object? Property(string property) => type.GetProperty(property)!.GetValue(trial);
        static string Id(object column) => (string)column.GetType().GetProperty("AutomationId")!.GetValue(column)!;
    }
}

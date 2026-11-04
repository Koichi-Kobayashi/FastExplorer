using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Threading;
using FastExplorer.Models;

namespace FastExplorer.Helpers;

// Non-name cells remain rectangle-drag origins. Commit their row selection only
// on a click release, after the existing box-selection handlers have completed.
internal sealed class FileListCellClickSelection
{
    private sealed class AnchorState { internal FileSystemItem? Item; internal bool Applying; }
    private static readonly ConditionalWeakTable<DataGrid, AnchorState> Anchors = new();
    private sealed record Press(DataGrid Grid, object Context, FileSystemItem Item, Point Start,
        ModifierKeys Modifiers, FileSystemItem? Anchor, HashSet<FileSystemItem> Selection)
    {
        internal bool Dragged;
    }
    private Press? _press;
    private int _revision;

    private static AnchorState GetAnchor(DataGrid grid) => Anchors.GetValue(grid, owner =>
    {
        var anchor = new AnchorState();
        void Observe()
        {
            if (anchor.Applying || (Keyboard.Modifiers & ModifierKeys.Shift) != 0) return;
            if (owner.CurrentCell.Item is FileSystemItem item && owner.SelectedItems.Contains(item)) anchor.Item = item;
        }
        owner.CurrentCellChanged += (_, _) => Observe();
        owner.SelectionChanged += (_, _) => Observe();
        return anchor;
    });

    internal void Cancel() { _press = null; ++_revision; }

    internal void Begin(DataGrid grid, FileSystemItem item, Point position, ModifierKeys modifiers, bool deferred)
    {
        Cancel();
        var anchor = GetAnchor(grid);
        var previousAnchor = anchor.Item ?? grid.CurrentCell.Item as FileSystemItem ?? grid.SelectedItem as FileSystemItem;
        if ((modifiers & ModifierKeys.Shift) == 0) anchor.Item = item;
        if (deferred)
            _press = new Press(grid, grid.DataContext, item, position, modifiers, previousAnchor,
                grid.SelectedItems.OfType<FileSystemItem>().ToHashSet());
    }

    internal void Move(Point position)
    {
        if (_press is { } press &&
            (Math.Abs(position.X - press.Start.X) >= SystemParameters.MinimumHorizontalDragDistance ||
             Math.Abs(position.Y - press.Start.Y) >= SystemParameters.MinimumVerticalDragDistance)) press.Dragged = true;
    }

    internal void Move(MouseEventArgs e)
    {
        if (_press is { } press) Move(e.GetPosition(press.Grid));
    }

    internal void Release(MouseButtonEventArgs e)
    {
        if (_press is not { } press) return;
        var position = e.GetPosition(press.Grid);
        var hit = press.Grid.InputHitTest(position) as DependencyObject;
        var row = Chappy.Wpf.Controls.Util.VirtualTreeUtil.FindAncestor<DataGridRow>(hit);
        Release(position, row?.Item as FileSystemItem);
    }

    internal void Release(Point position, FileSystemItem? releasedItem)
    {
        if (_press is not { } press) return;
        Move(position);
        _press = null;
        if (press.Dragged || !ReferenceEquals(press.Item, releasedItem)) return;
        int revision = _revision;
        press.Grid.Dispatcher.BeginInvoke(DispatcherPriority.Input, new Action(() =>
        {
            var grid = press.Grid;
            if (revision != _revision || !grid.IsLoaded || !grid.IsVisible || !grid.IsKeyboardFocusWithin ||
                !ReferenceEquals(grid.DataContext, press.Context) || Keyboard.FocusedElement is System.Windows.Controls.Primitives.TextBoxBase) return;
            var items = grid.Items.OfType<FileSystemItem>().ToArray();
            // Recycled files can share an original path. Use the actual item
            // identity within this gesture, and cancel if it has been removed.
            var item = press.Item;
            if (!items.Contains(item)) return;
            var anchor = GetAnchor(grid);
            bool control = (press.Modifiers & ModifierKeys.Control) != 0;
            bool shift = (press.Modifiers & ModifierKeys.Shift) != 0;
            var selected = control ? new HashSet<FileSystemItem>(press.Selection) : new HashSet<FileSystemItem>();
            if (shift)
            {
                int start = Array.IndexOf(items, press.Anchor);
                int end = Array.IndexOf(items, item);
                if (start < 0) start = end;
                for (int i = Math.Min(start, end); i <= Math.Max(start, end); i++) selected.Add(items[i]);
            }
            else if (!control || !selected.Remove(item)) selected.Add(item);
            anchor.Applying = true;
            try
            {
                // Equal selections must not emit a deselection/reselection pair.
                foreach (var removed in grid.SelectedItems.OfType<FileSystemItem>().Where(i => !selected.Contains(i)).ToArray())
                    grid.SelectedItems.Remove(removed);
                foreach (var added in items.Where(i => selected.Contains(i) && !grid.SelectedItems.Contains(i)))
                    grid.SelectedItems.Add(added);
                FileListDirectionalNavigation.FocusItem(grid, item);
                anchor.Item = shift ? press.Anchor ?? item : item;
            }
            finally { anchor.Applying = false; }
        }));
    }
}

using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;

internal static partial class Program
{
    private static void CheckCellClickSelection(WindowSettingsService service)
    {
        foreach (bool split in new[] { false, true })
        foreach (bool recycle in new[] { false, true })
        {
            Console.WriteLine($"Cell clicks: split={split}, recycle={recycle}");
            var vm = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
            var first = Tab("cell-clicks", service); vm.Tabs.Add(first); vm.SelectedTab = first;
            if (split) vm.ToggleSplitPaneCommand.Execute(null);
            var tabs = split ? new[] { vm.SelectedLeftPaneTab!, vm.SelectedRightPaneTab! } : [first];
            foreach (var tab in tabs)
            {
                tab.ViewModel.IsHomePage = false; tab.ViewModel.ViewMode = ViewMode.Details;
                tab.ViewModel.IsRecycleBinView = recycle;
                tab.ViewModel.Items.Clear();
                foreach (int i in Enumerable.Range(0, 12)) tab.ViewModel.Items.Add(new FileSystemItem {
                    Name = $"fixture-{i:00}.txt", FullPath = $"C:\\cell-clicks\\{tab.Id}\\{i}.txt",
                    Extension = ".txt", Size = i, OriginalPath = $"C:\\source\\{i}.txt"
                });
            }
            var page = new ExplorerPage(vm); SetField(page, "_cachedWindowSettingsService", service);
            var window = new Window { Content = page, Width = 1400, Height = 700, Left = -10000, Top = -10000, ShowInTaskbar = false };
            try
            {
                window.Show(); Pump(); vm.IsRowSelectionFirstColumnOnly = true; Pump();
                foreach (var tab in tabs)
                {
                    var grid = Descendants<DataGrid>(page).Single(g => g.IsVisible && g.DataContext == tab);
                    var clicks = (FileListCellClickSelection)GetField(page, "_cellClickSelection")!;
                    var box = Assembly.Load("Chappy.Wpf.Controls").GetType("Chappy.Wpf.Controls.Behaviors.BoxSelectBehavior")!;
                    var boxDown = box.GetMethod("HandleMouseDown", BindingFlags.Static | BindingFlags.NonPublic)!;
                    var clearBox = box.GetMethod("ClearSelection")!;
                    FileSystemItem Item(int index) => (FileSystemItem)grid.Items[index];
                    DataGridCell Cell(int index, string column)
                    {
                        var target = grid.Columns.Single(c => c.SortMemberPath == column);
                        target.Visibility = Visibility.Visible;
                        grid.ScrollIntoView(Item(index), target); grid.UpdateLayout(); Pump();
                        var row = (DataGridRow)grid.ItemContainerGenerator.ContainerFromItem(Item(index));
                        return Descendants<DataGridCell>(row).Single(c => c.Column == target);
                    }
                    Point Start(DataGridCell cell) => cell.TranslatePoint(new Point(cell.ActualWidth / 2, cell.ActualHeight / 2), grid);
                    void Select(int index)
                    {
                        grid.SelectedItems.Clear(); grid.SelectedItem = Item(index);
                        FileListDirectionalNavigation.FocusItem(grid, Item(index)); Pump();
                    }
                    void Click(int index, string column)
                    {
                        var cell = Cell(index, column); var pos = Start(cell);
                        var down = new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Left) { RoutedEvent = Mouse.PreviewMouseDownEvent };
                        typeof(MouseButtonEventArgs).GetProperty(nameof(MouseButtonEventArgs.ClickCount))!.SetValue(down, 1);
                        cell.RaiseEvent(down);
                        // The offscreen window has no physical pointer at this
                        // cell. Supply its real layout position to both gestures.
                        clicks.Begin(grid, Item(index), pos, ModifierKeys.None, true);
                        boxDown.Invoke(null, [grid, down, pos]);
                        Pump(); clicks.Release(pos, Item(index)); clearBox.Invoke(null, [grid]); Pump();
                    }
                    foreach (string column in new[] { "Size", "Extension", "LastModified", "OriginalPath" })
                    {
                        Select(2); Click(4, column);
                        Assert(grid.SelectedItems.Count == 1 && grid.SelectedItem == Item(4), $"{split}/{recycle}/{column}: actual selected item matches click");
                        Assert(tab.ViewModel.SelectedItems.Count == 1 && tab.ViewModel.SelectedItems[0] == Item(4), "Selection synchronizes with the command target");
                        Assert(grid.CurrentCell.Item == Item(4) && grid.IsKeyboardFocusWithin, "Clicked row remains direction-key cursor");
                        var nameCell = Cell(4, "Name");
                        Assert(((DataGridRow)grid.ItemContainerGenerator.ContainerFromItem(Item(4))).IsSelected && nameCell.IsSelected,
                            "Existing name-cell selection trigger receives the real row selection");
                        Assert(grid.SelectionUnit == DataGridSelectionUnit.FullRow && grid.EnableRowVirtualization, "Selection unit and virtualization are unchanged");
                        int selectionChanges = 0;
                        SelectionChangedEventHandler observe = (_, _) => selectionChanges++;
                        grid.SelectionChanged += observe;
                        try { Click(4, column); }
                        finally { grid.SelectionChanged -= observe; }
                        Assert(selectionChanges == 0, $"{split}/{recycle}/{column}: same-row click emits no selection changes");
                    }
                    // Modifier selections use the snapshot from before box selection clears it.
                    var gesture = new FileListCellClickSelection();
                    void Modified(int index, ModifierKeys modifiers)
                    {
                        var cell = Cell(index, "Size"); var pos = Start(cell);
                        gesture.Begin(grid, Item(index), pos, modifiers, true);
                        grid.SelectedItems.Clear(); gesture.Release(pos, Item(index)); Pump();
                    }
                    Select(2); Modified(5, ModifierKeys.Control);
                    Assert(grid.SelectedItems.Count == 2 && grid.SelectedItems.Contains(Item(2)) && grid.SelectedItems.Contains(Item(5)), "Ctrl+click adds to the original selection");
                    Modified(5, ModifierKeys.Control);
                    Assert(grid.SelectedItems.Count == 1 && grid.SelectedItems.Contains(Item(2)), "Ctrl+click toggles an existing member");
                    Modified(8, ModifierKeys.Shift);
                    Assert(grid.SelectedItems.Count == 4 && grid.SelectedItems.Contains(Item(5)) && grid.SelectedItems.Contains(Item(8)), "Shift+click retains its anchor across selection clearing");
                    // Once the pointer crosses the drag threshold, returning it to
                    // the press point must still never commit a simple click.
                    var dragCell = Cell(4, "Size"); var dragPos = Start(dragCell);
                    gesture.Begin(grid, Item(4), dragPos, ModifierKeys.None, true);
                    gesture.Move(new Point(dragPos.X + 20, dragPos.Y + 70));
                    grid.SelectedItems.Clear(); grid.SelectedItems.Add(Item(6)); grid.SelectedItems.Add(Item(7));
                    gesture.Release(dragPos, Item(4)); Pump();
                    Assert(grid.SelectedItems.Count == 2 && grid.SelectedItems.Contains(Item(6)) && grid.SelectedItems.Contains(Item(7)), "Rectangle selection survives release without click selection");
                    gesture.Begin(grid, Item(4), dragPos, ModifierKeys.None, true);
                    gesture.Release(dragPos, Item(4)); gesture.Cancel(); Pump();
                    Assert(grid.SelectedItems.Count == 2, "A newer gesture cancels a queued click commit");
                    if (recycle)
                    {
                        Item(4).FullPath = Item(3).FullPath;
                        Select(3); Click(4, "OriginalPath");
                        Assert(grid.SelectedItems.Count == 1 && ReferenceEquals(grid.SelectedItem, Item(4)),
                            "Recycled entries sharing an original path remain distinct click targets");
                    }
                }
            }
            finally { window.Close(); Pump(); }
        }
    }
}

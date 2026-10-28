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
    private static void CheckDeletedDirectional(WindowSettingsService service, string root)
    {
        foreach (bool split in new[] { false, true })
        foreach (var placement in new[] { TabDisplayMode.Top, TabDisplayMode.Side })
        {
            var vm = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service) { TabDisplayMode = placement };
            var first = Tab("delete-arrows", service); vm.Tabs.Add(first); vm.SelectedTab = first;
            if (split) vm.ToggleSplitPaneCommand.Execute(null);
            var tabs = split ? new[] { vm.SelectedLeftPaneTab!, vm.SelectedRightPaneTab! } : [first];
            foreach (var tab in tabs) { tab.ViewModel.IsHomePage = false; tab.ViewModel.ViewMode = ViewMode.Details; }
            var page = new ExplorerPage(vm); SetField(page, "_cachedWindowSettingsService", service);
            var window = new Window { Content = page, Width = 1200, Height = 650, Left = -10000, Top = -10000, ShowInTaskbar = false };
            try
            {
                window.Show(); Pump();
                foreach (var tab in tabs)
                {
                    var grid = Descendants<DataGrid>(page).Single(g => g.IsVisible && g.DataContext == tab);
                    string label = $"{split}/{placement}/{Array.IndexOf(tabs, tab)}";
                    string Name(object? value) => value is FileSystemItem item ? item.Name : value?.ToString() ?? "null";
                    object State() => typeof(FileListDirectionalNavigation).GetMethod("GetState", BindingFlags.NonPublic | BindingFlags.Static)!.Invoke(null, [grid])!;
                    void Trace(string phase) => Console.WriteLine($"{label}/{phase}: selected={Name(grid.SelectedItem)}, selectedItems={string.Join(',', grid.SelectedItems.Cast<object>().Select(Name))}, cell={Name(grid.CurrentCell.Item)}, current={Name(grid.CurrentItem)}, viewCurrent={Name(tab.ViewModel.FilteredItemsView?.CurrentItem)}, cursor={GetField(State(), "Path")}, focus={Keyboard.FocusedElement}");
                    void Seed(int count = 5)
                    {
                        tab.ViewModel.FilteredItemsView!.Filter = null; tab.ViewModel.Items.Clear();
                        foreach (int i in Enumerable.Range(1, count)) tab.ViewModel.Items.Add(new FileSystemItem {
                            Name = $"{i:0000}.txt", FullPath = $"C:\\{tab.Id}\\{i:0000}.txt", Size = count - i,
                            LastModified = new DateTime(2026, 1, 1).AddDays(i % 17) });
                        Pump();
                    }
                    void Select(int index)
                    {
                        grid.SelectedItems.Clear(); grid.SelectedItem = grid.Items[index];
                        FileListDirectionalNavigation.FocusItem(grid, grid.SelectedItem); Pump();
                    }
                    void Press(Key direction)
                    {
                        // Physical input keeps its original route when preview changes focus.
                        var target = (UIElement)Keyboard.FocusedElement;
                        var key = new KeyEventArgs(Keyboard.PrimaryDevice, PresentationSource.FromVisual(window)!, 0, direction) { RoutedEvent = Keyboard.PreviewKeyDownEvent };
                        target.RaiseEvent(key);
                        // Exercise the production Window recovery as well. This
                        // harness hosts Page directly instead of MainWindow's navigation host.
                        if (!key.Handled && Keyboard.FocusedElement is Window)
                            key.Handled = FileListDirectionalNavigation.RecoverFromWindow(grid, key);
                        if (!key.Handled) { key.RoutedEvent = Keyboard.KeyDownEvent; target.RaiseEvent(key); }
                        Pump();
                    }
                    void CheckCursor(object? expected)
                    {
                        Assert(ReferenceEquals(grid.SelectedItem, expected), label + ": primary selection");
                        Assert(expected == null ? grid.SelectedItems.Count == 0 : grid.SelectedItems.Contains(expected), label + ": selection collection");
                        Assert(expected == null ? !grid.CurrentCell.IsValid : ReferenceEquals(grid.CurrentCell.Item, expected), label + ": current cell");
                        Assert(expected == null ? GetField(State(), "Path") == null : ReferenceEquals(GetField(State(), "Item"), expected), label + ": operation cursor");
                        Assert(expected == null || ReferenceEquals(grid.CurrentItem, expected), label + ": grid currency");
                        Assert(expected == null || ReferenceEquals(tab.ViewModel.FilteredItemsView!.CurrentItem, expected), label + ": view currency");
                        Assert(expected == null || ReferenceEquals(tab.ViewModel.SelectedItem, expected) && tab.ViewModel.SelectedItems.Contains((FileSystemItem)expected), label + ": command target");
                        if (expected != null && grid.ItemContainerGenerator.ContainerFromItem(expected) is DataGridRow row)
                            Assert(row.IsSelected, label + ": blue row uses the real selection");
                    }
                    if (!Environment.GetCommandLineArgs().Contains("--watcher-only"))
                    {
                        foreach (var (count, index) in new[] { (5, 0), (5, 2), (5, 4), (2, 1), (1, 0), (1007, 701) })
                        foreach (var direction in new[] { Key.Up, Key.Down })
                        foreach (bool immediate in new[] { false, true })
                        {
                            Seed(count); Select(index); var removed = (FileSystemItem)grid.SelectedItem; Trace("before removal");
                            Keyboard.Focus(grid); // Existing dialog recovery promotes focus to the grid.
                            tab.ViewModel.Items.Remove(removed);
                            var successor = grid.Items.Count == 0 ? null : grid.Items[Math.Min(index, grid.Items.Count - 1)];
                            if (!immediate) { Pump(); CheckCursor(successor); }
                            int start = successor == null ? -1 : grid.Items.IndexOf(successor);
                            var expected = start < 0 ? null : grid.Items[Math.Clamp(start + (direction == Key.Up ? -1 : 1), 0, grid.Items.Count - 1)];
                            Press(direction); Trace($"first {direction}, immediate={immediate}"); CheckCursor(expected);
                            if (expected != null)
                            {
                                int next = grid.Items.IndexOf(expected);
                                Press(Key.Down); CheckCursor(grid.Items[Math.Min(next + 1, grid.Items.Count - 1)]);
                                Press(Key.Up); CheckCursor(grid.Items[Math.Max(Math.Min(next + 1, grid.Items.Count - 1) - 1, 0)]);
                            }
                        }
                        // A no-dialog update can remove the physically focused cell.
                        Seed(); Select(2);
                        tab.ViewModel.Items.Remove((FileSystemItem)grid.SelectedItem); Pump();
                        CheckCursor(grid.Items[2]); Press(Key.Down); CheckCursor(grid.Items[3]);
                        // Cancellation/failure changes no rows but can leave focus on the grid.
                        Seed(); Select(2); Keyboard.Focus(grid); Press(Key.Down); CheckCursor(grid.Items[3]);

                        Seed(); Select(2); Keyboard.Focus(grid);
                        var deleted = (FileSystemItem)grid.SelectedItem;
                        tab.ViewModel.Items.Remove(deleted); grid.SelectedItem = grid.Items[1]; Pump();
                        CheckCursor(grid.Items[1]); Press(Key.Down); CheckCursor(grid.Items[2]);
                        // Batch deletion and restoration must retain the surviving cursor.
                        Seed(); Select(2); grid.SelectedItems.Add(grid.Items[1]); Keyboard.Focus(grid);
                        var batch = grid.SelectedItems.Cast<FileSystemItem>().ToArray();
                        foreach (var item in batch) tab.ViewModel.Items.Remove(item);
                        Pump(); CheckCursor(grid.Items[1]); var retained = grid.SelectedItem;
                        foreach (var item in batch) tab.ViewModel.Items.Add(item);
                        Pump(); CheckCursor(retained);
                        tab.ViewModel.Items.Remove((FileSystemItem)retained); Pump(); CheckCursor(grid.Items[1]);
                        foreach (string sort in new[] { "Name", "Name", "Size", "LastModified" })
                        {
                            Seed(); tab.ViewModel.SortByColumn(sort); Await(tab.ViewModel.PendingSort); Pump();
                            tab.ViewModel.FilteredItemsView!.Filter = value => ((FileSystemItem)value).Name != "0002.txt";
                            tab.ViewModel.FilteredItemsView.Refresh(); Pump(); Select(1);
                            var sorted = grid.Items.Cast<FileSystemItem>().ToArray(); Keyboard.Focus(grid);
                            tab.ViewModel.Items.Remove(sorted[1]); Pump(); CheckCursor(sorted[2]);
                            Press(Key.Down); CheckCursor(sorted[3]);
                        }
                        // Recycled entries can share both name and original path.
                        Seed(); tab.ViewModel.IsRecycleBinView = true;
                        var recycle = grid.Items.Cast<FileSystemItem>().ToArray();
                        foreach (var item in recycle) { item.FullPath = "C:\\same.txt"; item.Name = "same.txt"; item.DeletedDate = DateTime.Today.AddMinutes(Array.IndexOf(recycle, item)); }
                        Select(2); Keyboard.Focus(grid); tab.ViewModel.Items.Remove(recycle[2]); Pump();
                        CheckCursor(recycle[3]); Press(Key.Down); CheckCursor(recycle[4]); tab.ViewModel.IsRecycleBinView = false;
                        Seed(); Select(2); var old = (FileSystemItem)grid.SelectedItem;
                        var editor = Descendants<TextBox>(page).First(t => t.IsVisible && t.Name.StartsWith("SearchTextBox"));
                        Keyboard.Focus(editor); tab.ViewModel.Items.Remove(old); Pump();
                        Assert(editor.IsKeyboardFocusWithin, label + ": no search focus theft"); CheckCursor(grid.Items[2]);
                        if (split)
                        {
                            Select(1); old = (FileSystemItem)grid.SelectedItem;
                            var other = Descendants<DataGrid>(page).Single(g => g.IsVisible && g.DataContext == tabs.Single(t => t != tab));
                            Keyboard.Focus(other); var selection = other.SelectedItem; var cell = other.CurrentCell;
                            tab.ViewModel.Items.Remove(old); Pump();
                            Assert(other.IsKeyboardFocusWithin && ReferenceEquals(other.SelectedItem, selection) && other.CurrentCell == cell, label + ": opposite pane untouched");
                        }
                    }
                    // Switch tabs through the real templates, including a reused
                    // DataGrid whose DataContext must invalidate the old cursor.
                    // Ctrl navigation can leave the operation cursor on a surviving
                    // row while the selected command target is the row being deleted.
                    Seed(); Select(0); grid.SelectedItem = grid.Items[2];
                    tab.ViewModel.Items.Remove((FileSystemItem)grid.SelectedItem); Pump();
                    CheckCursor(grid.Items[2]); Press(Key.Down); CheckCursor(grid.Items[3]);
                    Seed(); Select(2);
                    var switched = Tab("delete-other-tab", service);
                    switched.ViewModel.IsHomePage = false; switched.ViewModel.ViewMode = ViewMode.Details;
                    foreach (int i in Enumerable.Range(1, 5)) switched.ViewModel.Items.Add(new FileSystemItem {
                        Name = $"other-{i}.txt", FullPath = $"C:\\other-{switched.Id}\\{i}.txt" });
                    void Activate(ExplorerTab value)
                    {
                        if (!split) vm.SelectedTab = value;
                        else if (tab == tabs[0]) vm.SelectedLeftPaneTab = value;
                        else vm.SelectedRightPaneTab = value;
                        Pump();
                        grid = Descendants<DataGrid>(page).Single(g => g.IsVisible && g.DataContext == value);
                    }
                    var tabCollection = !split ? vm.Tabs : tab == tabs[0] ? vm.LeftPaneTabs : vm.RightPaneTabs;
                    tabCollection.Add(switched); Activate(switched); Select(2);
                    var switchedItems = grid.Items.Cast<FileSystemItem>().ToArray(); Keyboard.Focus(grid);
                    switched.ViewModel.Items.Remove(switchedItems[2]); Pump(); Press(Key.Down);
                    Assert(ReferenceEquals(grid.SelectedItem, switchedItems[4]) && ReferenceEquals(grid.CurrentCell.Item, switchedItems[4]),
                        label + ": deletion after tab switch uses the displayed tab");
                    Activate(tab); Keyboard.Focus(grid);
                    int returned = grid.Items.IndexOf(grid.SelectedItem);
                    var returnedNext = grid.Items[Math.Clamp(returned + 1, 0, grid.Items.Count - 1)];
                    Press(Key.Down);
                    Assert(ReferenceEquals(grid.SelectedItem, returnedNext), label + ": returning tab restores its visible operation target");
                    tabCollection.Remove(switched);

                    // Use the real watcher and operation-notification publication,
                    // including its later full refresh, with an actual DataGrid.
                    var directory = System.IO.Path.Combine(root, "watcher-" + tab.Id);
                    System.IO.Directory.CreateDirectory(directory);
                    foreach (int i in Enumerable.Range(1, 5)) System.IO.File.WriteAllText(System.IO.Path.Combine(directory, $"{i:000}.txt"), "fixture");
                    tab.ViewModel.FilteredItemsView!.Filter = null;
                    Await(tab.ViewModel.NavigateToDirectoryAsync(directory));
                    tab.ViewModel.ViewMode = ViewMode.Details; Pump();
                    grid = Descendants<DataGrid>(page).Single(g => g.IsVisible && g.DataContext == tab);
                    Select(2);
                    var victim = (FileSystemItem)grid.SelectedItem;
                    var replacement = grid.Items[3]; Keyboard.Focus(grid);
                    System.IO.File.Move(victim.FullPath, System.IO.Path.Combine(root, tab.Id + ".removed"));
                    tab.ViewModel.QueueFileOperationChanges([victim.FullPath]);
                    WaitForTags(() => grid.Items.Count == 4); Pump(); Trace("operation published"); CheckCursor(replacement);
                    WaitForTags(() => !(bool)GetField(tab.ViewModel, "_refreshPending")! &&
                        !(bool)GetField(tab.ViewModel, "_applyingOperationChanges")! &&
                        (GetField(tab.ViewModel, "_activeNavigationTask") as Task)?.IsCompleted != false);
                    Pump(); Trace("watcher settled"); CheckCursor(replacement);
                    int position = grid.Items.IndexOf(replacement);
                    var nextItem = grid.Items[Math.Min(position + 1, grid.Items.Count - 1)];
                    Press(Key.Down); Trace("watcher first Down"); CheckCursor(nextItem);
                }
            }
            finally { window.Close(); Pump(); }
        }
    }
}

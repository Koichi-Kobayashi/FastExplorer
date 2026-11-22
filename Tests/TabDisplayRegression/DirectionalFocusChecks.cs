using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;

internal static partial class Program
{
    private static void CheckDirectionalFocus(WindowSettingsService service)
    {
        foreach (bool split in new[] { false, true })
        foreach (var placement in new[] { TabDisplayMode.Top, TabDisplayMode.Side })
        foreach (var mode in new[] { ViewMode.Details, ViewMode.List, ViewMode.Tiles, ViewMode.LargeIcons })
        {
            Console.WriteLine($"Directional focus: split={split}, tabs={placement}, view={mode}");
            int count = !split && placement == TabDisplayMode.Top && mode == ViewMode.Details ? 1007 : 37;
            var vm = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service) { TabDisplayMode = placement };
            var first = Tab("arrows", service); vm.Tabs.Add(first); vm.SelectedTab = first;
            if (split) vm.ToggleSplitPaneCommand.Execute(null);
            var tabs = split ? new[] { vm.SelectedLeftPaneTab!, vm.SelectedRightPaneTab! } : [first];
            foreach (var tab in tabs)
            {
                tab.ViewModel.IsHomePage = false; tab.ViewModel.ViewMode = mode;
                tab.ViewModel.Items.Clear();
                foreach (int i in Enumerable.Range(0, count)) tab.ViewModel.Items.Add(new FileSystemItem {
                    Name = $"file-{i:0000}.txt", FullPath = $"C:\\{tab.Id}\\file-{i:0000}.txt",
                    Size = 1007 - i, Extension = i % 2 == 0 ? ".txt" : ".csv", IsDirectory = i == 0,
                    LastModified = new DateTime(2026, 1, 1).AddDays(i % 17)
                });
            }
            var page = new ExplorerPage(vm); SetField(page, "_cachedWindowSettingsService", service);
            var window = new Window { Content = page, Width = 1200, Height = 600, Left = -10000, Top = -10000, ShowInTaskbar = false, Focusable = true };
            try
            {
                window.Show(); Pump();
                foreach (var tab in tabs)
                {
                    var list = Descendants<ItemsControl>(page).Single(c => c.IsVisible && c.DataContext == tab &&
                        (mode == ViewMode.Details ? c is DataGrid : c is ListView));
                    var selector = (Selector)list;
                    string label = $"{split}/{placement}/{mode}/{tab.Title}";
                    bool Navigate(Key key, ModifierKeys mods = ModifierKeys.None) => FileListDirectionalNavigation.HandleFocusedList(page, key, mods);
                    void Background(bool withoutCursor = false)
                    {
                        Keyboard.Focus(list); selector.SelectedItem = null; Pump();
                        if (withoutCursor)
                        {
                            // Simulate a new folder: neither a selected/current cell nor
                            // the previously operated identity exists in this view.
                            if (list is DataGrid grid) grid.CurrentCell = default;
                            string suffix = Guid.NewGuid().ToString("N");
                            foreach (var item in list.Items.OfType<FileSystemItem>()) item.FullPath += suffix;
                        }
                        FileListDirectionalNavigation.PrepareMouse(list, false);
                    }
                    Background(true);
                    Assert(Navigate(Key.Up) && selector.SelectedItem == list.Items[^1], label + ": no cursor Up selects last, including virtualization");
                    Assert(list.IsKeyboardFocusWithin && Keyboard.FocusedElement != list, label + ": last item has physical keyboard focus");
                    Background(true);
                    Assert(Navigate(Key.Down) && selector.SelectedItem == list.Items[0], label + ": no cursor Down selects first");
                    foreach (var key in new[] { Key.Up, Key.Down })
                    foreach (var mods in new[] { ModifierKeys.None, ModifierKeys.Control })
                        Assert(!Navigate(key, mods), label + ": focused item delegates movement and modifiers to WPF");

                    var syncSelection = typeof(ExplorerPage).GetMethod("SyncFileListSelection",
                        System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic)!
                        .CreateDelegate<Action<Selector>>(page);
                    var selectedItems = list is DataGrid rangeGrid ? rangeGrid.SelectedItems : ((ListView)list).SelectedItems;
                    bool Extend(Key key) => FileListDirectionalNavigation.HandleFocusedList(page, key, ModifierKeys.Shift,
                        selectionChanged: syncSelection);
                    void CheckRange(int start, int end)
                    {
                        var expected = list.Items.Cast<object>().Skip(start).Take(end - start + 1).ToHashSet();
                        Assert(expected.SetEquals(selectedItems.Cast<object>()), label + $": selection is {start}..{end}");
                        Assert(expected.SetEquals(tab.ViewModel.SelectedItems), label + ": ViewModel selection is synchronized");
                    }

                    selector.SelectedItem = list.Items[2];
                    FileListDirectionalNavigation.FocusItem(list, list.Items[0]);
                    FileListDirectionalNavigation.PrepareMouse(list, false, (FileSystemItem)list.Items[8]);
                    Assert(Extend(Key.Down), label + ": Shift+Down uses the focused item despite the previous mouse row");
                    int end = list.Items.IndexOf(((FrameworkElement)Keyboard.FocusedElement).DataContext);
                    Assert(mode == ViewMode.LargeIcons ? end > 0 : end == 1, label + $": next visual row has focus (index={end})");
                    CheckRange(0, end);
                    Pump();
                    CheckRange(0, end);
                    Assert(Extend(Key.Up), label + ": reversing Shift shrinks selection");
                    CheckRange(0, 0);

                    if (mode != ViewMode.LargeIcons)
                    {
                        Keyboard.Focus(list);
                        selector.SelectedItem = list.Items[6];
                        Assert(Extend(Key.Up), label + ": Shift+Up restores focus from selection");
                        CheckRange(5, 6);
                        Assert(Extend(Key.Up), label + ": repeated Shift+Up extends from the same anchor");
                        CheckRange(4, 6);
                        Assert(Extend(Key.Down) && Extend(Key.Down) && Extend(Key.Down), label + ": pass the original anchor");
                        CheckRange(6, 7);
                    }

                    if (list is DataGrid dataGrid)
                    {
                        foreach (bool firstColumnOnly in new[] { true, false })
                        foreach (string column in new[] { "Size", "Extension", "LastModified" })
                        {
                            vm.IsRowSelectionFirstColumnOnly = firstColumnOnly;
                            var clicked = (FileSystemItem)list.Items[4];
                            selector.SelectedItem = list.Items[2];
                            FileListDirectionalNavigation.FocusItem(list, list.Items[2]);
                            var targetColumn = dataGrid.Columns.Single(c => c.SortMemberPath == column);
                            targetColumn.Visibility = Visibility.Visible;
                            dataGrid.ScrollIntoView(clicked, targetColumn); dataGrid.UpdateLayout(); Pump();
                            var row = (DataGridRow)dataGrid.ItemContainerGenerator.ContainerFromItem(clicked);
                            var cell = Descendants<DataGridCell>(row).Single(c => c.Column == targetColumn);
                            var press = new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Left) { RoutedEvent = Mouse.PreviewMouseDownEvent };
                            typeof(MouseButtonEventArgs).GetProperty(nameof(MouseButtonEventArgs.ClickCount))!.SetValue(press, 1);
                            cell.RaiseEvent(press);
                            System.Reflection.Assembly.Load("Chappy.Wpf.Controls").GetType("Chappy.Wpf.Controls.Behaviors.BoxSelectBehavior")!.GetMethod("HandleMouseDown", System.Reflection.BindingFlags.Static | System.Reflection.BindingFlags.NonPublic)!
                                .Invoke(null, [dataGrid, press, cell.TranslatePoint(new Point(cell.ActualWidth / 2, cell.ActualHeight / 2), dataGrid)]);
                            Pump(); dataGrid.ReleaseMouseCapture();
                            Assert(dataGrid.CurrentCell.Item == clicked && !Navigate(Key.Up), label + $": {column} click retains clicked row cursor ({firstColumnOnly})");
                            ((UIElement)Keyboard.FocusedElement).RaiseEvent(new KeyEventArgs(Keyboard.PrimaryDevice, PresentationSource.FromVisual(window)!, 0, Key.Up) { RoutedEvent = Keyboard.KeyDownEvent });
                            Pump();
                            Assert(dataGrid.CurrentCell.Item == dataGrid.Items[3], label + ": native Up uses clicked row instead of endpoints");
                            ((UIElement)Keyboard.FocusedElement).RaiseEvent(new KeyEventArgs(Keyboard.PrimaryDevice, PresentationSource.FromVisual(window)!, 0, Key.Down) { RoutedEvent = Keyboard.KeyDownEvent });
                            Pump();
                            Assert(dataGrid.CurrentCell.Item == clicked, label + ": native Down returns to clicked row");
                        }
                        var operated = dataGrid.Items[4];
                        FocusManager.SetFocusedElement(window, window);
                        Keyboard.Focus(window);
                        Assert(Keyboard.FocusedElement == window, label + $": simulate native Window focus loss (actual={Keyboard.FocusedElement})");
                        var recover = new KeyEventArgs(Keyboard.PrimaryDevice, PresentationSource.FromVisual(window)!, 0, Key.Up);
                        Assert(FileListDirectionalNavigation.RecoverFromWindow(dataGrid, recover), label + ": recover only this window's list");
                        Assert(dataGrid.CurrentCell.Item == dataGrid.Items[3], label + ": Window recovery uses last operated row and native Up");
                        FileListDirectionalNavigation.FocusItem(dataGrid, operated);
                    }

                    Background(true);
                    selector.SelectedItem = list.Items[6];
                    if (list is DataGrid selectedGrid) selectedGrid.CurrentCell = default;
                    Assert(!Navigate(Key.Up) && ((FrameworkElement)Keyboard.FocusedElement).DataContext == list.Items[6],
                        label + ": selected item restores cursor when no keyboard/current cell exists");

                    // Focus and selection deliberately identify different items.
                    selector.SelectedItem = list.Items[7];
                    var cursor = (FileSystemItem)list.Items[3];
                    FileListDirectionalNavigation.FocusItem(list, cursor);
                    foreach (string column in new[] { "Name", "Size", "Extension", "LastModified", "LastModified" })
                    {
                        FileListDirectionalNavigation.PrepareMouse(list, true);
                        var restore = FileListDirectionalNavigation.CaptureSort(list);
                        Keyboard.Focus(list);
                        tab.ViewModel.SortByColumn(column);
                        Console.WriteLine($"  Sort {label}/{column}");
                        var deadline = DateTime.UtcNow.AddSeconds(30);
                        while (!tab.ViewModel.PendingSort.IsCompleted && DateTime.UtcNow < deadline) Pump();
                        Assert(tab.ViewModel.PendingSort.IsCompleted, label + ": sort finishes within 30s");
                        tab.ViewModel.PendingSort.GetAwaiter().GetResult(); Pump(); restore(); Pump();
                        Assert(list.IsKeyboardFocusWithin && !Navigate(Key.Up), label + ": sort restores an item cursor");
                        var focused = Keyboard.FocusedElement as FrameworkElement;
                        Assert(focused?.DataContext is FileSystemItem item && item.FullPath == cursor.FullPath,
                            label + ": sort follows actual cursor identity rather than selection or index");
                    }
                    FileListDirectionalNavigation.PrepareMouse(list, true);
                    var staleRestore = FileListDirectionalNavigation.CaptureSort(list);
                    Background(); staleRestore();
                    Assert(Keyboard.FocusedElement == list, label + ": stale sort callback does not restore after background click");
                    var input = Descendants<TextBox>(page).First(t => t.IsVisible && t.Name.StartsWith("SearchTextBox"));
                    Keyboard.Focus(input); staleRestore();
                    Assert(input.IsKeyboardFocusWithin && !Navigate(Key.Up), label + ": search keeps arrow input");

                    // Use the displayed (filtered) collection, never the backing Items.
                    tab.ViewModel.FilteredItemsView!.Filter = value => ((FileSystemItem)value).Name.Contains("000");
                    tab.ViewModel.FilteredItemsView.Refresh(); Pump(); Background(true);
                    Assert(list.Items.Count < count && Navigate(Key.Up) && selector.SelectedItem == list.Items[^1], label + ": filtered last item");
                    tab.ViewModel.Items.Clear(); Pump(); Background();
                    Assert(Navigate(Key.Up) && Navigate(Key.Down) && selector.SelectedItem == null, label + ": empty list contains arrows");
                    tab.ViewModel.Items.Add(cursor); tab.ViewModel.FilteredItemsView.Filter = null; Pump(); Background(true);
                    Assert(Navigate(Key.Up) && selector.SelectedItem == cursor, label + ": one item Up");
                    Background(true); Assert(Navigate(Key.Down) && selector.SelectedItem == cursor, label + ": one item Down");
                }
            }
            finally { window.Close(); Pump(); }
        }
    }
}

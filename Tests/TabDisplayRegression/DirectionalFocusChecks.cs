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
            var vm = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service) { TabDisplayMode = placement };
            var first = Tab("arrows", service); vm.Tabs.Add(first); vm.SelectedTab = first;
            if (split) vm.ToggleSplitPaneCommand.Execute(null);
            var tabs = split ? new[] { vm.SelectedLeftPaneTab!, vm.SelectedRightPaneTab! } : [first];
            foreach (var tab in tabs)
            {
                tab.ViewModel.IsHomePage = false; tab.ViewModel.ViewMode = mode;
                tab.ViewModel.Items.Clear();
                foreach (int i in Enumerable.Range(0, 1007)) tab.ViewModel.Items.Add(new FileSystemItem {
                    Name = $"file-{i:0000}.txt", FullPath = $"C:\\{tab.Id}\\file-{i:0000}.txt",
                    Size = 1007 - i, Extension = i % 2 == 0 ? ".txt" : ".csv", IsDirectory = i == 0,
                    LastModified = new DateTime(2026, 1, 1).AddDays(i % 17)
                });
            }
            var page = new ExplorerPage(vm); SetField(page, "_cachedWindowSettingsService", service);
            var window = new Window { Content = page, Width = 1200, Height = 600, Left = -10000, Top = -10000, ShowInTaskbar = false };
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
                    void Background()
                    {
                        FileListDirectionalNavigation.PrepareMouse(list, false);
                        Keyboard.Focus(list); selector.SelectedItem = null; Pump();
                    }
                    Background();
                    Assert(Navigate(Key.Up) && selector.SelectedItem == list.Items[^1], label + ": no cursor Up selects last, including virtualization");
                    Assert(list.IsKeyboardFocusWithin && Keyboard.FocusedElement != list, label + ": last item has physical keyboard focus");
                    Background();
                    Assert(Navigate(Key.Down) && selector.SelectedItem == list.Items[0], label + ": no cursor Down selects first");
                    foreach (var key in new[] { Key.Up, Key.Down })
                    foreach (var mods in new[] { ModifierKeys.None, ModifierKeys.Shift, ModifierKeys.Control })
                        Assert(!Navigate(key, mods), label + ": focused item delegates movement and modifiers to WPF");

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
                        while (!tab.ViewModel.PendingSort.IsCompleted) Pump();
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
                    tab.ViewModel.FilteredItemsView.Filter = value => ((FileSystemItem)value).Name.Contains("000");
                    tab.ViewModel.FilteredItemsView.Refresh(); Pump(); Background();
                    Assert(list.Items.Count < 1007 && Navigate(Key.Up) && selector.SelectedItem == list.Items[^1], label + ": filtered last item");
                    tab.ViewModel.Items.Clear(); Pump(); Background();
                    Assert(Navigate(Key.Up) && Navigate(Key.Down) && selector.SelectedItem == null, label + ": empty list contains arrows");
                    tab.ViewModel.Items.Add(cursor); tab.ViewModel.FilteredItemsView.Filter = null; Pump(); Background();
                    Assert(Navigate(Key.Up) && selector.SelectedItem == cursor, label + ": one item Up");
                    Background(); Assert(Navigate(Key.Down) && selector.SelectedItem == cursor, label + ": one item Down");
                }
            }
            finally { window.Close(); Pump(); }
        }
    }
}

using System.Collections;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Data;
using System.Windows.Input;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;

internal static partial class Program
{
    private static void CheckSelectAll(WindowSettingsService service)
    {
        var owner = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
        var initial = Tab("Select all", service);
        owner.Tabs.Add(initial); owner.SelectedTab = initial;
        var page = new ExplorerPage(owner);
        SetField(page, "_cachedWindowSettingsService", service);
        var window = new Window { Content = page, Width = 1200, Height = 600, Left = -10000, Top = -10000, ShowActivated = false, ShowInTaskbar = false };
        bool SelectAll(ExplorerPage scope, Key key = Key.A, ModifierKeys modifiers = ModifierKeys.Control) =>
            (bool)typeof(ExplorerPage).GetMethod("TrySelectAllShortcut", System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic)!
                .Invoke(scope, [key, modifiers])!;
        IList Selection(ItemsControl control) => control is DataGrid grid ? grid.SelectedItems : ((ListView)control).SelectedItems;
        try
        {
            window.Show(); Pump();
            foreach (bool split in new[] { false, true })
            {
                if (split) { owner.ToggleSplitPaneCommand.Execute(null); Pump(); }
                var tabs = split ? new[] { owner.SelectedLeftPaneTab!, owner.SelectedRightPaneTab! } : new[] { initial };
                foreach (var tab in tabs)
                {
                    tab.ViewModel.IsHomePage = false;
                    SetField(tab.ViewModel, "_isBulkUpdatingItems", true);
                    tab.ViewModel.Items.Clear();
                    foreach (var item in Enumerable.Range(0, 1005).Select(i =>
                        new FileSystemItem { Name = $"item-{i:0000}.txt", FullPath = $"C:\\select-all\\{tab.Title}\\item-{i:0000}.txt", IsDirectory = i % 3 == 0 })) tab.ViewModel.Items.Add(item);
                    SetField(tab.ViewModel, "_isBulkUpdatingItems", false);
                    tab.ViewModel.FilteredItemsView!.Refresh();
                }
                foreach (var placement in new[] { TabDisplayMode.Top, TabDisplayMode.Side })
                foreach (var mode in Enum.GetValues<ViewMode>())
                {
                    Console.WriteLine($"Select-all: split={split}, tabs={placement}, view={mode}");
                    owner.ChangeTabDisplayModeCommand.Execute(placement);
                    foreach (var tab in tabs) tab.ViewModel.ViewMode = mode;
                    Pump();
                    foreach (var tab in tabs)
                    {
                        var control = Descendants<ItemsControl>(page).Single(c => c.IsVisible && ReferenceEquals(c.DataContext, tab) && c is DataGrid or ListView);
                        var other = tabs.Where(t => t != tab).Select(t => t.ViewModel.SelectedItems.ToArray()).ToArray();
                        control.Focus(); Keyboard.Focus(control); Pump();
                        Assert(control.IsKeyboardFocusWithin, "Select-all list owns keyboard focus");
                        Selection(control).Clear();
                        if (split) owner.ActivePane = tab == tabs[0] ? 2 : 0; // deliberately stale
                        int changes = 0;
                        SelectionChangedEventHandler changed = (_, _) => changes++;
                        control.AddHandler(Selector.SelectionChangedEvent, changed);
                        Assert(SelectAll(page), $"{split}/{placement}/{mode}: Ctrl+A handled");
                        Assert(Selection(control).Count == 1005 && tab.ViewModel.SelectedItems.Count == 1005, $"{split}/{placement}/{mode}/{tab.Title}: all mixed/offscreen items: control={Selection(control).Count}, VM={tab.ViewModel.SelectedItems.Count}, items={control.Items.Count}, source={tab.ViewModel.Items.Count}");
                        Assert(changes == 1, "Bulk select raises one selection notification");
                        Assert(tab.ViewModel.StatusSelectionText.Contains("1005") || tab.ViewModel.StatusSelectionText.Contains("1,005"), "Selected status count matches");
                        Assert(SelectAll(page) && Selection(control).Count == 1005, "Repeated select-all is idempotent");
                        control.RemoveHandler(Selector.SelectionChangedEvent, changed);
                        if (split) Assert(tabs.Single(t => t != tab).ViewModel.SelectedItems.SequenceEqual(other[0]), "Other pane selection is unchanged");
                        if (control is DataGrid grid)
                        {
                            Assert(grid.EnableRowVirtualization && grid.EnableColumnVirtualization && VirtualizingPanel.GetIsVirtualizing(grid), "DataGrid virtualization stays enabled");
                            Assert(grid.ItemContainerGenerator.ContainerFromIndex(900) == null, "Offscreen selection does not realize distant rows");
                        }
                        Selection(control).Clear(); Selection(control).Add(control.Items[1]);
                        Assert(SelectAll(page) && Selection(control).Count == 1005, "Partial selection expands");
                        var view = (ICollectionView)control.ItemsSource;
                        view.Filter = item => ((FileSystemItem)item).Name.EndsWith("0.txt");
                        view.SortDescriptions.Add(new SortDescription(nameof(FileSystemItem.Name), ListSortDirection.Descending));
                        Assert(SelectAll(page) && Selection(control).Count == control.Items.Count && Selection(control).Count < 1005, "Filtered/sorted view only selects matching items");
                        Assert(tab.ViewModel.SelectedItems.All(i => view.Contains(i)), "Filtered-out items never reach operations");
                        view.Filter = item => ((FileSystemItem)item).Name == "item-0001.txt";
                        Assert(SelectAll(page) && Selection(control).Count == 1, "Single matching item");
                        view.Filter = _ => false;
                        Assert(SelectAll(page) && Selection(control).Count == 0 && tab.ViewModel.SelectedItems.Count == 0, "Empty view");
                        view.Filter = null; view.SortDescriptions.Clear();
                        ((Selector)control).SelectedItem = control.Items[3];
                        Assert(SelectAll(page) && !SelectAll(page, modifiers: ModifierKeys.Control | ModifierKeys.Shift), "Only exact Ctrl+A is handled");
                        var escape = new KeyEventArgs(Keyboard.PrimaryDevice, PresentationSource.FromVisual(window)!, 0, Key.Escape) { RoutedEvent = Keyboard.PreviewKeyDownEvent };
                        control.RaiseEvent(escape);
                        Assert(Selection(control).Count == 0 && tab.ViewModel.SelectedItems.Count == 0, "Esc clears bulk selection");
                        ((Selector)control).SelectedItem = control.Items[2];
                        Assert(Selection(control).Count == 1 && tab.ViewModel.SelectedItems.Count == 1, "Ordinary selection replaces bulk selection");
                        if (control is DataGrid sortedGrid)
                        {
                            foreach (var path in new[] { "Name", "Size", "LastModified", "Extension" })
                            for (int direction = 0; direction < 2; direction++)
                            {
                                sortedGrid.ScrollIntoView(sortedGrid.Items[0]); sortedGrid.UpdateLayout();
                                var cell = Descendants<DataGridCell>(sortedGrid).First(c => c.IsVisible);
                                Keyboard.Focus(cell); Pump();
                                Assert(sortedGrid.IsKeyboardFocusWithin, "Sort starts with focus inside the actual grid");
                                var selectedRows = new[] { sortedGrid.Items[0], sortedGrid.Items[2] };
                                sortedGrid.SelectedItems.Clear();
                                foreach (var row in selectedRows) sortedGrid.SelectedItems.Add(row);
                                var args = new DataGridSortingEventArgs(sortedGrid.Columns.First(c => c.SortMemberPath == path));
                                typeof(ExplorerPage).GetMethod("FileDataGrid_Sorting", System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic)!
                                    .Invoke(page, [sortedGrid, args]);
                                Await((Task)typeof(ExplorerViewModel).GetProperty("PendingSort", System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic)!.GetValue(tab.ViewModel)!); Pump();
                                Assert(sortedGrid.IsKeyboardFocusWithin, $"{split}/{placement}/{path}/{direction}: sorting retains list keyboard focus");
                                Assert(sortedGrid.SelectedItems.Count == selectedRows.Length && selectedRows.All(sortedGrid.SelectedItems.Contains),
                                    $"{split}/{placement}/{path}/{direction}: sorting retains both selected rows");
                                Assert(SelectAll(page) && Selection(control).Count == control.Items.Count,
                                    "Ctrl+A immediately after actual ViewModel sorting selects all 1,005 items");
                            }
                            if (split) Assert(tabs.Single(t => t != tab).ViewModel.SelectedItems.SequenceEqual(other[0]), "Sorting and Ctrl+A leave the opposite pane selection unchanged");
                            Selection(control).Clear(); ((Selector)control).SelectedItem = control.Items[2];
                        }
                        // Real editor focus must retain the routed text SelectAll command.
                        var editor = Descendants<TextBox>(page).First(t => t.IsVisible && t.Focusable);
                        editor.Text = "address search text"; editor.Focus(); Keyboard.Focus(editor); Pump();
                        Assert(!SelectAll(page), "Address/search inputs retain Ctrl+A");
                        ApplicationCommands.SelectAll.Execute(null, editor);
                        Assert(editor.SelectionLength == editor.Text.Length && Selection(control).Count == 1, "Text select-all leaves files untouched");
                    }
                }
            }
            // Another window's keyboard focus is outside this page's route.
            var externalList = new ListView { SelectionMode = SelectionMode.Extended, ItemsSource = new[] { "a", "b" } };
            var external = new Window { Content = externalList, Width = 300, Height = 200, Left = -10000, Top = -10000, ShowInTaskbar = false };
            try
            {
                external.Show(); externalList.Focus(); Keyboard.Focus(externalList); Pump();
                Assert(!SelectAll(page) && externalList.SelectedItems.Count == 0, "Other window focus cannot select this page");
            }
            finally { external.Close(); }
        }
        finally { window.Close(); Pump(); }
    }
}

using System.ComponentModel;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Data;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Media;

internal static partial class Program
{
    private sealed record NavigationItem(string Name);
    private static void CheckBoundaryNavigation()
    {
        var handle = typeof(FastExplorer.App).Assembly.GetType("FastExplorer.Helpers.FileListBoundaryNavigation")!
            .GetMethod("Handle", BindingFlags.Static | BindingFlags.NonPublic)!;
        bool Navigate(ItemsControl view, Key key, ModifierKeys modifiers = ModifierKeys.None)
            => (bool)handle.Invoke(null, [view, key, modifiers])!;
        foreach (bool details in new[] { false, true })
        {
            var rows = Enumerable.Range(0, 200).Select(i => new NavigationItem($"Item{i:000}")).ToArray();
            var collection = CollectionViewSource.GetDefaultView(rows);
            ItemsControl view;
            if (details)
            {
                var grid = new DataGrid { AutoGenerateColumns = false, CanUserAddRows = false, SelectionMode = DataGridSelectionMode.Extended, RowHeight = 25 };
                grid.Columns.Add(new DataGridTextColumn { Binding = new Binding("Name"), Width = 800 });
                view = grid;
            }
            else view = new ListView { SelectionMode = SelectionMode.Extended, DisplayMemberPath = "Name" };
            view.ItemsSource = collection;
            VirtualizingPanel.SetIsVirtualizing(view, true);
            VirtualizingPanel.SetVirtualizationMode(view, VirtualizationMode.Recycling);
            var otherPane = new ListView { ItemsSource = new[] { "other-a", "other-b" }, SelectedIndex = 1 };
            var text = new TextBox { Text = "path or search text" };
            var root = new DockPanel();
            DockPanel.SetDock(text, Dock.Bottom); root.Children.Add(text);
            DockPanel.SetDock(otherPane, Dock.Right); otherPane.Width = 80; root.Children.Add(otherPane); root.Children.Add(view);
            using var host = new HwndSource(new HwndSourceParameters("Boundary navigation regression") { Width = 430, Height = 250, WindowStyle = unchecked((int)0x80000000) });
            host.RootVisual = root; root.Measure(new Size(430, 250)); root.Arrange(new Rect(0, 0, 430, 250)); root.UpdateLayout(); Pump();
            view.Focus(); Keyboard.Focus(view);
            Assert(view.IsKeyboardFocusWithin, "The test list must have keyboard focus.");
            Assert(Navigate(view, Key.End) && ((Selector)view).SelectedItem == view.Items[^1], "End did not select the last displayed item.");
            Pump();
            var last = (FrameworkElement)view.ItemContainerGenerator.ContainerFromItem(view.Items[^1]);
            Assert(last != null && last.IsKeyboardFocusWithin, "Virtualized last item did not receive focus.");
            Assert(last!.TranslatePoint(new Point(0, 0), view).Y >= 0 && last.TranslatePoint(new Point(0, 0), view).Y < view.ActualHeight, "The last item was not scrolled into the visible viewport.");
            Assert(Navigate(view, Key.Home) && ((Selector)view).SelectedItem == view.Items[0], "Home did not select the first item.");
            Assert(otherPane.SelectedIndex == 1, "Navigation changed the other pane.");
            var selected = details ? ((DataGrid)view).SelectedItems : ((ListView)view).SelectedItems;
            selected.Add(view.Items[1]);
            Assert(Navigate(view, Key.End, ModifierKeys.Control) && selected.Count == 1 && selected.Contains(view.Items[^1]), "Ctrl+End did not clear multi-selection.");
            Navigate(view, Key.Home);
            Assert(Navigate(view, Key.End, ModifierKeys.Shift) && selected.Count == 200, "Shift+End did not select from the anchor to the end.");
            Assert(Navigate(view, Key.Home, ModifierKeys.Shift) && selected.Count == 1 && selected.Contains(view.Items[0]), "Shift+Home did not retain the original anchor.");
            collection.SortDescriptions.Add(new SortDescription("Name", ListSortDirection.Descending));
            Navigate(view, Key.Home);
            Assert(((NavigationItem)((Selector)view).SelectedItem).Name == "Item199", "Home ignored descending display order.");
            collection.Filter = item => ((NavigationItem)item).Name.EndsWith('0');
            Navigate(view, Key.End);
            Assert(((NavigationItem)((Selector)view).SelectedItem).Name == "Item000" && selected.Count == 1, "End ignored filtered display order.");
            text.Focus(); Keyboard.Focus(text);
            var before = ((Selector)view).SelectedItem;
            Assert(!Navigate(view, Key.Home) && ((Selector)view).SelectedItem == before, "Path/search editing was intercepted.");
            view.Focus(); Keyboard.Focus(view);
            Assert(!Navigate(view, Key.Down) && !Navigate(view, Key.PageDown) && !Navigate(view, Key.F2), "Existing keys were intercepted.");
            collection.Filter = _ => false;
            Assert(Navigate(view, Key.Home) && Navigate(view, Key.End), "Empty lists must handle boundary keys safely.");
            collection.Filter = item => ((NavigationItem)item).Name == "Item100";
            Assert(Navigate(view, Key.Home) && Navigate(view, Key.End) && ((NavigationItem)((Selector)view).SelectedItem).Name == "Item100", "Single item navigation failed.");
            if (view is DataGrid editingGrid)
            {
                Assert(editingGrid.BeginEdit(), "The rename-style cell must enter text editing."); Pump();
                var editor = Children<TextBox>(editingGrid).Single(); editor.Focus(); Keyboard.Focus(editor);
                Assert(editingGrid.IsKeyboardFocusWithin && !Navigate(editingGrid, Key.Home) && !Navigate(editingGrid, Key.End), "Home/End in an editing TextBox was intercepted.");
                editingGrid.CancelEdit();
            }
            host.RootVisual = null; Pump();
        }
        Console.WriteLine("PASS: ListView/DataGrid Home/End, Ctrl/Shift, virtualization, display order/filter, independent panes, text focus and existing keys.");
    }
}

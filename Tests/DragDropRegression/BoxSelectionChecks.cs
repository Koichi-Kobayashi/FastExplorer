using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Media;
using Chappy.Wpf.Controls.Behaviors;

internal static partial class Program
{
    private static IEnumerable<T> Descendants<T>(DependencyObject parent) where T : DependencyObject
    {
        for (int i = 0; i < VisualTreeHelper.GetChildrenCount(parent); i++)
        {
            var child = VisualTreeHelper.GetChild(parent, i);
            if (child is T found) yield return found;
            foreach (var nested in Descendants<T>(child)) yield return nested;
        }
    }

    private static void CheckBoxSelectionStart()
    {
        foreach (bool details in new[] { false, true })
        {
            ItemsControl view;
            if (details)
            {
                var grid = new DataGrid { AutoGenerateColumns = false, CanUserAddRows = false, RowHeight = 25 };
                grid.Columns.Add(new DataGridTextColumn { Header = "Name", Binding = new System.Windows.Data.Binding("Name"), Width = 800 });
                BoxSelectBehavior.SetIsEnabled(grid, true); view = grid;
            }
            else
            {
                var list = new ListView(); var columns = new GridView();
                columns.Columns.Add(new GridViewColumn { Header = "Name", DisplayMemberBinding = new System.Windows.Data.Binding("Name"), Width = 800 });
                list.View = columns; view = list;
            }
            view.ItemsSource = new[] { new { Name = "selected.txt" } };
            ScrollViewer.SetHorizontalScrollBarVisibility(view, ScrollBarVisibility.Auto);
            using var host = new HwndSource(new HwndSourceParameters("Box selection regression") { Width = 400, Height = 250, WindowStyle = unchecked((int)0x80000000) });
            host.RootVisual = view; view.Measure(new Size(400, 250)); view.Arrange(new Rect(0, 0, 400, 250)); view.UpdateLayout();
            var viewer = Descendants<ScrollViewer>(view).First();
            var viewport = (ScrollContentPresenter)viewer.Template.FindName("PART_ScrollContentPresenter", viewer);
            var blank = viewport.TranslatePoint(new Point(20, Math.Min(100, viewport.ActualHeight - 5)), view);
            var blankHit = view.InputHitTest(blank) as DependencyObject;
            Assert(BoxSelectionHitTest.IsEmptyArea(view, blankHit, blank), "The actual blank viewport must allow box selection.");
            Assert(!BoxSelectionHitTest.IsEmptyArea(view, blankHit, new Point(20, -1)), "A point outside the content viewport was accepted.");
            var header = details ? (FrameworkElement)Descendants<DataGridColumnHeader>(view).First(h => h.Column != null) : Descendants<GridViewColumnHeader>(view).First(h => h.Column != null);
            var grip = (Thumb)((Control)header).Template.FindName(details ? "PART_RightHeaderGripper" : "PART_HeaderGripper", header);
            var scrollbar = (ScrollBar)viewer.Template.FindName("PART_HorizontalScrollBar", viewer);
            scrollbar.ApplyTemplate();
            var sources = new DependencyObject[] { header, grip, scrollbar, Descendants<Thumb>(scrollbar).First() };
            foreach (var source in sources)
            {
                Assert(!BoxSelectionHitTest.IsEmptyArea(view, source, blank), "Header/resize/scroll component was treated as blank.");
                if (view is DataGrid headerGrid)
                {
                    BoxSelectBehavior.SetIsRowSelectionFirstColumnOnly(headerGrid, true);
                    Assert(!BoxSelectionHitTest.IsSelectionArea(headerGrid, source, blank), "An excluded component was allowed by first-column-only selection.");
                    BoxSelectBehavior.SetIsRowSelectionFirstColumnOnly(headerGrid, false);
                }
            }
            var pageType = typeof(FastExplorer.Views.Pages.ExplorerPage);
            var page = System.Runtime.CompilerServices.RuntimeHelpers.GetUninitializedObject(pageType);
            foreach (var source in sources)
            {
                var args = new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Left) { RoutedEvent = UIElement.MouseDownEvent, Source = source };
                pageType.GetMethod("ListView_MouseButtonDown", BindingFlags.Instance | BindingFlags.NonPublic)!.Invoke(page, [view, args]);
                Assert(!(bool)pageType.GetField("_isBoxSelecting", BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(page)! && !args.Handled,
                    "The page armed box selection or swallowed a component operation.");
            }
            double beforeWidth = details ? ((DataGridColumnHeader)header).Column.ActualWidth : ((GridViewColumnHeader)header).Column!.ActualWidth;
            grip.RaiseEvent(new DragStartedEventArgs(0, 0) { RoutedEvent = Thumb.DragStartedEvent });
            grip.RaiseEvent(new DragDeltaEventArgs(20, 0) { RoutedEvent = Thumb.DragDeltaEvent });
            grip.RaiseEvent(new DragCompletedEventArgs(20, 0, false) { RoutedEvent = Thumb.DragCompletedEvent });
            view.UpdateLayout();
            double afterWidth = details ? ((DataGridColumnHeader)header).Column.ActualWidth : ((GridViewColumnHeader)header).Column!.ActualWidth;
            Assert(afterWidth > beforeWidth, "Dragging the header gripper no longer changes column width.");
            int clicks = 0; ((ButtonBase)header).Click += (_, _) => clicks++;
            header.RaiseEvent(new RoutedEventArgs(ButtonBase.ClickEvent, header));
            Assert(clicks == 1, "The header click used for sorting was blocked.");
            var scrollThumb = Descendants<Thumb>(scrollbar).First();
            scrollThumb.RaiseEvent(new DragStartedEventArgs(0, 0) { RoutedEvent = Thumb.DragStartedEvent });
            scrollThumb.RaiseEvent(new DragDeltaEventArgs(20, 0) { RoutedEvent = Thumb.DragDeltaEvent });
            scrollThumb.RaiseEvent(new DragCompletedEventArgs(20, 0, false) { RoutedEvent = Thumb.DragCompletedEvent });
            System.Windows.Threading.Dispatcher.CurrentDispatcher.Invoke(() => { }, System.Windows.Threading.DispatcherPriority.ApplicationIdle);
            Assert(viewer.HorizontalOffset > 0, "A scrollbar drag stopped scrolling the list.");
            var row = (DependencyObject)view.ItemContainerGenerator.ContainerFromIndex(0);
            Assert(!BoxSelectionHitTest.IsEmptyArea(view, row, blank), "A file row was treated as blank.");
            foreach (var interactive in new FrameworkElement[] { new Button(), new TextBox(), new ComboBox(), new PasswordBox(), new Thumb() })
            {
                var child = new Border();
                if (interactive is Button button) button.Content = child;
                else if (interactive is Thumb thumb) thumb.Template = (ControlTemplate)System.Windows.Markup.XamlReader.Parse("<ControlTemplate xmlns=\"http://schemas.microsoft.com/winfx/2006/xaml/presentation\" TargetType=\"Thumb\"><Border/></ControlTemplate>");
                Assert(BoxSelectionHitTest.IsInteractiveSource(interactive), "Input component was not excluded.");
                if (interactive is Button) Assert(BoxSelectionHitTest.IsInteractiveSource(child), "A nested button visual was not excluded.");
            }
            if (view is DataGrid dataGrid)
            {
                dataGrid.SelectedItem = dataGrid.Items[0];
                var flags = BindingFlags.Static | BindingFlags.NonPublic;
                var down = typeof(BoxSelectBehavior).GetMethod("OnDown", flags)!;
                var state = typeof(BoxSelectBehavior).GetMethod("GetState", flags)!.Invoke(null, [dataGrid])!;
                foreach (var source in sources.Append(row))
                {
                    var args = new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Left) { RoutedEvent = UIElement.PreviewMouseLeftButtonDownEvent, Source = source };
                    down.Invoke(null, [dataGrid, args]);
                    Assert(state.GetType().GetField("DragStart")!.GetValue(state) == null && dataGrid.SelectedItems.Count == 1 && !args.Handled,
                        "Excluded input armed a rectangle, cleared selection, or swallowed resizing.");
                }
                var emptyDown = new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Left)
                    { RoutedEvent = UIElement.PreviewMouseLeftButtonDownEvent, Source = blankHit };
                typeof(MouseButtonEventArgs).GetProperty("ClickCount")!.SetValue(emptyDown, 1);
                typeof(BoxSelectBehavior).GetMethod("HandleMouseDown", flags)!.Invoke(null, [dataGrid, emptyDown, blank]);
                Assert(state.GetType().GetField("DragStart")!.GetValue(state) is Point && dataGrid.SelectedItems.Count == 0,
                    "A drag on real blank content did not arm box selection.");
                var headerDown = new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Left)
                    { RoutedEvent = UIElement.PreviewMouseLeftButtonDownEvent, Source = grip };
                down.Invoke(null, [dataGrid, headerDown]);
                Assert(state.GetType().GetField("DragStart")!.GetValue(state) == null, "A header operation retained a previous blank-area drag candidate.");
                BoxSelectBehavior.SetIsEnabled(dataGrid, false);
            }
            host.RootVisual = null;
        }
        CheckNonPrimaryColumnSelection();
        Console.WriteLine("PASS: real ListView/DataGrid headers and resize thumbs, scrollbars, file rows, nested input controls and blank viewport box-selection guards.");
    }

    private static void CheckNonPrimaryColumnSelection()
    {
        var grid = new DataGrid { AutoGenerateColumns = false, CanUserAddRows = false,
            SelectionMode = DataGridSelectionMode.Extended, SelectionUnit = DataGridSelectionUnit.FullRow, RowHeight = 25 };
        foreach (var name in new[] { "Name", "Size", "Type" })
            grid.Columns.Add(new DataGridTextColumn { Header = name, Binding = new System.Windows.Data.Binding("Name"), Width = 100 });
        grid.ItemsSource = Enumerable.Range(0, 3).Select(i => new { Name = $"File {i}" }).ToArray();
        BoxSelectBehavior.SetIsEnabled(grid, true);
        BoxSelectBehavior.SetIsRowSelectionFirstColumnOnly(grid, true);
        DataGridDragDropBehavior.SetIsEnabled(grid, true);
        using var host = new HwndSource(new HwndSourceParameters("Selected rows box selection")
            { Width = 400, Height = 250, WindowStyle = unchecked((int)0x80000000) });
        host.RootVisual = grid;
        grid.Measure(new Size(400, 250)); grid.Arrange(new Rect(0, 0, 400, 250)); grid.UpdateLayout();
        var flags = BindingFlags.Static | BindingFlags.NonPublic;
        var state = typeof(BoxSelectBehavior).GetMethod("GetState", flags)!.Invoke(null, [grid])!;
        var dragState = typeof(DataGridDragDropBehavior).GetMethod("GetState", flags)!.Invoke(null, [grid])!;
        foreach (int selectedCount in new[] { 0, 1, 3 })
        foreach (int column in new[] { 1, 2 })
        {
            grid.SelectedItems.Clear();
            foreach (var item in grid.Items.Cast<object>().Take(selectedCount)) grid.SelectedItems.Add(item);
            var row = (DataGridRow)grid.ItemContainerGenerator.ContainerFromIndex(0);
            var cell = Descendants<DataGridCell>(row).Single(c => c.Column == grid.Columns[column]);
            var point = cell.TranslatePoint(new Point(20, 10), grid);
            var source = grid.InputHitTest(point) as DependencyObject;
            Assert(BoxSelectionHitTest.IsSelectionArea(grid, source, point), "A non-name column did not allow box selection.");
            var down = new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Left)
                { RoutedEvent = UIElement.PreviewMouseLeftButtonDownEvent, Source = source };
            typeof(MouseButtonEventArgs).GetProperty("ClickCount")!.SetValue(down, 1);
            typeof(BoxSelectBehavior).GetMethod("HandleMouseDown", flags)!.Invoke(null, [grid, down, point]);
            typeof(DataGridDragDropBehavior).GetMethod("HandleMouseDown", flags)!.Invoke(null, [grid, down, point]);
            Assert(grid.SelectedItems.Count == 0 && down.Handled && state.GetType().GetField("DragStart")!.GetValue(state) is Point,
                "Clicking a non-name column did not clear existing selection and arm a rectangle.");
            Assert(dragState.GetType().GetField("DragRow")!.GetValue(dragState) == null,
                "A rectangle gesture armed file drag and drop.");
            var last = (DataGridRow)grid.ItemContainerGenerator.ContainerFromIndex(2);
            var end = last.TranslatePoint(new Point(5, last.ActualHeight - 1), grid);
            var move = new MouseEventArgs(Mouse.PrimaryDevice, 0) { RoutedEvent = UIElement.PreviewMouseMoveEvent, Source = last };
            typeof(BoxSelectBehavior).GetMethod("HandleMouseMove", flags)!.Invoke(null, [grid, move, end]);
            Assert((bool)state.GetType().GetField("IsDragging")!.GetValue(state)! && grid.SelectedItems.Count == 3,
                "Dragging from a non-name column across rows did not select the rectangle.");
            BoxSelectBehavior.ClearSelection(grid);
            BoxSelectBehavior.SetIsRowSelectionFirstColumnOnly(grid, false);
            Assert(!BoxSelectionHitTest.IsSelectionArea(grid, source, point), "Full-row selection unexpectedly allowed a row-origin rectangle.");
            BoxSelectBehavior.SetIsRowSelectionFirstColumnOnly(grid, true);
            var nameCell = Descendants<DataGridCell>(row).Single(c => c.Column == grid.Columns[0]);
            var namePoint = nameCell.TranslatePoint(new Point(20, 10), grid);
            Assert(!BoxSelectionHitTest.IsSelectionArea(grid, grid.InputHitTest(namePoint) as DependencyObject, namePoint),
                "The file-name column was allowed to begin a rectangle.");
        }
        BoxSelectBehavior.SetIsEnabled(grid, false);
        DataGridDragDropBehavior.SetIsEnabled(grid, false);
        host.RootVisual = null;
        Console.WriteLine("PASS: size/type clicks clear single and multiple selection; drags select rows without arming file D&D; full-row/name-column guards remain.");
    }
}

using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Interop;
using FastExplorer.Controls;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;
using TabGroup = Wpf.Ui.Controls.TabGroup;
using TabView = Wpf.Ui.Controls.TabView;
using TabViewItem = Wpf.Ui.Controls.TabViewItem;

internal static partial class Program
{
    private static void CheckSideTabKeys(WindowSettingsService service)
    {
        var model = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service)
        {
            TabDisplayMode = TabDisplayMode.Side
        };
        var tabs = "ABCDE".Select(name => Tab(name.ToString(), service)).ToArray();
        var group = new TabGroup { Id = "work", Header = "Work", IsExpanded = true };
        model.TabGroups.Add(group);
        tabs[1].GroupId = tabs[2].GroupId = group.Id;
        // The group projection displays C beside B even though D is between them in the source.
        foreach (int index in new[] { 0, 1, 3, 2, 4 }) model.Tabs.Add(tabs[index]);
        tabs[1].IsLocked = true;
        foreach (var tab in tabs)
        {
            tab.ViewModel.IsHomePage = false;
            tab.ViewModel.ViewMode = ViewMode.Details;
            foreach (string name in new[] { "first.txt", "second.txt", "third.txt" })
                tab.ViewModel.Items.Add(new FileSystemItem { Name = name, FullPath = $@"C:\{tab.Id}\{name}" });
        }
        model.SelectedTab = tabs[0];
        var page = new ExplorerPage(model);
        SetField(page, "_cachedWindowSettingsService", service);
        var window = new Window { Content = page, Width = 1000, Height = 550, ShowInTaskbar = false };
        try
        {
            window.Show();
            window.Activate();
            Pump();
            ListBox List(string owner = "SinglePaneTabControl") => (ListBox)Descendants<SideTabStrip>(page)
                .Single(s => s.IsVisible && s.Owner.Name == owner).FindName("TabList");
            var list = List();
            ListBoxItem Row(ExplorerTab tab) => (ListBoxItem)list.ItemContainerGenerator.ContainerFromItem(tab);
            Button Header() => Descendants<Button>(list).Single(button => ReferenceEquals(button.Tag, group));

            void CheckRow(ExplorerTab tab, string label)
            {
                var strip = Descendants<SideTabStrip>(page).Single(s => s.IsVisible && ReferenceEquals(s.FindName("TabList"), list));
                var selected = strip.Owner.Name switch
                {
                    "LeftPaneTabControl" => model.SelectedLeftPaneTab,
                    "RightPaneTabControl" => model.SelectedRightPaneTab,
                    _ => model.SelectedTab
                };
                Assert(ReferenceEquals(tab, list.SelectedItem) && ReferenceEquals(tab, strip.Owner.SelectedItem) &&
                    ReferenceEquals(tab, selected) && ReferenceEquals(Row(tab), Keyboard.FocusedElement),
                    $"{label}: selection and keyboard focus agree (tab={Array.IndexOf(tabs, selected)}, focus={Keyboard.FocusedElement})");
            }

            void Move(Key key, ExplorerTab expected, string label)
            {
                PressNativeArrow(window, key);
                CheckRow(expected, label);
            }

            Assert(Row(tabs[0]).Focus(), "Focus the first side tab");
            Move(Key.Up, tabs[0], "First tab does not wrap");
            PressNativeArrow(window, Key.Down);
            Assert(Header().IsKeyboardFocused && model.SelectedTab == tabs[0], "Group header receives focus without changing selected content");
            Move(Key.Down, tabs[1], "Entering a group selects its locked first member");
            Move(Key.Down, tabs[2], "Grouped visual order takes precedence over source order");
            Move(Key.Down, tabs[3], "Leave an expanded group");
            Move(Key.Down, tabs[4], "Next ungrouped tab");
            Move(Key.Down, tabs[4], "Last tab does not wrap");
            Move(Key.Up, tabs[3], "Previous ungrouped tab");
            Move(Key.Up, tabs[2], "Enter a group from below");
            Move(Key.Up, tabs[1], "Previous member");
            PressNativeArrow(window, Key.Up);
            Assert(Header().IsKeyboardFocused && model.SelectedTab == tabs[1], "Up reaches the group header");
            Move(Key.Up, tabs[0], "Leave the header upwards");

            group.IsExpanded = false;
            Pump();
            PressNativeArrow(window, Key.Down);
            Assert(Header().IsKeyboardFocused, "Collapsed group header remains a focus target");
            Move(Key.Down, tabs[3], "Collapsed members are skipped");

            var grid = Descendants<DataGrid>(page).Single(g => g.IsVisible && g.DataContext == tabs[3]);
            FileListDirectionalNavigation.FocusItem(grid, grid.Items[0]);
            PressNativeArrow(window, Key.Down);
            Assert(ReferenceEquals(grid.Items[1], grid.SelectedItem) && grid.IsKeyboardFocusWithin && model.SelectedTab == tabs[3],
                "Down in the file list selects the next file and retains its tab");
            PressNativeArrow(window, Key.Up);
            Assert(ReferenceEquals(grid.Items[0], grid.SelectedItem) && grid.IsKeyboardFocusWithin && model.SelectedTab == tabs[3],
                "Up in the file list selects the previous file and retains its tab");

            model.Tabs.Move(model.Tabs.IndexOf(tabs[4]), 0);
            var added = Tab("Added", service);
            model.Tabs.Add(added);
            model.CloseTabCommand.Execute(tabs[3]);
            model.SelectedTab = tabs[4];
            Pump();
            list = List();
            Assert(Row(tabs[4]).Focus(), "Focus a moved tab after collection updates");
            Move(Key.Down, tabs[0], "Use reordered tabs after add and close");
            PressNativeArrow(window, Key.Down);
            Assert(Header().IsKeyboardFocused, "Collapsed header stays in reordered projection");
            Move(Key.Down, added, "Reach the added tab after the removed tab disappears");

            var many = Enumerable.Range(0, 25).Select(i => Tab($"Extra {i}", service)).ToArray();
            foreach (var tab in many) model.Tabs.Add(tab);
            Pump();
            list = List();
            var scroll = (ScrollViewer)list.Template.FindName("PART_ContentHost", list);
            var viewport = Child<ScrollContentPresenter>(scroll)!;
            foreach (var (clicked, clippedAtTop) in new[] { (many[^17], true), (many[^16], false) })
            {
                list.ScrollIntoView(clicked);
                Pump();
                var clickedRow = Row(clicked);
                double rowHeight = clickedRow.ActualHeight;
                double clippedTop = clippedAtTop ? -12 : viewport.ActualHeight - rowHeight + 12;
                scroll.ScrollToVerticalOffset(scroll.VerticalOffset + clickedRow.TranslatePoint(new Point(), viewport).Y - clippedTop);
                Pump();

                double rowTop = clickedRow.TranslatePoint(new Point(), viewport).Y;
                Assert(Math.Abs(rowTop - clippedTop) < 1, $"The row is partly visible before the click (clippedAtTop={clippedAtTop})");
                double expectedOffset = scroll.VerticalOffset + (clippedAtTop ? -12 : 12);
                var click = new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Left)
                    { RoutedEvent = Mouse.PreviewMouseDownEvent };
                clickedRow.RaiseEvent(click);
                click.RoutedEvent = Mouse.MouseDownEvent;
                clickedRow.RaiseEvent(click);
                clickedRow.RaiseEvent(new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Left)
                    { RoutedEvent = Mouse.MouseUpEvent });
                Pump();

                CheckRow(clicked, "Click selects the partly visible tab");
                Assert(TabHeaderViewport.Contains(clickedRow, Orientation.Vertical) && Math.Abs(scroll.VerticalOffset - expectedOffset) < 1,
                    $"Clicking a clipped tab scrolls only enough to show the full row (clippedAtTop={clippedAtTop})");
            }
            list.ScrollIntoView(added);
            Pump();
            Assert(Row(added).Focus(), "Refocus the selected tab after expanding the collection");
            int selections = 0;
            list.SelectionChanged += (_, e) => { if (e.Source == list) selections++; };
            PressNativeArrow(window, Key.Down, many.Length);
            CheckRow(many[^1], "Held Down reaches the last tab");
            Assert(selections == many.Length, "One selection change per native key down, including repeats");
            var last = Row(many[^1]);
            double bottom = last.TranslatePoint(new Point(0, last.ActualHeight), scroll).Y;
            Assert(scroll.VerticalOffset > 0 && bottom <= scroll.ViewportHeight + 1, "Last tab is scrolled into view");
            PressNativeArrow(window, Key.Up, many.Length);
            CheckRow(added, "Held Up returns to the starting tab");

            model.ToggleSplitPaneCommand.Execute(null);
            Pump();
            list = List("LeftPaneTabControl");
            Assert(Row(added).Focus(), "Focus left tab");
            Move(Key.Down, many[0], "Left pane reacts to Down");
            var rightFirst = model.SelectedRightPaneTab!;
            Models.Add(rightFirst.ViewModel);
            var rightSecond = Tab("Right second", service);
            model.RightPaneTabs.Add(rightSecond);
            Pump();
            list = List("RightPaneTabControl");
            Assert(Row(rightFirst).Focus(), "Focus right tab");
            Move(Key.Down, rightSecond, "Right pane reacts to Down");
            Assert(model.ActivePane == 2 && ReferenceEquals(model.SelectedLeftPaneTab, many[0]), "Right input leaves left selection intact");

            var rightOwner = (TabView)page.FindName("RightPaneTabControl");
            model.TabDisplayMode = TabDisplayMode.Top;
            Pump();
            var top = (TabViewItem)rightOwner.ItemContainerGenerator.ContainerFromItem(rightSecond);
            Assert(top.IsVisible && top.Focus(), "Top header can receive keyboard focus after switching modes");
            PressNativeArrow(window, Key.Left);
            Assert(ReferenceEquals(model.SelectedRightPaneTab, rightFirst), "Top's horizontal keyboard navigation still works");
        }
        finally { window.Close(); }
    }

    private static void PressNativeArrow(Window window, Key key, int presses = 1)
    {
        var hwnd = new WindowInteropHelper(window).Handle;
        int virtualKey = KeyInterop.VirtualKeyFromKey(key);
        // Use the window's native input queue. The second and later downs model OS repeats.
        for (int i = 0; i < presses; i++)
            Assert(PostSideTabKey(hwnd, 0x0100, virtualKey, i == 0 ? 1 : 0x40000001), "Enqueue arrow key down");
        Assert(PostSideTabKey(hwnd, 0x0101, virtualKey, unchecked((int)0xc0000001)), "Enqueue arrow key up");
        Pump();
    }

    [DllImport("user32.dll", EntryPoint = "PostMessageW", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool PostSideTabKey(nint hwnd, uint message, nint key, nint flags);
}

using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using FastExplorer.Controls;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;
using TabGroup = Wpf.Ui.Controls.TabGroup;

internal static partial class Program
{
    private static void CheckSplitSideTabScroll(WindowSettingsService service)
    {
        foreach (bool grouped in new[] { false, true })
        {
            var model = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service)
            {
                TabDisplayMode = TabDisplayMode.Side
            };
            var tabs = Enumerable.Range(0, 40)
                .Select(i => Tab(i == 7 ? "Project with a long folder name for scrolling" : $"Folder {i}", service))
                .ToArray();
            foreach (var tab in tabs) model.Tabs.Add(tab);
            model.SelectedTab = tabs[0];
            if (grouped)
            {
                var group = new TabGroup { Id = "work", Header = "Work", IsExpanded = true };
                model.TabGroups.Add(group);
                tabs[6].GroupId = tabs[7].GroupId = group.Id;
            }
            model.ToggleSplitPaneCommand.Execute(null);
            var rightTab = model.SelectedRightPaneTab!;
            Models.Add(rightTab.ViewModel);

            var page = new ExplorerPage(model);
            SetField(page, "_cachedWindowSettingsService", service);
            var settings = service.GetSettings();
            settings.LeftSideTabVerticalOffset = 0;
            var window = new Window { Content = page, Width = 1450, Height = 805, ShowInTaskbar = false };
            try
            {
                window.Show();
                window.Activate();
                Pump();

                ListBox PaneTabs(string owner) => (ListBox)Descendants<SideTabStrip>(page)
                    .Single(s => s.IsVisible && s.Owner.Name == owner).FindName("TabList");
                var leftList = PaneTabs("LeftPaneTabControl");
                var rightList = PaneTabs("RightPaneTabControl");
                var rightRow = (ListBoxItem)rightList.ItemContainerGenerator.ContainerFromItem(rightTab);
                Assert(rightRow.Focus() && model.ActivePane == 2, "The right pane is active before the click");

                var scroll = Child<ScrollViewer>(leftList)!;
                var viewport = Child<ScrollContentPresenter>(scroll)!;
                scroll.ScrollToVerticalOffset(scroll.ScrollableHeight - 8);
                Pump();
                double offset = scroll.VerticalOffset;
                var target = tabs[^2];
                var row = (ListBoxItem)leftList.ItemContainerGenerator.ContainerFromItem(target);
                double top = row.TranslatePoint(new Point(), viewport).Y;
                Assert(offset > 0 && top >= 0 && top + row.ActualHeight <= viewport.ActualHeight + 1,
                    $"The lower left tab is fully visible after scrolling (grouped={grouped})");

                var offsets = new List<double>();
                scroll.ScrollChanged += (_, e) =>
                {
                    if (ReferenceEquals(e.OriginalSource, scroll)) offsets.Add(e.VerticalOffset);
                };
                var title = Descendants<ScrollViewer>(row).Single(s => s.Name == "TitleScrollViewer");
                var click = new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Left)
                    { RoutedEvent = Mouse.PreviewMouseDownEvent };
                title.RaiseEvent(click);
                click.RoutedEvent = Mouse.MouseDownEvent;
                title.RaiseEvent(click);
                title.RaiseEvent(new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Left)
                    { RoutedEvent = Mouse.MouseUpEvent });
                Pump();

                Assert(model.ActivePane == 0 && model.SelectedLeftPaneTab == target && model.SelectedRightPaneTab == rightTab,
                    "Clicking the lower left tab activates the left pane and selects that tab");
                Assert(Math.Abs(scroll.VerticalOffset - offset) < 1 && offsets.All(value => Math.Abs(value - offset) < 1),
                    $"The left list keeps its scroll position throughout the click (grouped={grouped}, before={offset}, after={scroll.VerticalOffset}, events=[{string.Join(", ", offsets)}])");
                Assert(Math.Abs(settings.LeftSideTabVerticalOffset - offset) < 1, "The saved position matches the scrolled view");

                model.SelectedLeftPaneTab = tabs[0];
                Pump();
                foreach (bool atBottom in new[] { false, true })
                {
                    scroll.ScrollToVerticalOffset(scroll.ScrollableHeight * (atBottom ? 1 : 0.5));
                    Pump();
                    offset = scroll.VerticalOffset;
                    var visibleRows = Descendants<ListBoxItem>(leftList).Where(item =>
                    {
                        var y = item.TranslatePoint(new Point(), viewport).Y;
                        return item.IsVisible && y >= 0 && y + item.ActualHeight <= viewport.ActualHeight;
                    });
                    row = visibleRows.OrderBy(item => item.TranslatePoint(new Point(), viewport).Y).First();
                    var closing = (ExplorerTab)row.DataContext;
                    var close = Descendants<Button>(row).Single(button => button.Name == "SideTabCloseButton");
                    offsets.Clear();
                    Assert(close.Focus(), "The close button receives focus on mouse down");
                    Pump();
                    Invoke(close, "OnClick");
                    Pump();

                    double expected = Math.Min(offset, scroll.ScrollableHeight);
                    Assert(!model.LeftPaneTabs.Contains(closing) && model.SelectedLeftPaneTab == tabs[0],
                        "Closing an unselected tab preserves the selected tab");
                    Assert(Math.Abs(scroll.VerticalOffset - expected) < 1 && offsets.All(value => value >= expected - 1),
                        $"Closing a side tab only clamps to the new scroll limit (grouped={grouped}, bottom={atBottom}, before={offset}, expected={expected}, events=[{string.Join(", ", offsets)}])");
                }
            }
            finally { window.Close(); Pump(); }
        }
    }
}

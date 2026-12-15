using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Collections.Specialized;
using System.ComponentModel;
using System.Windows.Controls.Primitives;
using System.Windows.Media;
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
                CheckSideTabScrollChanges(model, leftList, scroll, tabs, grouped, service);
            }
            finally { window.Close(); Pump(); }
        }
    }

    private static void CheckSideTabScrollChanges(ExplorerPageViewModel model, ListBox list, ScrollViewer scroll,
        ExplorerTab[] tabs, bool grouped, WindowSettingsService service)
    {
        var source = list.ItemsSource;
        var changes = new List<string>();
        NotifyCollectionChangedEventHandler sourceChanged = (_, e) => changes.Add($"source:{e.Action}");
        NotifyCollectionChangedEventHandler viewChanged = (_, e) => changes.Add($"view:{e.Action}");
        var view = (INotifyCollectionChanged)list.Items;
        var owner = Descendants<SideTabStrip>((DependencyObject)Window.GetWindow(list).Content)
            .Single(s => ReferenceEquals(s.FindName("TabList"), list)).Owner;
        var itemsSource = DependencyPropertyDescriptor.FromProperty(ItemsControl.ItemsSourceProperty, typeof(ListBox));
        EventHandler itemsSourceChanged = (_, _) => changes.Add($"items source:{list.ItemsSource?.GetType().Name ?? "null"}");
        var selectedContent = DependencyPropertyDescriptor.FromProperty(TabControl.SelectedContentProperty, typeof(TabControl));
        EventHandler contentChanged = (_, _) => changes.Add(owner.SelectedContent == null ? "content:null" : "content:tab");
        int layoutUpdates = 0;
        EventHandler layoutUpdated = (_, _) => layoutUpdates++;
        var renderedOffsets = new List<double>();
        EventHandler rendering = (_, _) => renderedOffsets.Add(scroll.VerticalOffset);
        var computed = DependencyPropertyDescriptor.FromProperty(ScrollViewer.ComputedVerticalScrollBarVisibilityProperty, typeof(ScrollViewer));
        EventHandler visibilityChanged = (_, _) => changes.Add($"vertical:{scroll.ComputedVerticalScrollBarVisibility}");
        var bar = (ScrollBar)scroll.Template.FindName("PART_VerticalScrollBar", scroll);
        var visibility = DependencyPropertyDescriptor.FromProperty(UIElement.VisibilityProperty, typeof(ScrollBar));
        EventHandler barChanged = (_, _) => changes.Add($"bar:{bar.Visibility}");
        ScrollChangedEventHandler scrollChanged = (_, e) =>
        {
            if (ReferenceEquals(e.OriginalSource, scroll))
                changes.Add($"scroll:{e.ExtentHeight:F1}/{e.ViewportHeight:F1}/{e.VerticalOffset:F1}");
        };
        model.LeftPaneTabs.CollectionChanged += sourceChanged;
        view.CollectionChanged += viewChanged;
        computed.AddValueChanged(scroll, visibilityChanged);
        visibility.AddValueChanged(bar, barChanged);
        itemsSource.AddValueChanged(list, itemsSourceChanged);
        selectedContent.AddValueChanged(owner, contentChanged);
        scroll.ScrollChanged += scrollChanged;
        list.LayoutUpdated += layoutUpdated;
        CompositionTarget.Rendering += rendering;
        try
        {
            void Measure(string name, Action change, Visibility expected = Visibility.Visible)
            {
                changes.Clear();
                renderedOffsets.Clear();
                layoutUpdates = 0;
                double before = scroll.VerticalOffset;
                change();
                Pump();
                var events = changes.Where(entry => !entry.StartsWith("source:") && !entry.StartsWith("view:"));
                var collectionChanges = changes.Where(entry => entry.StartsWith("source:") || entry.StartsWith("view:"))
                    .GroupBy(entry => entry).Select(group => $"{group.Key}={group.Count()}");
                Console.WriteLine($"Side scroll {name}: [{string.Join(", ", collectionChanges.Concat(events))}], " +
                    $"layout updates={layoutUpdates}, rendered offsets=[{string.Join(", ", renderedOffsets.Select(o => o.ToString("F1")))}]");
                Assert(ReferenceEquals(source, list.ItemsSource) && ReferenceEquals(scroll, Child<ScrollViewer>(list)) &&
                    ReferenceEquals(bar, scroll.Template.FindName("PART_VerticalScrollBar", scroll)) &&
                    changes.All(entry => entry != "content:null" && !entry.StartsWith("items source:")),
                    $"{name} retains the items source, ScrollViewer and scrollbar");
                Assert(bar.Visibility == expected && changes.All(entry => !entry.StartsWith("bar:") || entry == $"bar:{expected}"),
                    $"{name} keeps the scrollbar stable, or makes one necessary transition to {expected}");
                Assert(!changes.Contains("view:Reset"), $"{name} updates the list incrementally");
                double offset = Math.Min(before, scroll.ScrollableHeight);
                Assert(Math.Abs(scroll.VerticalOffset - offset) < 1 && renderedOffsets.All(value => Math.Abs(value - offset) < 1),
                    $"{name} keeps the rendered position, clamped only to the scroll range");
            }

            scroll.ScrollToVerticalOffset(scroll.ScrollableHeight / 2);
            Pump();
            void Move(ExplorerTab tab, string? groupId, ExplorerTab anchor, bool after) =>
                Assert(((Wpf.Ui.Controls.TabView)owner).TryMoveTabToGroup(tab, groupId, anchor, after), "The drop operation succeeds");

            if (grouped)
            {
                Measure("move up within group", () => Move(tabs[7], tabs[6].GroupId, tabs[6], false));
                Measure("move down within group", () => Move(tabs[7], tabs[6].GroupId, tabs[6], true));
                model.SelectedLeftPaneTab = tabs[6];
                Pump();
                Measure("move selected tab out of group", () => Move(tabs[6], null, tabs[8], true));
                Assert(ReferenceEquals(model.SelectedLeftPaneTab, tabs[6]) && ReferenceEquals(list.SelectedItem, tabs[6]),
                    "The selected tab and its content survive the membership change");
                Measure("delete last group member", () => model.CloseTabCommand.Execute(tabs[7]));
            }
            else
            {
                Measure("move to first", () => Move(tabs[8], null, tabs[0], false));
                Measure("move to last", () => Move(tabs[8], null, tabs[^1], true));
            }

            var selected = model.SelectedLeftPaneTab!;
            Measure("delete selected tab", () => model.CloseTabCommand.Execute(selected));
            Assert(!model.LeftPaneTabs.Contains(selected) && model.SelectedLeftPaneTab != null, "Closing the selected tab selects a remaining tab");
            Measure("delete last tab", () => model.CloseTabCommand.Execute(model.LeftPaneTabs[^1]));
            Measure("delete two tabs consecutively", () =>
            {
                model.CloseTabCommand.Execute(model.LeftPaneTabs[^1]);
                model.CloseTabCommand.Execute(model.LeftPaneTabs[^1]);
            });

            int removed = model.LeftPaneTabs.Count - 1;
            Measure("bulk close until list fits", () => model.CloseOtherTabsCommand.Execute(model.LeftPaneTabs[^1]),
                expected: Visibility.Collapsed);
            Assert(scroll.ScrollableHeight == 0 && scroll.VerticalOffset == 0, "A list that fits has no scroll range");

            var singleRow = (ListBoxItem)list.ItemContainerGenerator.ContainerFromIndex(0);
            int capacity = (int)Math.Floor(scroll.ViewportHeight / singleRow.ActualHeight);
            Assert(capacity >= 2 && capacity <= removed, "The fixed-height test window supports an overflow boundary");
            Measure("fill to the overflow boundary", () =>
            {
                for (int i = 1; i < capacity; i++)
                    model.LeftPaneTabs.Add(Tab($"New folder {i}", service));
            }, expected: Visibility.Collapsed);
            if (!grouped)
                Measure("move while the list fits", () => Move(model.LeftPaneTabs[^1], null, model.LeftPaneTabs[0], false),
                    expected: Visibility.Collapsed);
            Measure("add one tab to overflow", () => model.LeftPaneTabs.Add(Tab("Overflow", service)));
            Measure("delete one tab to fit", () => model.CloseTabCommand.Execute(model.LeftPaneTabs[^1]),
                expected: Visibility.Collapsed);
        }
        finally
        {
            model.LeftPaneTabs.CollectionChanged -= sourceChanged;
            view.CollectionChanged -= viewChanged;
            computed.RemoveValueChanged(scroll, visibilityChanged);
            visibility.RemoveValueChanged(bar, barChanged);
            itemsSource.RemoveValueChanged(list, itemsSourceChanged);
            selectedContent.RemoveValueChanged(owner, contentChanged);
            scroll.ScrollChanged -= scrollChanged;
            list.LayoutUpdated -= layoutUpdated;
            CompositionTarget.Rendering -= rendering;
        }
    }
}

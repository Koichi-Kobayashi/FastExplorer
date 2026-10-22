using System.Collections.ObjectModel;
using System.Reflection;
using System.IO;
using System.Collections.Specialized;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Media;
using FastExplorer.Controls;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;
using Wpf.Ui.Controls;
using Button = System.Windows.Controls.Button;
using MenuItem = System.Windows.Controls.MenuItem;

internal static partial class Program
{
    private static void CheckSideDropFixes(Application app, WindowSettingsService service, string theme)
    {
        CheckSideGroupDragFeedback(service, theme);
        CheckSameGroupHeaderDrop(service, theme);
        CheckGroupTailDropFeedback(service, theme);
        foreach (int offset in new[] { 0, 1, 3, 5 })
        {
            var locked = Enumerable.Range(0, 3).Select(_ => new ExplorerTab { IsLocked = true }).ToArray();
            var moving = new ExplorerTab(); var normal = new ExplorerTab();
            var members = new[] { new ExplorerTab { GroupId = "a" }, new ExplorerTab { GroupId = "a" } };
            var order = locked.Concat(new[] { moving, normal }).ToList(); order.InsertRange(offset, members);
            var sample = new ObservableCollection<ExplorerTab>(order);
            moving.IsLocked = true; TabOrderRules.NormalizeLocks(sample, moving);
            Assert(sample.Take(4).SequenceEqual(locked.Append(moving)) && moving.GroupId == null && members.All(t => t.GroupId == "a"), theme + ": locking crosses group at position " + offset);
            members[1].IsLocked = true; TabOrderRules.NormalizeLocks(sample, members[1]);
            Assert(sample.IndexOf(members[1]) < sample.IndexOf(members[0]), theme + ": grouped lock stays inside own section");
            moving.IsLocked = false; TabOrderRules.NormalizeLocks(sample, moving);
            Assert(sample[3] == moving && members.All(t => t.GroupId == "a"), theme + ": unlocking retains group identities");
        }
        var a = Tab("Locked", service); a.IsLocked = true;
        var b = Tab("Member", service); b.GroupId = "group";
        var c = Tab("Moving", service);
        var tabs = new ObservableCollection<ExplorerTab> { a, b, c };
        var group = new TabGroup { Id = "group", Header = "Group" };
        var owner = new TabView { ItemsSource = tabs, SelectedItem = c, CanReorderTabs = false };
        owner.TabGroups = new ObservableCollection<TabGroup> { group };
        var style = new Style(typeof(TabViewItem));
        style.Setters.Add(new Setter(TabViewItem.GroupIdProperty, new Binding(nameof(ExplorerTab.GroupId)) { Mode = BindingMode.TwoWay }));
        owner.ItemContainerStyle = style;
        var strip = new SideTabStrip { Owner = owner, Mode = TabDisplayMode.Side, SettingsService = service };
        var panel = new DockPanel(); DockPanel.SetDock(strip, Dock.Left); panel.Children.Add(strip); panel.Children.Add(owner);
        var window = new Window { Content = panel, Width = 640, Height = 420, Left = -10000, Top = -10000, ShowInTaskbar = false, ShowActivated = false };
        try
        {
            window.Show(); Pump();
            var list = (ListBox)strip.FindName("TabList");
            void Drop(ExplorerTab tab, object? destination, bool success = true)
            {
                var target = destination is TabGroup g ? Descendants<Button>(list).Single(h => h.IsVisible && ReferenceEquals(h.Tag, g))
                    : destination is ExplorerTab t ? list.ItemContainerGenerator.ContainerFromItem(t) as FrameworkElement : null;
                var point = target?.TranslatePoint(new Point(30, target.ActualHeight * .25), list) ?? new Point(30, list.ActualHeight - 2);
                var constructor = typeof(DragEventArgs).GetConstructors(BindingFlags.Instance | BindingFlags.NonPublic | BindingFlags.Public).Single(c => c.GetParameters().Length == 5);
                var data = new DataObject("FastExplorer.SideTabReorder", tab);
                var e = (DragEventArgs)constructor.Invoke([data, DragDropKeyStates.None, DragDropEffects.Move, list, point]);
                e.RoutedEvent = UIElement.PreviewDragOverEvent;
                Invoke(strip, "Tabs_DragOver", list, e);
                Assert(e.Handled && e.Effects == DragDropEffects.Move, theme + ": grouped Side drag accepted");
                e.RoutedEvent = UIElement.PreviewDropEvent;
                Invoke(strip, "Tabs_Drop", list, e);
                Pump();
                Assert(e.Effects == (success ? DragDropEffects.Move : DragDropEffects.None) && tabs.Count == 3 && tabs.Distinct().Count() == 3, theme + ": grouped Side drop preserves every tab");
            }
            Drop(c, group);
            Assert(c.GroupId == group.Id, theme + ": header drop changes membership");
            Drop(c, b);
            Assert(tabs.IndexOf(c) < tabs.IndexOf(b), theme + ": member drop reorders group");
            group.IsExpanded = false; Pump();
            Drop(a, group);
            Assert(a.GroupId == group.Id && a.IsLocked, theme + ": collapsed group accepts locked tab");
            group.IsExpanded = true; Pump();
            Drop(c, null);
            Assert(c.GroupId == null, theme + ": blank area removes membership");
            c.IsLocked = true;
            TabOrderRules.NormalizeLocks(tabs, c);
            Assert(tabs[0] == c && c.GroupId == null && a.GroupId == group.Id && b.GroupId == group.Id,
                theme + ": ungrouped lock crosses a leading group without changing memberships");
            c.IsLocked = false; TabOrderRules.NormalizeLocks(tabs, c);
            Assert(tabs[0] == c && tabs[1] == a && tabs[2] == b, theme + ": unlock preserves group block and existing normal-prefix rule");
            for (int i = 0; i < 12; i++)
            {
                group.IsExpanded = i % 2 == 0; Pump();
                Drop(c, group); Drop(c, null);
            }
            tabs.Move(tabs.IndexOf(c), 0); Pump();
            var before = tabs.ToArray(); bool fail = true;
            NotifyCollectionChangedEventHandler rejection = (_, e) => { if (fail && e.Action == NotifyCollectionChangedAction.Move) { fail = false; throw new InvalidOperationException("Injected group reorder failure"); } };
            tabs.CollectionChanged += rejection;
            try { Drop(c, group, false); }
            finally { tabs.CollectionChanged -= rejection; }
            Assert(tabs.SequenceEqual(before) && c.GroupId == null, theme + ": native group drop rolls back order and membership after collection rejection"
                + $" before={string.Join(',', before.Select(t => t.Title))}, after={string.Join(',', tabs.Select(t => t.Title))}, membership={c.GroupId ?? "null"}, rejectionPending={fail}");
        }
        finally { window.Close(); Pump(); }
    }

    private static void CheckPaneGroupDropFixes(Application app, string root, string theme)
    {
        var service = FakeService(Path.Combine(root, "group-drop-fixes-" + theme + ".json"));
        service.GetSettings().IsSplitPaneEnabled = true;
        var vm = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service) { IsSplitPaneEnabled = true };
        var values = "ABCDEFG".Select(c => Tab(c.ToString(), service)).ToArray();
        foreach (var tab in values) { tab.CurrentPath = string.Empty; tab.ViewModel.IsHomePage = false; }
        var group = new TabGroup { Id = "moving", Header = "Same name", Color = Colors.Coral, IsExpanded = false };
        var other = new TabGroup { Id = "target", Header = "Same name", Color = Colors.Blue };
        vm.TabGroups.Add(group); vm.RightPaneTabGroups.Add(other);
        values[0].GroupId = values[1].GroupId = group.Id; values[0].IsLocked = true;
        values[3].GroupId = values[4].GroupId = other.Id;
        foreach (var tab in values.Take(3)) vm.LeftPaneTabs.Add(tab);
        foreach (var tab in values.Skip(3)) vm.RightPaneTabs.Add(tab);
        vm.SelectedLeftPaneTab = values[1]; vm.SelectedRightPaneTab = values[3];
        var originalModel = values[0].ViewModel;
        var history = (Stack<string>)GetField(originalModel, "_backHistory")!; history.Push(root);
        var page = new ExplorerPage(vm); SetField(page, "_cachedWindowSettingsService", service);
        var window = new Window { Content = page, Width = 1200, Height = 650, Left = -10000, Top = -10000, ShowActivated = false, ShowInTaskbar = false };
        try
        {
            window.Show(); Pump();
            var feedbackOwner = Descendants<TabView>(page).Single(v => v.Name == "LeftPaneTabControl");
            var placementType = typeof(SideTabStrip).Assembly.GetType("FastExplorer.Controls.TabDropPlacement")!;
            var feedbackPlan = placementType.GetMethod("ForGroup", BindingFlags.Static | BindingFlags.NonPublic)!.Invoke(null,
                [vm.LeftPaneTabs, values.Take(2).ToArray(), null, values[2], false]);
            typeof(SideTabStrip).Assembly.GetType("FastExplorer.Controls.PaneTabDrop")!
                .GetMethod("ShowPlacement", BindingFlags.Static | BindingFlags.NonPublic)!.Invoke(null, [feedbackOwner, feedbackPlan, false, false]);
            Assert(AdornerLayer.GetAdornerLayer(feedbackOwner)?.GetAdorners(feedbackOwner)?.Any(a => a.GetType().Name == "Feedback") == true,
                theme + ": Top destination feedback fixture is visible");
            vm.ChangeTabDisplayModeCommand.Execute(TabDisplayMode.Side); Pump();
            Assert(AdornerLayer.GetAdornerLayer(feedbackOwner)?.GetAdorners(feedbackOwner)?.Any(a => a.GetType().Name == "Feedback") != true,
                theme + ": Top-to-Side switch clears feedback on the still-loaded owner");
            foreach (var mode in new[] { TabDisplayMode.Side, TabDisplayMode.Top })
            {
                vm.ChangeTabDisplayModeCommand.Execute(mode); Pump();
                var boundaryOwner = Descendants<TabView>(page).Single(v => v.Name == "RightPaneTabControl");
                var boundaryStrip = Descendants<SideTabStrip>(page).Single(s => ReferenceEquals(s.Owner, boundaryOwner));
                FrameworkElement boundarySurface = mode == TabDisplayMode.Side ? (ListBox)boundaryStrip.FindName("TabList") : boundaryOwner;
                var normalRow = mode == TabDisplayMode.Side ? ((ListBox)boundarySurface).ItemContainerGenerator.ContainerFromItem(values[3]) as FrameworkElement
                    : boundaryOwner.ItemContainerGenerator.ContainerFromItem(values[3]) as FrameworkElement;
                var boundaryPoint = normalRow!.TranslatePoint(new Point(2, 2), boundarySurface);
                var boundaryConstructor = typeof(DragEventArgs).GetConstructors(BindingFlags.Instance | BindingFlags.NonPublic | BindingFlags.Public).Single(c => c.GetParameters().Length == 5);
                var boundaryData = new DataObject(mode == TabDisplayMode.Side ? "FastExplorer.SideTabReorder" : "FastExplorer.PaneTabMove", values[0]);
                var boundaryOver = (DragEventArgs)boundaryConstructor.Invoke([boundaryData, DragDropKeyStates.None, DragDropEffects.Move, boundarySurface, boundaryPoint]);
                boundaryOver.RoutedEvent = UIElement.PreviewDragOverEvent;
                Invoke(mode == TabDisplayMode.Side ? boundaryStrip : page, mode == TabDisplayMode.Side ? "Tabs_DragOver" : "TabControl_DragOver", boundarySurface, boundaryOver);
                Assert(boundaryOver.Handled && boundaryOver.Effects == DragDropEffects.None && AdornerLayer.GetAdornerLayer(boundarySurface)?.GetAdorners(boundarySurface)?.Any(a => a.GetType().Name == "Feedback") != true,
                    theme + mode + ": locked transfer over normal tab retains rejection without feedback");
                var menuOwner = Descendants<TabView>(page).Single(v => v.Name == "LeftPaneTabControl");
                var menuStrip = Descendants<SideTabStrip>(page).Single(s => ReferenceEquals(s.Owner, menuOwner));
                var menuTarget = mode == TabDisplayMode.Side ? ((ListBox)menuStrip.FindName("TabList")).ItemContainerGenerator.ContainerFromItem(values[2]) as FrameworkElement
                    : menuOwner.ItemContainerGenerator.ContainerFromItem(values[2]) as FrameworkElement;
                var tabMenu = menuTarget!.ContextMenu!; tabMenu.PlacementTarget = menuTarget;
                tabMenu.IsOpen = true; Pump();
                Assert(ReferenceEquals(tabMenu.Style, app.FindResource("UiContextMenu")) && ReferenceEquals(tabMenu.Background, menuTarget.FindResource("ApplicationBackgroundBrush")), theme + mode + ": tab menu uses common WPF UI theme");
                var display = tabMenu.Items.OfType<MenuItem>().Single(i => i.Name == "TabDisplayModeMenu");
                display.IsSubmenuOpen = true; Pump();
                Assert(display.Items.OfType<MenuItem>().All(i => ReferenceEquals(i.Style, app.FindResource("UiMenuItem"))), theme + mode + ": submenu uses WPF UI styles");
                tabMenu.IsOpen = false; Pump();
                var brush = new SolidColorBrush(Colors.MediumPurple); page.Resources["ApplicationBackgroundBrush"] = brush;
                tabMenu.IsOpen = true; Pump();
                Assert(ReferenceEquals(tabMenu.Background, brush), theme + mode + ": reopening menu resolves changed application theme");
                tabMenu.IsOpen = false; page.Resources.Remove("ApplicationBackgroundBrush"); Pump();
                if (mode == TabDisplayMode.Side)
                {
                    var blankMenu = menuStrip.ContextMenu; blankMenu.PlacementTarget = menuStrip; blankMenu.IsOpen = true; Pump();
                    Assert(ReferenceEquals(blankMenu.Style, app.FindResource("UiContextMenu")) && blankMenu.Items.OfType<MenuItem>().Any(i => i.Name == "ReopenClosedTabMenuItem"), theme + ": Side whitespace menu preserves commands and theme");
                    blankMenu.IsOpen = false; Pump();
                }
                void DropGroup(bool right, object? destination, bool after)
                {
                    var owner = Descendants<TabView>(page).Single(v => v.Name == (right ? "RightPaneTabControl" : "LeftPaneTabControl"));
                    var strip = Descendants<SideTabStrip>(page).Single(s => ReferenceEquals(s.Owner, owner));
                    FrameworkElement surface = mode == TabDisplayMode.Side ? (ListBox)strip.FindName("TabList") : owner;
                    var target = destination is TabGroup g ? Descendants<Button>(surface).Single(h => h.IsVisible && ReferenceEquals(h.Tag, g))
                        : destination is ExplorerTab tab ? mode == TabDisplayMode.Side ? ((ListBox)surface).ItemContainerGenerator.ContainerFromItem(tab) as FrameworkElement
                        : owner.ItemContainerGenerator.ContainerFromItem(tab) as FrameworkElement : null;
                    var point = target?.TranslatePoint(new Point(target.ActualWidth * (mode == TabDisplayMode.Top ? after ? .75 : .25 : .5),
                        target.ActualHeight * (mode == TabDisplayMode.Side ? after ? .75 : .25 : .5)), surface)
                        ?? new Point(surface.ActualWidth - 5, mode == TabDisplayMode.Side ? surface.ActualHeight - 3 : 12);
                    var data = new DataObject(mode == TabDisplayMode.Side ? "FastExplorer.SideTabGroupReorder" : "FastExplorer.TopTabGroupReorder", group);
                    var constructor = typeof(DragEventArgs).GetConstructors(BindingFlags.Instance | BindingFlags.NonPublic | BindingFlags.Public).Single(c => c.GetParameters().Length == 5);
                    DragEventArgs Args(RoutedEvent routed) { var e = (DragEventArgs)constructor.Invoke([data, DragDropKeyStates.None, DragDropEffects.Move, surface, point]); e.RoutedEvent = routed; return e; }
                    var over = Args(UIElement.PreviewDragOverEvent);
                    Invoke(mode == TabDisplayMode.Side ? strip : page, mode == TabDisplayMode.Side ? "Tabs_DragOver" : "TabControl_DragOver", surface, over);
                    Assert(over.Handled && over.Effects == DragDropEffects.Move, theme + mode + ": whole group transfer preflight");
                    Assert(AdornerLayer.GetAdornerLayer(surface)?.GetAdorners(surface)?.Any(a => a.GetType().Name == "Feedback") == true, theme + mode + ": group transfer feedback");
                    if (mode == TabDisplayMode.Side && destination is TabGroup targetGroup && targetGroup.IsExpanded && after)
                    {
                        var last = ((ObservableCollection<ExplorerTab>)owner.ItemsSource).Last(t => t.GroupId == targetGroup.Id);
                        var row = (FrameworkElement)((ListBox)surface).ItemContainerGenerator.ContainerFromItem(last);
                        var expected = row.TranslatePoint(new Point(0, row.ActualHeight), surface).Y;
                        var feedback = AdornerLayer.GetAdornerLayer(surface)!.GetAdorners(surface)!.Single(a => a.GetType().Name == "Feedback");
                        var bounds = (Rect)feedback.GetType().GetProperty("Bounds", BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(feedback)!;
                        var lineAfter = (bool)feedback.GetType().GetProperty("After", BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(feedback)!;
                        Assert(Math.Abs((lineAfter ? bounds.Bottom : bounds.Top) - expected) < 1, theme + ": insertion line is after the entire target group");
                    }
                    Assert((right ? vm.TabGroups : vm.RightPaneTabGroups).Contains(group), theme + mode + ": preview does not transfer ownership");
                    var drop = Args(UIElement.PreviewDropEvent);
                    Invoke(mode == TabDisplayMode.Side ? strip : page, mode == TabDisplayMode.Side ? "Tabs_Drop" : "TabControl_Drop", surface, drop); Pump();
                    Assert(drop.Effects == DragDropEffects.Move && (right ? vm.RightPaneTabGroups : vm.TabGroups).Contains(group), theme + mode + ": group ownership transfers");
                    Assert(AdornerLayer.GetAdornerLayer(surface)?.GetAdorners(surface)?.Any(a => a.GetType().Name == "Feedback") != true, theme + mode + ": group drop clears feedback");
                }
                DropGroup(true, other, true);
                Assert(vm.SelectedRightPaneTab == values[1], theme + mode + ": group transfer retains the selected member");
                Assert(vm.RightPaneTabs.IndexOf(values[0]) == vm.RightPaneTabs.IndexOf(values[4]) + 1 && vm.RightPaneTabs.IndexOf(values[1]) == vm.RightPaneTabs.IndexOf(values[0]) + 1,
                    theme + mode + ": group inserted after all target members in original order");
                Assert(!group.IsExpanded && group.Color == Colors.Coral && values[0].IsLocked && ReferenceEquals(values[0].ViewModel, originalModel) && history.Peek() == root,
                    theme + mode + ": group metadata, lock, identity and history retained");
                DropGroup(false, values[2], false);
                Assert(vm.LeftPaneTabs.Take(2).SequenceEqual(values.Take(2)), theme + mode + ": reverse group transfer at start");
            }
            other.Id = group.Id; values[3].GroupId = values[4].GroupId = other.Id; Pump();
            Assert(page.MoveTabGroupToPane(group, true), theme + ": ID collision transfer succeeds"); Pump();
            var transferred = vm.RightPaneTabGroups.Single(g => !ReferenceEquals(g, other));
            Assert(transferred.Id != other.Id && values.Take(2).All(t => t.GroupId == transferred.Id) && other.Color == Colors.Blue && other.IsExpanded,
                theme + ": ID collision creates independent definition without overwriting same-name group");
            Assert(page.MoveTabGroupToPane(transferred, false), theme + ": collision group returns"); Pump();
            var leftBefore = vm.LeftPaneTabs.ToArray(); var rightBefore = vm.RightPaneTabs.ToArray();
            bool fail = true;
            NotifyCollectionChangedEventHandler reject = (_, e) => { if (fail && e.Action == NotifyCollectionChangedAction.Add) { fail = false; throw new InvalidOperationException("Injected group insertion failure"); } };
            vm.RightPaneTabs.CollectionChanged += reject;
            try { Assert(!vm.MoveTabGroupToPane(transferred, true), theme + ": group partial failure reported"); }
            finally { vm.RightPaneTabs.CollectionChanged -= reject; }
            Pump();
            Assert(vm.LeftPaneTabs.SequenceEqual(leftBefore) && vm.RightPaneTabs.SequenceEqual(rightBefore) && vm.TabGroups.Contains(transferred) && !vm.RightPaneTabGroups.Contains(transferred)
                && values.Take(2).All(t => t.GroupId == transferred.Id), theme + ": failed group transfer restores tabs, memberships and definitions");
            var settings = new WindowSettings(); vm.SaveTabSession(settings);
            Assert(settings.LeftPaneTabGroupIds.SequenceEqual(vm.LeftPaneTabs.Select(t => t.GroupId)) && settings.LeftPaneTabGroups.Any(g => g.Id == transferred.Id), theme + ": group transfer saves aligned session");
        }
        finally { window.Close(); Pump(); }
    }
}

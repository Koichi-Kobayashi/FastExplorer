using System.Collections.ObjectModel;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Text.Json;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using FastExplorer.Controls;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;
using TabView = Wpf.Ui.Controls.TabView;
using TabViewItem = Wpf.Ui.Controls.TabViewItem;
using Button = System.Windows.Controls.Button;

internal static partial class Program
{
    private static void CheckTabGroups(Application app, string root, string theme)
    {
        CheckCollapsedGroupStartup(root, theme);
        var service = FakeService(Path.Combine(root, "groups-" + theme + ".json"));
        var vm = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
        var values = "ABCDE".Select(c => Tab(c.ToString(), service)).ToArray();
        foreach (var tab in values) { tab.CurrentPath = string.Empty; tab.ViewModel.IsHomePage = false; vm.Tabs.Add(tab); }
        vm.SelectedTab = values[0];
        var page = new ExplorerPage(vm);
        page.Background = (Brush)app.FindResource("ApplicationBackgroundBrush");
        SetField(page, "_cachedWindowSettingsService", service);
        var window = new Window { Content = page, Width = 1200, Height = 600, Left = -10000, Top = -10000, ShowActivated = false, ShowInTaskbar = false };
        var listener = new GroupBindingListener();
        PresentationTraceSources.DataBindingSource.Listeners.Add(listener);
        try
        {
            window.Show(); Pump();
            var owner = Descendants<TabView>(page).Single(v => v.Name == "SinglePaneTabControl");
            Assert(owner.TryCreateTabGroup(values[0], out var a), theme + ": create first group"); Pump();
            Assert(a != null && values[0].GroupId == a.Id && ReferenceEquals(owner.TabGroups, vm.TabGroups), theme + ": Top group creation writes shared model membership");
            Assert(owner.TryEditTabGroup(a!, "作業用", Colors.MediumPurple), theme + ": native group name and color editor API");
            Assert(owner.TryAssignTabToGroup(values[1], a!.Id), theme + ": native membership API");
            Assert(owner.TryCreateTabGroup(values[2], out var b), theme + ": create second group"); Pump();
            Assert(b != null && owner.TryEditTabGroup(b, "調査用", Colors.MediumSeaGreen), theme + ": second independent group");
            CheckApplicationGroupEditor(owner, a!, Descendants<Button>(owner).Single(h => h.IsVisible && ReferenceEquals(h.Tag, a)), theme);
            CheckTopGroupMenuEditor(owner, a!, theme);
            CheckGroupMenuLanguages(owner, a!, theme);
            vm.ChangeTabDisplayModeCommand.Execute(TabDisplayMode.Side); Pump();
            var strip = Descendants<SideTabStrip>(page).Single(s => s.IsVisible);
            var list = (ListBox)strip.FindName("TabList");
            CheckSideGroupHeaderHitArea(vm, owner, strip, a!, theme);
            Assert(list.Items.Cast<ExplorerTab>().SequenceEqual(vm.Tabs), theme + ": Side group view shares original tab identities");
            Assert(Descendants<Button>(strip).Count(h => h.Name == "GroupHeader" && h.IsVisible) == 2, theme + ": Side renders native group sections without an artificial ungrouped header");
            CheckSideGroupCreationEditor(owner, strip, values[4], theme);
            CheckSideGroupColors(vm, owner, strip, a!, b!, values, theme);
            var header = Descendants<Button>(strip).Single(h => h.Name == "GroupHeader" && ReferenceEquals(h.Tag, a));
            var colors = Descendants<Border>(header).Select(border => (border.Background as SolidColorBrush)?.Color);
            Assert(colors.Contains(a.Color), theme + ": Side color dot uses shared native Color");
            header.RaiseEvent(new RoutedEventArgs(Button.ClickEvent, header)); Pump();
            Assert(!a.IsExpanded && ReferenceEquals(vm.SelectedTab, values[0]), theme + ": Side collapse preserves selected content");
            Assert(!Descendants<ListBoxItem>(strip).Any(i => i.IsVisible && ReferenceEquals(i.DataContext, values[0])), theme + ": collapsed members are hidden");
            Assert(Descendants<TextBlock>(header).Any(t => t.Text == a.Header && t.FontWeight == FontWeights.Bold), theme + ": collapsed selected group is indicated on its header");
            vm.ChangeTabDisplayModeCommand.Execute(TabDisplayMode.Top); Pump();
            Assert(!a.IsExpanded && ((TabViewItem)owner.ItemContainerGenerator.ContainerFromItem(values[0])).Visibility == Visibility.Collapsed, theme + ": Top keeps Side collapse state");
            vm.ChangeTabDisplayModeCommand.Execute(TabDisplayMode.Side); Pump();
            owner.TrySetGroupExpanded(a, true); Pump();
            strip = Descendants<SideTabStrip>(page).Single(s => s.IsVisible);
            list = (ListBox)strip.FindName("TabList");
            vm.LockTabCommand.Execute(values[1]); Pump();
            Assert(values[1].IsLocked && values[1].GroupId == a.Id && vm.Tabs.IndexOf(values[1]) < vm.Tabs.IndexOf(values[0]), theme + ": locked group member stays first within its group");
            Assert(owner.TryMoveTabToGroup(values[0], b!.Id), theme + ": shared native drop changes group and appends");
            vm.NormalizeTabLocks(vm.Tabs); Pump();
            strip = Descendants<SideTabStrip>(page).Single(s => s.IsVisible);
            list = (ListBox)strip.FindName("TabList");
            Assert(values[0].GroupId == b.Id && list.Items.Contains(values[0]) && values[1].IsLocked, theme + ": Side membership and lock remain shared after drop");
            void SideDrop(object dragged, object? destination, bool after = false)
            {
                var currentStrip = Descendants<SideTabStrip>(page).Single(s => s.IsVisible);
                var currentList = (ListBox)currentStrip.FindName("TabList");
                FrameworkElement? target = destination is Wpf.Ui.Controls.TabGroup definition
                    ? Descendants<Button>(currentStrip).Single(h => h.Name == "GroupHeader" && ReferenceEquals(h.Tag, definition))
                    : destination is ExplorerTab model ? (FrameworkElement)currentList.ItemContainerGenerator.ContainerFromItem(model) : null;
                var location = target == null ? new Point(20, currentList.ActualHeight - 2)
                    : target.TranslatePoint(new Point(target.ActualWidth / 2, target.ActualHeight * (after ? .75 : .25)), currentList);
                var constructor = typeof(DragEventArgs).GetConstructors(BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic)
                    .Single(c => c.GetParameters().Length == 5);
                var data = new DataObject(dragged is ExplorerTab ? "FastExplorer.SideTabReorder" : "FastExplorer.SideTabGroupReorder", dragged);
                var over = (DragEventArgs)constructor.Invoke(new object[] { data, DragDropKeyStates.None, DragDropEffects.Move, currentList, location });
                over.RoutedEvent = UIElement.DragOverEvent; over.Source = target ?? currentList;
                Invoke(currentStrip, "Tabs_DragOver", currentList, over);
                Assert(over.Handled && over.Effects == DragDropEffects.Move, theme + ": Side group drag accepts the actual header/item/empty target");
                var drop = (DragEventArgs)constructor.Invoke(new object[] { data, DragDropKeyStates.None, over.Effects, currentList, location });
                drop.RoutedEvent = UIElement.DropEvent; drop.Source = target ?? currentList;
                Invoke(currentStrip, "Tabs_Drop", currentList, drop); Pump();
                Assert(drop.Handled && drop.Effects == DragDropEffects.Move, theme + ": Side group drop applies through the routed handler");
            }
            SideDrop(values[0], values[2]);
            Assert(vm.Tabs.IndexOf(values[0]) < vm.Tabs.IndexOf(values[2]), theme + ": actual Side drop reorders within a group");
            SideDrop(values[3], b);
            Assert(values[3].GroupId == b.Id && vm.Tabs.Last(t => t.GroupId == b.Id) == values[3], theme + ": group header drop appends a normal tab");
            SideDrop(values[3], null);
            Assert(values[3].GroupId == null, theme + ": dropping below all sections ungroups a tab");
            SideDrop(b, a, true);
            Assert(vm.Tabs.IndexOf(vm.Tabs.First(t => t.GroupId == b.Id)) > vm.Tabs.IndexOf(values[1]), theme + ": actual group header drag moves all members together");
            Assert(owner.TryMoveTabGroup(b, a), theme + ": group-header drop uses native whole group operation");
            vm.NormalizeTabLocks(vm.Tabs); Pump();
            Assert(vm.Tabs[0].GroupId == b.Id, theme + ": group order is its first member position");
            vm.ChangeTabDisplayModeCommand.Execute(TabDisplayMode.Top); Pump();
            void TopDrop(ExplorerTab dragged, Wpf.Ui.Controls.TabGroup destination)
            {
                var target = Descendants<Button>(owner).Single(h => h.IsVisible && ReferenceEquals(h.Tag, destination));
                var location = target.TranslatePoint(new Point(target.ActualWidth / 2, target.ActualHeight / 2), owner);
                var constructor = typeof(DragEventArgs).GetConstructors(BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic)
                    .Single(c => c.GetParameters().Length == 5);
                SetField(page, "_draggedTab", dragged);
                SetField(page, "_draggedTabItem", owner.ItemContainerGenerator.ContainerFromItem(dragged));
                var data = new DataObject("FastExplorer.PaneTabMove", dragged);
                var over = (DragEventArgs)constructor.Invoke(new object[] { data, DragDropKeyStates.None, DragDropEffects.Move, owner, location });
                over.RoutedEvent = UIElement.DragOverEvent; over.Source = target;
                Invoke(page, "TabControl_DragOver", owner, over);
                Assert(over.Handled && over.Effects == DragDropEffects.Move, theme + ": actual Top header group drag uses the shared operation");
                var drop = (DragEventArgs)constructor.Invoke(new object[] { data, DragDropKeyStates.None, over.Effects, owner, location });
                drop.RoutedEvent = UIElement.DropEvent; drop.Source = target;
                Invoke(page, "TabControl_Drop", owner, drop); Pump();
                Assert(drop.Handled && drop.Effects == DragDropEffects.Move && dragged.GroupId == destination.Id,
                    theme + ": actual Top drop changes the same model membership");
                SetField(page, "_draggedTab", null); SetField(page, "_draggedTabItem", null);
            }
            TopDrop(values[0], a);
            Assert(vm.Tabs.IndexOf(values[1]) < vm.Tabs.IndexOf(values[0]), theme + ": Top group transfer keeps locked members first");
            TopDrop(values[0], b);
            vm.ChangeTabDisplayModeCommand.Execute(TabDisplayMode.Side); Pump();
            strip = Descendants<SideTabStrip>(page).Single(s => s.IsVisible);
            list = (ListBox)strip.FindName("TabList");
            header = Descendants<Button>(strip).Single(h => h.Name == "GroupHeader" && ReferenceEquals(h.Tag, a));
            var menu = CreateApplicationGroupMenu(owner, a!, header);
            Assert(menu != null && menu.Items.Count == 3, theme + ": Side exposes the same edit/ungroup/add menu as Top");
            CheckApplicationGroupEditor(owner, a!, header, theme);
            int count = vm.Tabs.Count;
            ((MenuItem)menu!.Items[2]).RaiseEvent(new RoutedEventArgs(MenuItem.ClickEvent)); Pump();
            var added = vm.SelectedTab!;
            Assert(vm.Tabs.Count == count + 1 && added.GroupId == a.Id && a.IsExpanded, theme + ": native Side group menu adds a tab to the requested group");
            vm.CloseTabCommand.Execute(added); vm.SelectedTab = values[0]; Pump();
            strip = Descendants<SideTabStrip>(page).Single(s => s.IsVisible);
            list = (ListBox)strip.FindName("TabList");
            var item = (ListBoxItem)list.ItemContainerGenerator.ContainerFromItem(values[0]);
            Assert(item.ToolTip as string == values[0].TagToolTip, theme + ": grouped tab keeps full path and tags tooltip");
            Assert(owner.TryAssignTabToGroup(values[4], a.Id), theme + ": tab can enter a group using the shared menu operation");
            Pump();
            Assert(ReferenceEquals(vm.SelectedTab, values[0]), theme + ": membership edits retain selection");
            owner.TrySetGroupExpanded(b, false); Pump();
            var settings = service.GetSettings();
            vm.SaveTabSession(settings); service.SaveSettings(settings);
            var saved = JsonSerializer.Deserialize<WindowSettings>(File.ReadAllText(Path.Combine(root, "groups-" + theme + ".json")),
                new JsonSerializerOptions { NumberHandling = System.Text.Json.Serialization.JsonNumberHandling.AllowNamedFloatingPointLiterals })!;
            Assert(saved.TabGroups.Count == 2 && saved.TabGroupIds.SequenceEqual(vm.Tabs.Select(t => t.GroupId)), theme + ": JSON saves native group definitions and aligned memberships");
            SetField(service, "_settings", saved);
            var restored = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
            Invoke(restored, "RestoreTabs");
            Assert(restored.TabGroups.Select(g => (g.Id, g.Header, g.Color, g.IsExpanded)).SequenceEqual(vm.TabGroups.Select(g => (g.Id, g.Header, g.Color, g.IsExpanded))), theme + ": restart restores complete group definitions");
            Assert(restored.Tabs.Select(t => (t.GroupId, t.IsLocked)).SequenceEqual(vm.Tabs.Select(t => (t.GroupId, t.IsLocked))), theme + ": restart restores tab order, membership and locks");
            vm.ToggleSplitPaneCommand.Execute(null); Pump();
            Assert(vm.LeftPaneTabs.Contains(values[0]) && vm.TabGroups.Contains(a), theme + ": Single to Split carries group state with left tabs");
            var right = Descendants<TabView>(page).Single(v => v.Name == "RightPaneTabControl");
            var rightTab = vm.SelectedRightPaneTab!;
            Assert(right.TryCreateTabGroup(rightTab, out var rightGroup), theme + ": create independent right group"); Pump();
            Assert(rightGroup != null && !vm.TabGroups.Contains(rightGroup) && ReferenceEquals(right.TabGroups, vm.RightPaneTabGroups), theme + ": right group definitions are independent");
            owner = Descendants<TabView>(page).Single(v => v.Name == "LeftPaneTabControl");
            vm.ChangeTabDisplayModeCommand.Execute(TabDisplayMode.Top); Pump();
            Assert(((TabViewItem)right.ItemContainerGenerator.ContainerFromItem(rightTab)).GroupId == rightGroup!.Id,
                theme + ": Top Split shares the independent right group binding");
            var dragConstructor = typeof(DragEventArgs).GetConstructors(BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic)
                .Single(c => c.GetParameters().Length == 5);
            void AcrossPane(TabView from, TabView to, ExplorerTab anchor)
            {
                var target = (TabViewItem)to.ItemContainerGenerator.ContainerFromItem(anchor);
                var point = target.TranslatePoint(new Point(target.ActualWidth / 2, target.ActualHeight / 2), to);
                SetField(page, "_draggedTab", values[0]); SetField(page, "_draggedTabItem", from.ItemContainerGenerator.ContainerFromItem(values[0]));
                var data = new DataObject("FastExplorer.PaneTabMove", values[0]);
                var drop = (DragEventArgs)dragConstructor.Invoke(new object[] { data, DragDropKeyStates.None, DragDropEffects.Move, to, point });
                drop.RoutedEvent = UIElement.DropEvent; drop.Source = target;
                Invoke(page, "TabControl_Drop", to, drop); Pump();
                Assert(to.Items.Contains(values[0]) && values[0].GroupId == anchor.GroupId, theme + ": cross-pane drop uses the destination group of its anchor");
                SetField(page, "_draggedTab", null); SetField(page, "_draggedTabItem", null);
            }
            AcrossPane(owner, right, rightTab);
            AcrossPane(right, owner, values[2]);
            vm.ChangeTabDisplayModeCommand.Execute(TabDisplayMode.Side); Pump();
            Assert(Descendants<SideTabStrip>(page).Where(s => s.IsVisible).Any(s => Descendants<Button>(s).Any(h => ReferenceEquals(h.Tag, rightGroup))),
                theme + ": Side Split renders the independent right group header");
            var rightStrip = Descendants<SideTabStrip>(page).Single(s => s.IsVisible && s.IsRightPane);
            var rightBar = SideColorBar(rightStrip, rightTab);
            Assert(ReferenceEquals(rightBar.Tag, rightGroup) && ((SolidColorBrush)rightBar.Background).Color == rightGroup!.Color,
                theme + ": right pane color bar resolves its own shared group definition");
            Assert(owner.TryRemoveTabGroup(a), theme + ": native ungroup removes only the definition"); Pump();
            Assert(values[1].GroupId == null && values[1].IsLocked && vm.LeftPaneTabs.Contains(values[1]) && rightTab.GroupId == rightGroup!.Id, theme + ": ungroup keeps tabs and locks and does not affect right pane");
            vm.SaveTabSession(settings);
            Assert(settings.LeftPaneTabGroups.Count == 1 && settings.RightPaneTabGroups.Count == 1, theme + ": Split saves independent definitions");
            settings.IsSplitPaneEnabled = true;
            service.SaveSettings(settings);
            var splitRestored = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service) { IsSplitPaneEnabled = true };
            Invoke(splitRestored, "RestoreTabs");
            Assert(splitRestored.TabGroups.Single().Id == b.Id && splitRestored.RightPaneTabGroups.Single().Id == rightGroup!.Id,
                theme + ": restart restores left and right definitions independently");
            Assert(splitRestored.RightPaneTabs.Any(t => t.GroupId == rightGroup!.Id), theme + ": right restart restores membership");
            owner.TrySetGroupExpanded(b, true); Pump();
            for (int i = 0; i < 35; i++)
            {
                var extra = Tab("Long grouped tab title with horizontal scrolling " + i, service);
                extra.GroupId = b.Id;
                vm.LeftPaneTabs.Add(extra);
            }
            Pump();
            var leftStrip = Descendants<SideTabStrip>(page).Single(s => s.IsVisible && !s.IsRightPane);
            var leftList = (ListBox)leftStrip.FindName("TabList");
            var scroll = Child<ScrollViewer>(leftList)!;
            Assert(scroll.ScrollableHeight > 0 && ((System.Windows.Controls.Primitives.ScrollBar)leftStrip.FindName("HorizontalBar")).IsVisible,
                theme + ": grouped tabs support vertical and horizontal scrolling together");
            scroll.ScrollToVerticalOffset(120); Pump();
            Assert(Math.Abs(settings.LeftSideTabVerticalOffset - scroll.VerticalOffset) < 1, theme + ": group scroll position uses existing persistence");
            owner.TrySetGroupExpanded(b, false); Pump();
            Assert(scroll.VerticalOffset <= scroll.ScrollableHeight, theme + ": collapsing a large group clamps scroll safely");
            owner.TrySetGroupExpanded(b, true); Pump();
            var bitmap = new RenderTargetBitmap((int)page.ActualWidth, (int)page.ActualHeight, 96, 96, PixelFormats.Pbgra32);
            bitmap.Render(page); var encoder = new PngBitmapEncoder(); encoder.Frames.Add(BitmapFrame.Create(bitmap));
            using (var output = File.Create(Path.Combine(AppContext.BaseDirectory, "groups-" + theme + ".png"))) encoder.Save(output);
            vm.ToggleSplitPaneCommand.Execute(null); Pump();
            Assert(vm.Tabs.Contains(values[0]) && vm.TabGroups.Contains(b) && vm.RightPaneTabGroups.Contains(rightGroup!), theme + ": Split to Single retains both group sets");
            Assert(!listener.HasPathError, theme + ": grouped headers have no binding path errors");
            var legacy = FakeService(Path.Combine(root, "legacy-groups-" + theme + ".json"));
            SetField(legacy, "_settings", JsonSerializer.Deserialize<WindowSettings>("{\"TabPaths\":[\"\",\"\"]}")!);
            var legacyVm = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: legacy);
            Invoke(legacyVm, "RestoreTabs");
            Assert(legacyVm.Tabs.Count == 2 && legacyVm.TabGroups.Count == 0 && legacyVm.Tabs.All(t => t.GroupId == null), theme + ": old sessions restore as ungrouped tabs");
        }
        finally { PresentationTraceSources.DataBindingSource.Listeners.Remove(listener); window.Close(); Pump(); }
    }

    private static void CheckSideGroupHeaderHitArea(ExplorerPageViewModel vm, TabView owner, SideTabStrip strip,
        Wpf.Ui.Controls.TabGroup group, string theme)
    {
        var originalName = group.Header;
        var originalWidth = strip.Width;
        var originalExpanded = group.IsExpanded;
        var selected = vm.SelectedTab;
        try
        {
            owner.TryEditTabGroup(group, "A", group.Color);
            owner.TrySetGroupExpanded(group, true);
            foreach (double width in new[] { 96d, 180d, 320d })
            {
                strip.Width = width; Pump();
                var header = Descendants<Button>(strip).Single(h => h.Name == "GroupHeader" && ReferenceEquals(h.Tag, group));
                var member = Descendants<ListBoxItem>(strip).First(i => i.IsVisible && i.DataContext is ExplorerTab tab && tab.GroupId == group.Id);
                Assert(header.ActualWidth >= member.ActualWidth - 2,
                    theme + ": group header covers the full tab row width (header=" + header.ActualWidth + ", row=" + member.ActualWidth + ")");
                var rowRight = member.TranslatePoint(new Point(member.ActualWidth - 8, 0), strip).X;
                var headerLeft = header.TranslatePoint(new Point(), strip).X;
                foreach (double x in new[] { (rowRight - headerLeft) * 0.65, rowRight - headerLeft })
                {
                    var point = header.TranslatePoint(new Point(x, header.ActualHeight / 2), strip);
                    var hit = strip.InputHitTest(point) as DependencyObject;
                    while (hit != null && hit is not Button)
                        hit = hit is Visual ? VisualTreeHelper.GetParent(hit) : LogicalTreeHelper.GetParent(hit);
                    Assert(ReferenceEquals(hit, header), theme + ": short group name's empty header area receives input at width " + width);
                    var expanded = group.IsExpanded;
                    ((Button)hit!).RaiseEvent(new RoutedEventArgs(Button.ClickEvent, hit)); Pump();
                    Assert(group.IsExpanded != expanded && vm.SelectedTab == selected,
                        theme + ": clicking header whitespace toggles the shared group without changing selection");
                }
            }
        }
        finally
        {
            strip.Width = originalWidth;
            owner.TryEditTabGroup(group, originalName, group.Color);
            owner.TrySetGroupExpanded(group, originalExpanded);
            Pump();
        }
    }

    private static void CheckCollapsedGroupStartup(string root, string theme)
    {
        foreach (bool split in new[] { false, true })
        foreach (bool delayed in new[] { false, true })
        {
            var service = FakeService(Path.Combine(root, $"startup-groups-{theme}-{split}-{delayed}.json"));
            var settings = service.GetSettings();
            settings.TabDisplayMode = TabDisplayMode.Side;
            settings.IsSplitPaneEnabled = split;
            settings.TabPaths = new() { "", "" };
            settings.LeftPaneTabPaths = new() { "", "" };
            settings.RightPaneTabPaths = new() { "", "" };
            settings.TabGroupIds = new() { "closed-left", null };
            settings.LeftPaneTabGroupIds = new() { "closed-left", null };
            settings.RightPaneTabGroupIds = new() { "closed-right", null };
            settings.TabGroups = new() { new() { Id = "closed-left", Header = "Closed left", IsExpanded = false } };
            settings.LeftPaneTabGroups = settings.TabGroups;
            settings.RightPaneTabGroups = new() { new() { Id = "closed-right", Header = "Closed right", IsExpanded = false } };
            var vm = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service) { IsSplitPaneEnabled = split };
            if (!delayed) Invoke(vm, "RestoreTabs");
            var page = new ExplorerPage(vm);
            SetField(page, "_cachedWindowSettingsService", service);
            var window = new Window { Content = page, Width = 1200, Height = 600, Left = -10000, Top = -10000, ShowActivated = false, ShowInTaskbar = false };
            int loadedChecks = 0;
            int renderChecks = 0;
            void BeforeRender()
            {
                window.UpdateLayout();
                var strips = Descendants<SideTabStrip>(page).Where(s => s.IsVisible).ToArray();
                Assert(strips.Length == (split ? 2 : 1), theme + ": startup uses the saved pane layout");
                foreach (var strip in strips)
                {
                    var owner = (TabView)strip.Owner;
                    var group = owner.TabGroups!.Single();
                    var list = (ListBox)strip.FindName("TabList");
                    Assert(list.Items.Groups?.Count > 0 && !group.IsExpanded, theme + ": collapsed groups are prepared before idle/render");
                    Assert(Descendants<Button>(strip).Any(h => h.IsVisible && ReferenceEquals(h.Tag, group)), theme + ": first grouped frame has its header");
                    Assert(!Descendants<ListBoxItem>(strip).Any(i => i.IsVisible && i.DataContext is ExplorerTab tab && tab.GroupId == group.Id),
                        theme + ": first grouped frame never exposes collapsed member tabs");
                    Assert(owner.SelectedItem is ExplorerTab selected && selected.GroupId == group.Id, theme + ": startup retains selection inside the collapsed group");
                }
                renderChecks++;
            }
            if (!delayed)
                window.Loaded += (_, _) =>
                {
                    foreach (var strip in Descendants<SideTabStrip>(page).Where(s => s.Mode == TabDisplayMode.Side))
                        strip.Loaded += (_, _) =>
                        {
                            Assert(((ListBox)strip.FindName("TabList")).Items.Groups?.Count > 0,
                                theme + ": Loaded prepares grouping synchronously without an idle callback");
                            loadedChecks++;
                        };
                    window.Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Render, new Action(BeforeRender));
                };
            try
            {
                window.Show(); Pump();
                if (delayed)
                {
                    Invoke(vm, "RestoreTabs");
                    // Render runs before ContextIdle; this detects the original one-frame delay.
                    window.Dispatcher.Invoke(new Action(BeforeRender), System.Windows.Threading.DispatcherPriority.Render);
                }
                Assert(renderChecks > 0 && (delayed || loadedChecks == (split ? 2 : 1)), theme + ": startup timing probes executed");
                Pump();
            }
            finally { window.Close(); Pump(); }
        }
    }

    private static Type ApplicationGroupMenus => typeof(TabGroupPresentation).Assembly.GetType("FastExplorer.Controls.TabGroupMenus")!;

    private static Border SideColorBar(SideTabStrip strip, ExplorerTab tab)
    {
        var list = (ListBox)strip.FindName("TabList");
        var item = (ListBoxItem)list.ItemContainerGenerator.ContainerFromItem(tab);
        return (Border)item.Template.FindName("GroupColorBar", item);
    }

    private static void CheckSideGroupColors(ExplorerPageViewModel vm, TabView owner, SideTabStrip strip,
        Wpf.Ui.Controls.TabGroup first, Wpf.Ui.Controls.TabGroup second, ExplorerTab[] tabs, string theme)
    {
        var initialFirst = first.Color;
        var initialSecond = second.Color;
        var selected = vm.SelectedTab;
        Assert(owner.TryEditTabGroup(first, first.Header, Colors.Gray) && owner.TryEditTabGroup(second, second.Header, Colors.Orange), theme + ": set distinct gray and orange group colors");
        Pump();
        foreach (var (group, tab) in new[] { (first, tabs[0]), (second, tabs[2]) })
        {
            var bar = SideColorBar(strip, tab);
            var header = Descendants<Button>(strip).Single(h => h.Name == "GroupHeader" && ReferenceEquals(h.Tag, group));
            var dot = ((Grid)header.Content).Children.OfType<Border>().Single(b => b.Width == 8 && b.Height == 8);
            Assert(ReferenceEquals(bar.Tag, group) && bar.IsVisible && bar.ActualWidth == 2 && !bar.IsHitTestVisible,
                theme + ": grouped tab has a narrow, noninteractive bar referencing the shared definition");
            Assert(((SolidColorBrush)bar.Background).Color == group.Color && ((SolidColorBrush)dot.Background).Color == group.Color,
                theme + ": gray/orange header dots match their member bars");
        }
        Assert(SideColorBar(strip, tabs[4]).Visibility == Visibility.Collapsed, theme + ": ungrouped tab has no color bar");
        tabs[4].GroupId = "missing-group"; Pump();
        Assert(SideColorBar(strip, tabs[4]).Visibility == Visibility.Collapsed, theme + ": unknown group ID has no dummy color bar");
        tabs[4].GroupId = null; Pump();

        vm.SelectedTab = tabs[0]; Pump();
        var list = (ListBox)strip.FindName("TabList");
        var selectedItem = (ListBoxItem)list.ItemContainerGenerator.ContainerFromItem(tabs[0]);
        var selectedBar = SideColorBar(strip, tabs[0]);
        var selectedBackground = (Border)selectedItem.Template.FindName("TabBorder", selectedItem);
        var indicator = (Border)selectedItem.Template.FindName("SelectionIndicator", selectedItem);
        Assert(selectedItem.IsSelected && selectedBar.IsVisible && ((SolidColorBrush)selectedBar.Background).Color == first.Color
            && Equals(selectedBackground.Background, strip.FindResource("AccentFillColorDefaultBrush")), theme + ": selected accent background coexists with the group color bar");
        Assert(indicator.IsVisible && Equals(indicator.Background, strip.FindResource(SystemColors.AccentColorBrushKey)) &&
            indicator.TranslatePoint(new Point(), selectedItem).X > selectedBar.TranslatePoint(new Point(selectedBar.ActualWidth, 0), selectedItem).X,
            theme + ": the selection indicator is inset from the group rail");
        var hovered = (ListBoxItem)list.ItemContainerGenerator.ContainerFromItem(tabs[1]);
        var hoverKey = (DependencyPropertyKey)typeof(UIElement).GetField("IsMouseOverPropertyKey", BindingFlags.Static | BindingFlags.NonPublic)!.GetValue(null)!;
        var writeFlag = typeof(UIElement).GetMethod("WriteFlag", BindingFlags.Instance | BindingFlags.NonPublic)!;
        var hoverFlag = Enum.Parse(writeFlag.GetParameters()[0].ParameterType, "IsMouseOverCache");
        try
        {
            writeFlag.Invoke(hovered, new[] { hoverFlag, (object)true }); hovered.SetValue(hoverKey, true); Pump();
            Assert(hovered.IsMouseOver && SideColorBar(strip, tabs[1]).IsVisible
                && Equals(((Border)hovered.Template.FindName("TabBorder", hovered)).Background, strip.FindResource("SubtleFillColorSecondaryBrush")),
                theme + ": hovered background coexists with the member color bar");
        }
        finally { writeFlag.Invoke(hovered, new[] { hoverFlag, (object)false }); hovered.SetValue(hoverKey, false); Pump(); }
        vm.LockTabCommand.Execute(tabs[0]); Pump();
        var locked = (ListBoxItem)list.ItemContainerGenerator.ContainerFromItem(tabs[0]);
        Assert(tabs[0].IsLocked && locked.IsSelected && SideColorBar(strip, tabs[0]).IsVisible
            && Descendants<Wpf.Ui.Controls.SymbolIcon>(locked).Any(i => i.IsVisible && i.Symbol == Wpf.Ui.Controls.SymbolRegular.LockClosed20),
            theme + ": selected locked tab retains the lock icon and group color bar");
        vm.UnlockTabCommand.Execute(tabs[0]); Pump();

        var liveBar = SideColorBar(strip, tabs[0]);
        var liveHeader = Descendants<Button>(strip).Single(h => h.Name == "GroupHeader" && ReferenceEquals(h.Tag, first));
        var liveDot = ((Grid)liveHeader.Content).Children.OfType<Border>().Single(b => b.Width == 8 && b.Height == 8);
        Assert(owner.TryEditTabGroup(first, first.Header, Colors.DeepPink), theme + ": change shared group color through edit API"); Pump();
        Assert(ReferenceEquals(liveBar, SideColorBar(strip, tabs[0])) && ((SolidColorBrush)liveBar.Background).Color == Colors.DeepPink
            && ((SolidColorBrush)liveDot.Background).Color == Colors.DeepPink, theme + ": Color binding updates existing dot and bar without recreation or restart");
        Assert(owner.TryAssignTabToGroup(tabs[1], null), theme + ": remove member for bar update"); Pump();
        Assert(SideColorBar(strip, tabs[1]).Visibility == Visibility.Collapsed, theme + ": removing membership hides the color bar");
        Assert(owner.TryAssignTabToGroup(tabs[1], first.Id), theme + ": restore membership"); Pump();
        Assert(((SolidColorBrush)SideColorBar(strip, tabs[1]).Background).Color == first.Color, theme + ": reassigned tab uses current group color");
        vm.ChangeTabDisplayModeCommand.Execute(TabDisplayMode.Top); Pump();
        Assert(owner.TabGroups!.Contains(first) && first.Color == Colors.DeepPink, theme + ": Top switch preserves shared group color");
        vm.ChangeTabDisplayModeCommand.Execute(TabDisplayMode.Side); Pump();
        Assert(((SolidColorBrush)SideColorBar(strip, tabs[0]).Background).Color == first.Color, theme + ": returning to Side retains the shared color");
        Assert(owner.TryEditTabGroup(first, first.Header, initialFirst) && owner.TryEditTabGroup(second, second.Header, initialSecond), theme + ": restore group colors");
        vm.SelectedTab = selected; Pump();
    }

    private static System.Windows.Controls.Primitives.Popup? CurrentGroupEditor(TabView owner) =>
        (System.Windows.Controls.Primitives.Popup?)ApplicationGroupMenus.GetMethod("ActiveEditor", BindingFlags.Static | BindingFlags.NonPublic)!.Invoke(null, new object[] { owner });

    private static void CheckSideGroupCreationEditor(TabView owner, SideTabStrip strip, ExplorerTab tab, string theme)
    {
        foreach (bool cancel in new[] { false, true })
        {
            Pump();
            var list = (ListBox)strip.FindName("TabList");
            var original = (ListBoxItem)list.ItemContainerGenerator.ContainerFromItem(tab);
            bool unloaded = false;
            original.Unloaded += (_, _) => unloaded = true;
            var menu = original.ContextMenu;
            menu.PlacementTarget = original;
            menu.IsOpen = true; Pump();
            var submenu = menu.Items.OfType<MenuItem>().Single(m => m.Name == "TabGroupMenu");
            var create = (MenuItem)submenu.Items[0];
            create.RaiseEvent(new RoutedEventArgs(MenuItem.ClickEvent));
            Assert(CurrentGroupEditor(owner)?.IsOpen != true, theme + ": creation does not open the editor inside MenuItem.Click");
            var group = owner.TabGroups!.Single(g => g.Id == tab.GroupId);
            var initial = (group.Header, group.Color);
            var wait = Stopwatch.StartNew();
            while (CurrentGroupEditor(owner)?.IsOpen != true && wait.Elapsed < TimeSpan.FromSeconds(3)) { Pump(); System.Threading.Thread.Sleep(10); }
            var popup = CurrentGroupEditor(owner);
            Assert(!menu.IsOpen && popup?.IsOpen == true, theme + ": actual Side context-menu creation opens the editor after menu closure");
            Assert(unloaded && !original.IsLoaded, theme + ": actual Side regrouping unloads the original ListBoxItem");
            Assert(popup!.PlacementTarget is Button { IsLoaded: true, Tag: Wpf.Ui.Controls.TabGroup anchor } && ReferenceEquals(anchor, group),
                theme + ": editor is anchored to the newly generated Side group header");
            Invoke(strip, "QueueGroupRefresh"); Pump();
            Assert(popup.IsOpen && popup.PlacementTarget is FrameworkElement { IsLoaded: true }, theme + ": further Side reconstruction keeps the editor open and reanchors it");
            var content = (Border)popup.Child;
            Descendants<TextBox>(content).Single(t => t.Name == "GroupName").Text = "Created through Side menu";
            Descendants<Button>(content).Single(b => Equals(b.Tag, Colors.OrangeRed)).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
            var currentHeader = (Button)popup.PlacementTarget;
            var marker = ((Grid)currentHeader.Content).Children.OfType<Border>().Single(b => b.Width == 8 && b.Height == 8);
            Assert(((SolidColorBrush)marker.Background).Color == Colors.OrangeRed, theme + ": rebuilt Side header still previews the draft color");
            Assert(popup.IsOpen && (group.Header, group.Color) == initial, theme + ": new group remains editable without prematurely saving drafts");
            Descendants<Button>(content).Single(b => b.Name == (cancel ? "CancelGroupChanges" : "ApplyGroupChanges")).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
            Pump();
            Assert(!popup.IsOpen && CurrentGroupEditor(owner) == null, theme + ": new-group editor closes cleanly");
            Assert(cancel ? (group.Header, group.Color) == initial : group.Header == "Created through Side menu" && group.Color == Colors.OrangeRed,
                theme + ": creation path applies edits or keeps the default group on cancellation");
            Assert(((SolidColorBrush)SideColorBar(strip, tab).Background).Color == group.Color,
                theme + ": editing UI applies the group color to member bars immediately");
            Assert(owner.TryRemoveTabGroup(group), theme + ": clean up creation-path test group"); Pump();
        }
    }

    private static void CheckTopGroupMenuEditor(TabView owner, Wpf.Ui.Controls.TabGroup group, string theme)
    {
        var initial = (group.Header, group.Color);
        foreach (bool cancel in new[] { false, true })
        {
            var header = Descendants<Button>(owner).Single(h => h.IsVisible && ReferenceEquals(h.Tag, group));
            var menu = header.ContextMenu;
            menu.IsOpen = true; Pump();
            ((MenuItem)menu.Items[0]).RaiseEvent(new RoutedEventArgs(MenuItem.ClickEvent));
            Assert(CurrentGroupEditor(owner)?.IsOpen != true, theme + ": Top editing is deferred beyond MenuItem.Click");
            var wait = Stopwatch.StartNew();
            while (CurrentGroupEditor(owner)?.IsOpen != true && wait.Elapsed < TimeSpan.FromSeconds(3)) { Pump(); System.Threading.Thread.Sleep(10); }
            var popup = CurrentGroupEditor(owner);
            Assert(!menu.IsOpen && popup?.IsOpen == true && ReferenceEquals(popup.PlacementTarget, header), theme + ": actual Top menu opens the editor at its current group header");
            var content = (Border)popup!.Child;
            Descendants<TextBox>(content).Single(t => t.Name == "GroupName").Text = "Edited through Top menu";
            Descendants<Button>(content).Single(b => Equals(b.Tag, Colors.OrangeRed)).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
            Descendants<Button>(content).Single(b => b.Name == (cancel ? "CancelGroupChanges" : "ApplyGroupChanges")).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
            Pump();
            Assert(!popup.IsOpen && CurrentGroupEditor(owner) == null, theme + ": Top editor closes cleanly");
            Assert(cancel ? (group.Header, group.Color) == initial : group.Header == "Edited through Top menu" && group.Color == Colors.OrangeRed,
                theme + ": Top menu editing applies or cancels name and color changes");
            Assert(owner.TryEditTabGroup(group, initial.Header, initial.Color), theme + ": restore Top menu test edits"); Pump();
        }
    }

    private static void CheckGroupMenuLanguages(TabView owner, Wpf.Ui.Controls.TabGroup group, string theme)
    {
        var previous = FastExplorer.Helpers.LocalizationHelper.CurrentLanguageCode;
        var originalName = group.Header;
        try
        {
            foreach (var language in new[] { "ja-JP", "en-US", "de-DE", "es-ES", "fr-FR", "hi-IN", "ko-KR", "zh-Hans" })
            {
                FastExplorer.Helpers.LocalizationHelper.CurrentLanguageCode = language;
                Pump();
                var header = Descendants<Button>(owner).Single(h => h.IsVisible && ReferenceEquals(h.Tag, group));
                var top = header.ContextMenu;
                Assert(top != null && ReferenceEquals(top.PlacementTarget, header), theme + ": Top header has application menu for mouse and keyboard");
                top!.IsOpen = true; Pump();
                var side = CreateApplicationGroupMenu(owner, group, header);
                var keys = new[] { "TabGroupEdit", "TabGroupUngroup", "TabGroupAddTab" };
                for (int i = 0; i < keys.Length; i++)
                {
                    var expected = FastExplorer.Helpers.LocalizationHelper.GetString(keys[i]);
                    Assert(expected != keys[i] && !string.IsNullOrWhiteSpace(expected), language + ": group menu resource exists");
                    Assert(Equals(((MenuItem)top.Items[i]).Header, expected) && Equals(((MenuItem)side.Items[i]).Header, expected),
                        theme + "/" + language + ": Top and Side use the current language");
                }
                top.IsOpen = false; Pump();
                Assert(group.Header == originalName, language + ": changing UI language preserves the user group name");
            }
        }
        finally { FastExplorer.Helpers.LocalizationHelper.CurrentLanguageCode = previous; Pump(); }
    }

    private static ContextMenu CreateApplicationGroupMenu(TabView owner, Wpf.Ui.Controls.TabGroup group, FrameworkElement target) =>
        (ContextMenu)ApplicationGroupMenus.GetMethod("CreateGroupMenu", BindingFlags.Static | BindingFlags.NonPublic)!.Invoke(null, new object[] { owner, group, target })!;

    private static void CheckApplicationGroupEditor(TabView owner, Wpf.Ui.Controls.TabGroup group, FrameworkElement target, string theme)
    {
        var method = ApplicationGroupMenus.GetMethod("BuildEditor", BindingFlags.Static | BindingFlags.NonPublic)!;
        var popup = (System.Windows.Controls.Primitives.Popup)method.Invoke(null, new object[] { owner, group, target })!;
        var content = (Border)popup.Child;
        var name = Descendants<TextBox>(content).Single(t => t.Name == "GroupName");
        var initial = (group.Header, group.Color);
        var backgrounds = (Panel)owner.Template.FindName("PART_GroupBackgrounds", owner);
        var background = backgrounds.Children.OfType<Border>().FirstOrDefault(b => b.Background is SolidColorBrush brush
            && brush.Color.R == initial.Color.R && brush.Color.G == initial.Color.G && brush.Color.B == initial.Color.B);
        name.Text = "Cancelled draft";
        Descendants<Button>(content).First(b => b.Tag is Color).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
        Pump();
        var native = ((Panel)owner.Template.FindName("PART_GroupHeaders", owner)).Children.OfType<Button>().Single(h => ReferenceEquals(h.Tag, group));
        Assert(((SolidColorBrush)native.BorderBrush).Color == Colors.DodgerBlue, theme + ": draft color previews on the Top group underline");
        Assert(((SolidColorBrush)((Wpf.Ui.Controls.Button)native).MouseOverBorderBrush).Color == Colors.DodgerBlue
            && ((SolidColorBrush)((Wpf.Ui.Controls.Button)native).PressedBorderBrush).Color == Colors.DodgerBlue,
            theme + ": hover and press keep the preview color");
        if (native.IsVisible && !SystemParameters.HighContrast && !Wpf.Ui.Appearance.ApplicationThemeManager.IsHighContrast())
            Assert(background != null && ((SolidColorBrush)background.Background).Color == Color.FromArgb((byte)(Colors.DodgerBlue.A * .12), 30, 144, 255),
                theme + ": the Top group background previews the selected color");
        Border? sideMarker = target is Button { Content: Grid side } ? side.Children.OfType<Border>().FirstOrDefault(b => b.Width == 8 && b.Height == 8) : null;
        if (sideMarker != null)
            Assert(((SolidColorBrush)sideMarker.Background).Color == Colors.DodgerBlue && System.Windows.Data.BindingOperations.IsDataBound(sideMarker, Border.BackgroundProperty),
                theme + ": Side marker previews without losing its binding");
        Assert((group.Header, group.Color) == initial, theme + ": group editor keeps name and color as drafts");
        Descendants<Button>(content).Single(b => b.Name == "CancelGroupChanges").RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
        Pump();
        Assert(((SolidColorBrush)native.BorderBrush).Color == initial.Color, theme + ": cancel restores the Top group underline");
        if (sideMarker != null) Assert(((SolidColorBrush)sideMarker.Background).Color == initial.Color, theme + ": cancel restores the Side marker");
        Assert((group.Header, group.Color) == initial, theme + ": cancel leaves group state unchanged");
        popup = (System.Windows.Controls.Primitives.Popup)method.Invoke(null, new object[] { owner, group, target })!;
        content = (Border)popup.Child;
        Descendants<TextBox>(content).Single(t => t.Name == "GroupName").Text = "Edited group";
        Descendants<Button>(content).First(b => Equals(b.Tag, Colors.DodgerBlue)).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
        Descendants<Button>(content).Single(b => b.Name == "ApplyGroupChanges").RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
        Assert(group.Header == "Edited group" && group.Color == Colors.DodgerBlue, theme + ": editor applies name and color through the public API");
        Assert(owner.TryEditTabGroup(group, initial.Header, initial.Color), theme + ": restore edited group");
    }

    private sealed class GroupBindingListener : TraceListener
    {
        public bool HasPathError;
        public override void Write(string? message) { if (message?.Contains("BindingExpression path error") == true) HasPathError = true; }
        public override void WriteLine(string? message) => Write(message);
    }
}

using System.Collections.ObjectModel;
using System.Collections.Specialized;
using System.IO;
using System.Reflection;
using System.Text.Json;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Media;
using FastExplorer.Controls;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;
using Wpf.Ui.Controls;
using Button = System.Windows.Controls.Button;

internal static partial class Program
{
    private static void CheckSideAppendDrops(string root, string theme)
    {
        foreach (bool split in new[] { false, true })
        foreach (int count in new[] { 6, 35 })
        foreach (var preference in Enum.GetValues<SideTabInsertionPosition>())
        {
            var service = FakeService(Path.Combine(root, Guid.NewGuid() + ".json"));
            service.GetSettings().SideTabInsertionPosition = preference;
            service.GetSettings().IsSplitPaneEnabled = split;
            var vm = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service) {
                IsSplitPaneEnabled = split, TabDisplayMode = TabDisplayMode.Side
            };
            var collections = split ? new[] { vm.LeftPaneTabs, vm.RightPaneTabs } : [vm.Tabs];
            foreach (var tabs in collections)
            {
                var groups = tabs == vm.RightPaneTabs ? vm.RightPaneTabGroups : vm.TabGroups;
                groups.Add(new TabGroup { Id = "a", Header = "Group A", Color = Colors.Coral });
                groups.Add(new TabGroup { Id = "b", Header = "Group B", Color = Colors.SteelBlue, IsExpanded = false });
                for (int i = 0; i < count; i++)
                {
                    var tab = Tab("Append " + i, service);
                    var folder = Path.Combine(root, "append-folder-" + i); Directory.CreateDirectory(folder);
                    tab.CurrentPath = folder; tab.ViewModel.CurrentPath = folder; tab.ViewModel.IsHomePage = false;
                    tab.IsLocked = i == 0; tab.GroupId = i is 1 or 2 ? "a" : i == 3 ? "b" : null;
                    tabs.Add(tab);
                }
            }
            if (split) { vm.SelectedLeftPaneTab = vm.LeftPaneTabs[2]; vm.SelectedRightPaneTab = vm.RightPaneTabs[2]; }
            else vm.SelectedTab = vm.Tabs[2];
            var page = new ExplorerPage(vm); SetField(page, "_cachedWindowSettingsService", service);
            var window = new Window { Content = page, Width = 1200, Height = 650, Left = -10000, Top = -10000, ShowActivated = false, ShowInTaskbar = false };
            try
            {
                window.Show(); Pump();
                SideTabStrip Strip(ObservableCollection<ExplorerTab> tabs) => Descendants<SideTabStrip>(page).Single(s => s.IsVisible && ReferenceEquals(s.Owner.ItemsSource, tabs));
                DragEventArgs Args(FrameworkElement surface, Point point, IDataObject data, RoutedEvent routed)
                {
                    var ctor = typeof(DragEventArgs).GetConstructors(BindingFlags.Instance | BindingFlags.NonPublic | BindingFlags.Public).Single(c => c.GetParameters().Length == 5);
                    var e = (DragEventArgs)ctor.Invoke([data, DragDropKeyStates.None, DragDropEffects.Move, surface, point]);
                    e.RoutedEvent = routed; return e;
                }
                DragEventArgs Append(SideTabStrip strip, IDataObject data, bool apply = true, bool accepted = true)
                {
                    var area = (FrameworkElement)strip.FindName("AppendDropArea");
                    var button = (Button)strip.FindName("AddTabButton");
                    var bottom = button.TranslatePoint(new Point(0, button.ActualHeight), area).Y;
                    Assert(area.ActualHeight - bottom >= 8, "Append whitespace remains available even with 35 tabs");
                    var point = new Point(area.ActualWidth / 2, (bottom + area.ActualHeight) / 2);
                    Assert(area.InputHitTest(point) is DependencyObject hit && (ReferenceEquals(hit, area) || Descendants<FrameworkElement>(area).Contains(hit)), "Whitespace participates in hit testing");
                    var over = Args(area, point, data, UIElement.PreviewDragOverEvent); area.RaiseEvent(over);
                    Assert(over.Handled && over.Effects == (accepted ? DragDropEffects.Move : DragDropEffects.None), "Whitespace preflight matches existing move rules");
                    bool Feedback() => AdornerLayer.GetAdornerLayer(area)?.GetAdorners(area)?.Any(a => a.GetType().Name == "Feedback") == true;
                    Assert(Feedback() == accepted, "Append feedback matches drop acceptance");
                    if (accepted)
                    {
                        var feedback = AdornerLayer.GetAdornerLayer(area)!.GetAdorners(area)!.Single(a => a.GetType().Name == "Feedback");
                        var line = (double)feedback.GetType().GetProperty("AppendTop", BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(feedback)!;
                        var list = (ListBox)strip.FindName("TabList");
                        var entries = Descendants<FrameworkElement>(list).Where(item => item.IsVisible &&
                            (item is ListBoxItem || item is Button { Tag: TabGroup })).ToArray();
                        var scroll = Descendants<ScrollViewer>(list).First();
                        var viewportEnd = scroll.TranslatePoint(new Point(0, scroll.ActualHeight), area).Y;
                        var rowEnd = entries.Select(item => item.TranslatePoint(new Point(0, item.ActualHeight), area).Y)
                            .DefaultIfEmpty(list.TranslatePoint(new Point(), area).Y).Max();
                        Assert(Math.Abs(line - Math.Min(rowEnd, viewportEnd)) < 1, "Append line is directly below the final tab or at the scrolled viewport edge");
                        Assert(line <= button.TranslatePoint(new Point(), area).Y, "Append line stays above the add button");
                    }
                    if (!apply)
                    {
                        var leave = Args(area, point, data, UIElement.PreviewDragLeaveEvent); area.RaiseEvent(leave);
                        Assert(!Feedback(), "DragLeave removes append feedback"); return over;
                    }
                    var drop = Args(area, point, data, UIElement.PreviewDropEvent); area.RaiseEvent(drop); Pump();
                    Assert(drop.Handled && drop.Effects == (accepted ? DragDropEffects.Move : DragDropEffects.None), "Whitespace executes the same planned move");
                    Assert(!Feedback(), "Drop clears append feedback"); return drop;
                }
                foreach (var tabs in collections)
                {
                    var strip = Strip(tabs); var other = collections.Where(c => c != tabs).SelectMany(c => c).ToArray();
                    var selection = strip.Owner.SelectedItem;
                    var locked = tabs.Where(t => t.IsLocked).ToArray();
                    foreach (var moving in new[] { tabs[1], tabs[3], tabs[4] })
                    {
                        var before = tabs.Where(t => t != moving).ToArray();
                        Append(strip, new DataObject("FastExplorer.SideTabReorder", moving));
                        Assert(tabs[^1] == moving && moving.GroupId == null, "Grouped and ungrouped tabs append outside all groups");
                        Assert(tabs.Take(tabs.Count - 1).SequenceEqual(before), "All other tabs keep their exact order");
                        Assert(tabs.Where(t => t.IsLocked).SequenceEqual(locked) && tabs[0] == locked[0], "Locked prefix and its order are preserved");
                        Assert(ReferenceEquals(strip.Owner.SelectedItem, selection), "Local reorder retains the selected tab");
                    }
                    Assert(collections.Where(c => c != tabs).SelectMany(c => c).SequenceEqual(other), "Local append never changes the opposite pane");
                    int mutations = 0; NotifyCollectionChangedEventHandler changed = (_, _) => mutations++;
                    tabs.CollectionChanged += changed;
                    try { Append(strip, new DataObject("FastExplorer.SideTabReorder", tabs[^1])); }
                    finally { tabs.CollectionChanged -= changed; }
                    Assert(mutations == 0, "Dropping the last tab again does not reorder or persist collection changes");
                    var lockOrder = tabs.ToArray();
                    Append(strip, new DataObject("FastExplorer.SideTabReorder", tabs[0]));
                    Assert(tabs.SequenceEqual(lockOrder) && tabs[0].IsLocked, "Locked tab keeps its existing locked region instead of crossing normal tabs");
                    var snapshot = tabs.ToArray();
                    Append(strip, new DataObject("FastExplorer.SideTabReorder", tabs[1]), apply: false);
                    Assert(tabs.SequenceEqual(snapshot), "Cancelled preview does not mutate tabs");
                    Append(strip, new DataObject("FastExplorer.SideTabGroupReorder", (tabs == vm.RightPaneTabs ? vm.RightPaneTabGroups : vm.TabGroups)[0]), accepted: false);
                    Append(strip, new DataObject(DataFormats.FileDrop, new[] { root }), accepted: false);
                    var groups = tabs == vm.RightPaneTabs ? vm.RightPaneTabGroups : vm.TabGroups;
                    Assert(groups[0].Header == "Group A" && groups[0].Color == Colors.Coral && !groups[1].IsExpanded, "Group metadata and collapsed state survive append");
                    var scroll = Descendants<ScrollViewer>((ListBox)strip.FindName("TabList")).First();
                    if (count == 35)
                    {
                        scroll.ScrollToVerticalOffset(scroll.ScrollableHeight / 2); Pump();
                        var moving = tabs[1]; Append(strip, new DataObject("FastExplorer.SideTabReorder", moving));
                        Assert(tabs[^1] == moving && scroll.VerticalOffset > 0, "Scrolled whitespace means collection tail and reveals the moved tab");
                    }
                }
                if (split)
                {
                    foreach (bool right in new[] { true, false })
                    {
                        var source = right ? vm.LeftPaneTabs : vm.RightPaneTabs;
                        var destination = right ? vm.RightPaneTabs : vm.LeftPaneTabs;
                        var moving = source[1]; var identity = moving.ViewModel;
                        var before = destination.ToArray();
                        Append(Strip(destination), new DataObject("FastExplorer.SideTabReorder", moving));
                        Assert(!source.Contains(moving) && destination[^1] == moving && moving.GroupId == null && ReferenceEquals(identity, moving.ViewModel), "Cross-pane append moves the original tab, without duplication or group inheritance");
                        Assert(destination.Take(destination.Count - 1).SequenceEqual(before), "Cross-pane append preserves destination order");
                    }
                    var emptyOwner = Strip(vm.RightPaneTabs).Owner;
                    vm.RightPaneTabs.Clear(); Pump();
                    // The production strip lives inside selected tab content, which
                    // disappears at zero tabs. Host the same control independently
                    // to exercise the empty-target handler without changing that rule.
                    var emptyStrip = new SideTabStrip { Owner = emptyOwner, DataContext = page, SettingsService = service, Mode = TabDisplayMode.Side };
                    var emptyWindow = new Window { Content = emptyStrip, Width = 200, Height = 400, Left = -10000, Top = -10000, ShowActivated = false, ShowInTaskbar = false };
                    try
                    {
                        emptyWindow.Show(); Pump();
                        var only = vm.LeftPaneTabs.First(t => !t.IsLocked);
                        Append(emptyStrip, new DataObject("FastExplorer.SideTabReorder", only));
                        Assert(vm.RightPaneTabs.Count == 1 && vm.RightPaneTabs[0] == only, "Empty destination accepts a tab");
                        Append(emptyStrip, new DataObject("FastExplorer.SideTabReorder", only));
                        Assert(vm.RightPaneTabs.Count == 1, "Single-tab append does not duplicate the tab");
                    }
                    finally { emptyWindow.Close(); Pump(); }
                }
                foreach (var tabs in collections)
                {
                    var strip = Strip(tabs); var button = (Button)strip.FindName("AddTabButton");
                    int previous = tabs.Count;
                    var area = (FrameworkElement)strip.FindName("AppendDropArea");
                    var overAdd = Args(area, button.TranslatePoint(new Point(button.ActualWidth / 2, button.ActualHeight / 2), area),
                        new DataObject("FastExplorer.SideTabReorder", tabs[^1]), UIElement.PreviewDropEvent);
                    area.RaiseEvent(overAdd); Pump();
                    Assert(tabs.Count == previous && overAdd.Effects == DragDropEffects.None, "Dropping on the add button cannot create or move tabs");
                    typeof(Button).GetMethod("OnClick", BindingFlags.Instance | BindingFlags.NonPublic)!.Invoke(button, null); Pump();
                    Assert(tabs.Count == previous + 1 && tabs.Contains((ExplorerTab)strip.Owner.SelectedItem), "The add button still creates and selects a new tab");
                    Models.Add(((ExplorerTab)strip.Owner.SelectedItem).ViewModel);
                }
                var settings = service.GetSettings(); vm.SaveTabSession(settings); service.SaveSettings(settings);
                var reloaded = JsonSerializer.Deserialize<WindowSettings>(File.ReadAllText((string)GetField(service, "_settingsFilePath")!),
                    new JsonSerializerOptions { NumberHandling = System.Text.Json.Serialization.JsonNumberHandling.AllowNamedFloatingPointLiterals })!;
                var restoredService = FakeService(Path.Combine(root, Guid.NewGuid() + ".json")); SetField(restoredService, "_settings", reloaded);
                var restored = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: restoredService) { IsSplitPaneEnabled = split };
                Invoke(restored, "RestoreTabs"); Pump();
                var restoredCollections = split ? new[] { restored.LeftPaneTabs, restored.RightPaneTabs } : [restored.Tabs];
                for (int i = 0; i < collections.Length; i++)
                {
                    Assert(restoredCollections[i].Select(t => (t.CurrentPath, t.GroupId, t.IsLocked)).SequenceEqual(collections[i].Select(t => (t.CurrentPath, t.GroupId, t.IsLocked))), "Session roundtrip retains pane, order, group membership and locks");
                    foreach (var tab in restoredCollections[i]) Models.Add(tab.ViewModel);
                    var selected = !split ? vm.SelectedTab : i == 0 ? vm.SelectedLeftPaneTab : vm.SelectedRightPaneTab;
                    var restoredSelected = !split ? restored.SelectedTab : i == 0 ? restored.SelectedLeftPaneTab : restored.SelectedRightPaneTab;
                    Assert(restoredCollections[i].IndexOf(restoredSelected!) == collections[i].IndexOf(selected!), "Session roundtrip retains the selected tab in each pane");
                }
                vm.ChangeTabDisplayModeCommand.Execute(TabDisplayMode.Top); Pump();
                vm.ChangeTabDisplayModeCommand.Execute(TabDisplayMode.Side); Pump();
                foreach (var tabs in collections) Assert(Strip(tabs).Owner.Items.Count == tabs.Count, "Top/Side switch retains the reordered collection");
                Console.WriteLine($"PASS append drops {theme}/{split}/{count}/{preference}");
            }
            finally { window.Close(); Pump(); }
        }
    }
}

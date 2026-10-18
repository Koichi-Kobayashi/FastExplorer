using System.IO;
using System.Collections.Specialized;
using System.Xml.Linq;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Documents;
using FastExplorer.Controls;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;
using FastExplorer.Data;
using Microsoft.Data.Sqlite;
using Wpf.Ui.Controls;
using MenuItem = System.Windows.Controls.MenuItem;
using Button = System.Windows.Controls.Button;

internal static partial class Program
{
    private static void CheckPaneTabMoves(Application app, string root, string theme)
    {
        CheckPaneSelectionAfterMove(root);
        var service = FakeService(Path.Combine(root, "pane-moves-" + theme + ".json"));
        service.GetSettings().IsSplitPaneEnabled = true;
        var vm = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service) { IsSplitPaneEnabled = true };
        var moving = Tab("Moving", service);
        var left = Tab("Left", service);
        var right = Tab("Right", service);
        foreach (var t in new[] { moving, left, right }) { t.CurrentPath = string.Empty; t.ViewModel.IsHomePage = false; }
        vm.LeftPaneTabs.Add(moving); vm.LeftPaneTabs.Add(left); vm.RightPaneTabs.Add(right);
        vm.SelectedLeftPaneTab = left; vm.SelectedRightPaneTab = right; vm.ActivePane = 0;
        var originalViewModel = moving.ViewModel;
        var originalId = moving.Id;
        var databasePath = Path.Combine(root, "pane-move-tags-" + theme + ".db");
        using var connection = new SqliteConnection(new SqliteConnectionStringBuilder { DataSource = databasePath, Pooling = false }.ToString());
        connection.Open();
        var bootstrap = typeof(DbInitializer).Assembly.GetType("FastExplorer.Data.DbBootstrapper")!;
        Await((Task)bootstrap.GetMethod("EnsureDatabaseAsync")!.Invoke(null, [connection, "PaneMoveTest", "1", CancellationToken.None])!);
        var database = (TagDatabaseService)Activator.CreateInstance(typeof(TagDatabaseService), BindingFlags.Instance | BindingFlags.NonPublic, null, [databasePath, 2], null)!;
        foreach (var t in new[] { moving, left, right })
            typeof(ExplorerViewModel).GetProperty("TagDatabase", BindingFlags.Instance | BindingFlags.NonPublic)!.SetValue(t.ViewModel, database);
        var page = new ExplorerPage(vm);
        SetField(page, "_cachedWindowSettingsService", service);
        var window = new Window { Content = page, Width = 1200, Height = 600, Left = -10000, Top = -10000, ShowActivated = false, ShowInTaskbar = false };
        try
        {
            window.Show(); Pump();
            var working = Path.Combine(root, "move-state-" + theme);
            Directory.CreateDirectory(working);
            foreach (var name in new[] { "個人開発", "重要" })
            {
                var key = TagKeysRepository.CreateTagKeyAsync(connection, name, "#123456", name == "重要" ? 1 : 0); Await(key);
                Await(TagAssignmentsRepository.AssignTagAsync(connection, working, key.Result));
            }
            moving.CurrentPath = working; moving.ViewModel.CurrentPath = working; Pump();
            WaitForTags(() => moving.FolderTagLabel == "[個人開 +1]");
            var tagLabel = moving.FolderTagLabel;
            var tooltip = moving.TagToolTip;
            var back = (Stack<string>)GetField(originalViewModel, "_backHistory")!;
            var forward = (Stack<string>)GetField(originalViewModel, "_forwardHistory")!;
            back.Push(root); forward.Push(working);
            originalViewModel.ApplyDisplayDensity(DisplayDensity.Compact);
            originalViewModel.ZoomFileList(1);
            var zoom = originalViewModel.TemporaryZoom;
            originalViewModel.ViewMode = ViewMode.SmallIcons;
            SetField(originalViewModel, "_sortColumn", "LastModified");
            SetField(originalViewModel, "_sortAscending", false);
            Invoke(originalViewModel, "UpdateFileSystemWatcher", working);
            var watcher = GetField(originalViewModel, "_fileSystemWatcher");
            Assert(watcher != null, theme + ": live watcher fixture initialized");
            foreach (var mode in new[] { TabDisplayMode.Top, TabDisplayMode.Side })
            {
                vm.ChangeTabDisplayModeCommand.Execute(mode); Pump();
                void Drop(ExplorerTab tab, bool toRight, object? target, bool after = false, string? format = null, bool apply = true, bool gap = false)
                {
                    var owner = Descendants<TabView>(page).Single(v => v.Name == (toRight ? "RightPaneTabControl" : "LeftPaneTabControl"));
                    var strip = Descendants<SideTabStrip>(page).Single(s => ReferenceEquals(s.Owner, owner));
                    FrameworkElement surface = mode == TabDisplayMode.Side ? (ListBox)strip.FindName("TabList") : owner;
                    FrameworkElement? item = target is TabGroup g ? Descendants<Button>(surface).Single(h => h.IsVisible && ReferenceEquals(h.Tag, g))
                        : target is ExplorerTab t ? mode == TabDisplayMode.Side ? ((ListBox)surface).ItemContainerGenerator.ContainerFromItem(t) as FrameworkElement
                            : owner.ItemContainerGenerator.ContainerFromItem(t) as FrameworkElement : null;
                    var location = item == null ? new Point(surface.ActualWidth - 4, mode == TabDisplayMode.Side ? surface.ActualHeight - 4 : 12)
                        : item.TranslatePoint(new Point(item.ActualWidth * (mode == TabDisplayMode.Top ? after ? .75 : .25 : .5), item.ActualHeight * (mode == TabDisplayMode.Side ? after ? .75 : .25 : .5)), surface);
                    if (gap && item != null) location = item.TranslatePoint(mode == TabDisplayMode.Side ? new Point(item.ActualWidth / 2, 0) : new Point(0, item.ActualHeight / 2), surface);
                    var constructor = typeof(DragEventArgs).GetConstructors(BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic).Single(c => c.GetParameters().Length == 5);
                    var data = new DataObject(format ?? (mode == TabDisplayMode.Side ? "FastExplorer.SideTabReorder" : "FastExplorer.PaneTabMove"), tab);
                    // Use the constructor because WPF keeps it internal.
                    DragEventArgs Create(RoutedEvent routed) { var e = (DragEventArgs)constructor.Invoke(new object[] { data, DragDropKeyStates.None, DragDropEffects.Move, surface, location }); e.RoutedEvent = routed; e.Source = item ?? surface; return e; }
                    var over = Create(UIElement.PreviewDragOverEvent);
                    if (mode == TabDisplayMode.Side) Invoke(strip, "Tabs_DragOver", surface, over); else Invoke(page, "TabControl_DragOver", owner, over);
                    if (over.Handled && over.Effects == DragDropEffects.Move)
                        Assert(AdornerLayer.GetAdornerLayer(surface)?.GetAdorners(surface)?.Any(a => a.GetType().Name == "Feedback") == true, theme + mode + ": cross-pane destination feedback present");
                    if (!apply)
                    {
                        surface.RaiseEvent(Create(UIElement.PreviewDragLeaveEvent));
                        Assert(AdornerLayer.GetAdornerLayer(surface)?.GetAdorners(surface)?.Any(a => a.GetType().Name == "Feedback") != true, theme + mode + ": leave clears feedback");
                        return;
                    }
                    var drop = Create(UIElement.PreviewDropEvent);
                    if (mode == TabDisplayMode.Side) Invoke(strip, "Tabs_Drop", surface, drop); else Invoke(page, "TabControl_Drop", owner, drop);
                    Pump();
                    Assert(AdornerLayer.GetAdornerLayer(surface)?.GetAdorners(surface)?.Any(a => a.GetType().Name == "Feedback") != true, theme + mode + ": drop clears feedback");
                }
                Drop(moving, true, right);
                Assert(vm.RightPaneTabs.Contains(moving) && !vm.LeftPaneTabs.Contains(moving) && vm.ActivePane == 2 && vm.SelectedRightPaneTab == moving, theme + mode + ": left to right tab drop");
                Drop(moving, false, left, true);
                Assert(vm.LeftPaneTabs.Last() == moving && vm.ActivePane == 0 && vm.SelectedLeftPaneTab == moving, theme + mode + ": right to left after-tab drop");
                var neighbor = Tab("Insertion neighbor", service); neighbor.CurrentPath = string.Empty; neighbor.ViewModel.IsHomePage = false;
                vm.RightPaneTabs.Add(neighbor); Pump();
                Drop(moving, true, neighbor, gap: true);
                Assert(vm.RightPaneTabs.IndexOf(moving) + 1 == vm.RightPaneTabs.IndexOf(neighbor), theme + mode + ": inter-tab boundary inserts before the neighbor");
                Drop(moving, false, left, true);
                vm.RightPaneTabs.Remove(neighbor); Pump();
                Drop(moving, true, null, apply: false);
                Assert(vm.LeftPaneTabs.Contains(moving) && !vm.RightPaneTabs.Contains(moving), theme + mode + ": DragOver and cancellation do not transfer");
                Drop(moving, true, right, format: DataFormats.FileDrop);
                Assert(vm.LeftPaneTabs.Contains(moving) && !vm.RightPaneTabs.Contains(moving), theme + mode + ": file data does not transfer tabs");
                Drop(moving, true, right, format: "UnsupportedTabData");
                Assert(vm.LeftPaneTabs.Contains(moving) && !vm.RightPaneTabs.Contains(moving), theme + mode + ": unsupported data does not transfer tabs");
                var unattached = Tab("Other window", service);
                Drop(unattached, true, right);
                Assert(!vm.RightPaneTabs.Contains(unattached) && !vm.LeftPaneTabs.Contains(unattached), theme + mode + ": unowned tab drop rejected");
                Drop(moving, true, null);
                Assert(vm.RightPaneTabs.Last() == moving && moving.GroupId == null, theme + mode + ": blank strip appends ungrouped");
                var targetGroup = new TabGroup { Id = "target-" + mode, Header = "Target", IsExpanded = false };
                vm.TabGroups.Add(targetGroup); left.GroupId = targetGroup.Id; Pump();
                Drop(moving, false, targetGroup);
                Assert(moving.GroupId == targetGroup.Id && targetGroup.IsExpanded && vm.LeftPaneTabs.Contains(moving), theme + mode + ": collapsed group header accepts and expands");
                Drop(moving, true, null);
                Assert(moving.GroupId == null, theme + mode + ": explicit ungrouped drop clears membership");
                Drop(moving, false, left);
                Assert(moving.GroupId == targetGroup.Id, theme + mode + ": grouped tab target assigns destination group");
                var sameId = new TabGroup { Id = targetGroup.Id, Header = "Different name", IsExpanded = false };
                vm.RightPaneTabGroups.Add(sameId); right.GroupId = sameId.Id; Pump();
                Assert(page.MoveTabToPane(moving, true), theme + mode + ": common context movement succeeds"); Pump();
                Assert(moving.GroupId == sameId.Id && sameId.IsExpanded, theme + mode + ": implicit membership uses matching ID");
                moving.IsLocked = true;
                Assert(page.MoveTabToPane(moving, false), theme + mode + ": locked tab can transfer"); Pump();
                Assert(moving.IsLocked && vm.LeftPaneTabs.IndexOf(moving) < vm.LeftPaneTabs.IndexOf(left), theme + mode + ": locked member sorts first");
                moving.IsLocked = false;
                vm.RightPaneTabGroups.Remove(sameId); right.GroupId = null;
                vm.RightPaneTabGroups.Add(new TabGroup { Id = "same-name-" + mode, Header = targetGroup.Header });
                Assert(page.MoveTabToPane(moving, true) && moving.GroupId == null, theme + mode + ": same name with different ID does not inherit"); Pump();
                vm.SelectedRightPaneTab = right; vm.ActivePane = 0;
                var row = mode == TabDisplayMode.Top ? (FrameworkElement)Descendants<TabViewItem>(page).Single(i => i.IsVisible && ReferenceEquals(i.DataContext, moving))
                    : Descendants<ListBoxItem>(page).Single(i => i.IsVisible && ReferenceEquals(i.DataContext, moving));
                var menu = row.ContextMenu!; menu.PlacementTarget = row;
                Invoke(page, "TabContextMenu_Opened", menu, new RoutedEventArgs());
                var command = menu.Items.OfType<MenuItem>().Single(i => i.Name == "MoveTabToOppositePaneMenuItem");
                Assert(command.IsEnabled && vm.SelectedRightPaneTab == right && vm.ActivePane == 0 && ReferenceEquals(command.Tag, moving), theme + mode + ": inactive context captures target without activation");
                vm.SelectedRightPaneTab = moving; Pump();
                vm.SelectedRightPaneTab = right; Pump();
                command.RaiseEvent(new RoutedEventArgs(MenuItem.ClickEvent)); Pump();
                Assert(vm.LeftPaneTabs.Contains(moving) && vm.SelectedLeftPaneTab == moving && vm.ActivePane == 0, theme + mode + ": context moves captured tab");
                Assert(ReferenceEquals(moving.ViewModel, originalViewModel) && moving.Id == originalId && moving.IsItemsLoaded, theme + mode + ": instance, view model and loading state preserved");
                Assert(moving.CurrentPath == working && originalViewModel.CurrentPath == working && back.SequenceEqual(new[] { root }) && forward.SequenceEqual(new[] { working }), theme + mode + ": path and both navigation histories preserved");
                Assert(originalViewModel.ViewMode == ViewMode.SmallIcons && originalViewModel.DisplayDensity == DisplayDensity.Compact && originalViewModel.TemporaryZoom == zoom && (string)GetField(originalViewModel, "_sortColumn")! == "LastModified" && !(bool)GetField(originalViewModel, "_sortAscending")!, theme + mode + ": view, density, zoom and sorting preserved");
                Assert(ReferenceEquals(GetField(originalViewModel, "_fileSystemWatcher"), watcher) && ((FileSystemWatcher)watcher!).EnableRaisingEvents, theme + mode + ": watcher survives transfer");
                Assert(moving.FolderTagLabel == tagLabel && moving.TagToolTip == tooltip, theme + mode + ": tag label and full tooltip preserved");
                var snapshot = new WindowSettings(); vm.SaveTabSession(snapshot);
                Assert(snapshot.LeftPaneTabPaths.Count == vm.LeftPaneTabs.Count && snapshot.LeftPaneTabGroupIds.SequenceEqual(vm.LeftPaneTabs.Select(t => t.GroupId)), theme + mode + ": current model order saves through existing session");
                vm.TabGroups.Remove(targetGroup); left.GroupId = null; moving.GroupId = null; Pump();
            }
            var foreign = Tab("Foreign", service);
            var before = vm.LeftPaneTabs.ToArray();
            Assert(!vm.MoveTabToPane(foreign, true) && vm.LeftPaneTabs.SequenceEqual(before), theme + ": foreign tab rejected without mutation");
            Assert(!vm.MoveTabToPane(moving, false) && vm.LeftPaneTabs.SequenceEqual(before), theme + ": same-pane transfer rejected without duplication");
            Assert(!vm.MoveTabToPane(moving, true, "missing", true), theme + ": invalid explicit group rejected");
            Assert(!vm.MoveTabToPane(moving, true, anchor: foreign), theme + ": foreign anchor rejected");
            var rightBefore = vm.RightPaneTabs.ToArray();
            var selectedBefore = vm.SelectedLeftPaneTab;
            long cloudGenerationBefore = originalViewModel.CloudStatus.Generation;
            bool failOnce = true;
            NotifyCollectionChangedEventHandler failure = (_, e) => { if (failOnce && e.Action == NotifyCollectionChangedAction.Add) { failOnce = false; throw new InvalidOperationException("Injected insertion failure"); } };
            vm.RightPaneTabs.CollectionChanged += failure;
            try { Assert(!vm.MoveTabToPane(moving, true), theme + ": insertion failure reported"); }
            finally { vm.RightPaneTabs.CollectionChanged -= failure; }
            Pump();
            Assert(vm.LeftPaneTabs.SequenceEqual(before) && vm.RightPaneTabs.SequenceEqual(rightBefore) && vm.SelectedLeftPaneTab == selectedBefore && !((bool)GetField(originalViewModel, "_isClosed")!), theme + ": failed transfer rolls back order and selection without closing model");
            Assert(originalViewModel.CloudStatus.Generation == cloudGenerationBefore,
                theme + ": 失敗した移動の復元でもクラウド取得を停止・再開しない");
            vm.LeftPaneTabs.Remove(left);
            Assert(page.MoveTabToPane(moving, true), theme + ": last source tab can move"); Pump();
            Assert(vm.LeftPaneTabs.Count == 1 && vm.LeftPaneTabs[0] != moving && vm.LeftPaneTabs[0].ViewModel.IsHomePage && vm.SelectedRightPaneTab == moving && vm.ActivePane == 2, theme + ": empty source receives Home and destination stays active");
            Assert(page.MoveTabToPane(moving, false), theme + ": last tab can return"); Pump();
            foreach (var locale in Directory.GetDirectories(Path.Combine(Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "../../../../..")), "FastExplorer", "Strings")))
            {
                var resource = XDocument.Load(Path.Combine(locale, "Resources.resw"));
                Assert(resource.Descendants("data").Count(e => (string?)e.Attribute("name") == "MoveTabToOppositePane" && !string.IsNullOrWhiteSpace((string?)e.Element("value"))) == 1, theme + ": pane command translated in " + Path.GetFileName(locale));
            }
            vm.IsSplitPaneEnabled = false;
            Assert(!vm.CanMoveTabToPane(moving, true), theme + ": Single transfer unavailable");
            var disabledMenu = new ContextMenu(); disabledMenu.Tag = moving;
            var disabledItem = new MenuItem { Name = "MoveTabToOppositePaneMenuItem" }; disabledMenu.Items.Add(disabledItem);
            Invoke(page, "TabContextMenu_Opened", disabledMenu, new RoutedEventArgs());
            Assert(!disabledItem.IsEnabled, theme + ": Single context disabled");
        }
        finally
        {
            window.Close(); Pump();
            foreach (var tab in vm.Tabs.Concat(vm.LeftPaneTabs).Concat(vm.RightPaneTabs).Distinct())
                if (!Models.Contains(tab.ViewModel)) Models.Add(tab.ViewModel);
        }
    }
}

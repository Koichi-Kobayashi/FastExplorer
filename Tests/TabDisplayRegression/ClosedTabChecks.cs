using System.IO;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using FastExplorer.Controls;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;
using TabView = Wpf.Ui.Controls.TabView;

internal static partial class Program
{
    private static void CheckClosedTabs(string root)
    {
        var undo = (UndoRedoService)FastExplorer.App.Services.GetService(typeof(UndoRedoService))!;
        Await(undo.CurrentOperation);
        var undoStack = (Stack<IUndoableOperation>)GetField(undo, "_undoStack")!;
        var redoStack = (Stack<IUndoableOperation>)GetField(undo, "_redoStack")!;
        var undoBefore = undoStack.ToArray();
        var redoBefore = redoStack.ToArray();
        var service = FakeService(Path.Combine(root, "closed-tabs.json"));
        ExplorerTab Make(string name)
        {
            var tab = Tab(name, service);
            tab.CurrentPath = Path.Combine(root, "closed-" + name);
            Directory.CreateDirectory(tab.CurrentPath);
            tab.ViewModel.CurrentPath = tab.CurrentPath;
            return tab;
        }
        void Restore(ExplorerPageViewModel vm, ClosedTabEntry? entry = null)
        {
            Await(entry == null ? vm.ReopenClosedTabCommand.ExecuteAsync(null) : vm.RestoreClosedTabCommand.ExecuteAsync(entry));
            foreach (var tab in vm.Tabs.Concat(vm.LeftPaneTabs).Concat(vm.RightPaneTabs))
                if (!Models.Contains(tab.ViewModel)) Models.Add(tab.ViewModel);
        }
        var vm = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
        Assert(!vm.ReopenClosedTabCommand.CanExecute(null), "Empty reopen command disabled");
        Restore(vm);
        var a = Make("a"); var b = Make("b"); var c = Make("c");
        foreach (var tab in new[] { a, b, c }) vm.Tabs.Add(tab);
        vm.SelectedTab = b;
        b.ViewModel.ViewMode = ViewMode.SmallIcons;
        vm.CloseSelectedTabCommand.Execute(null);
        Assert(vm.ClosedTabs.Count == 1 && vm.ClosedTabs[0].OriginalIndex == 1, "Shortcut close records position");
        vm.ChangeTabDisplayModeCommand.Execute(TabDisplayMode.Side);
        Restore(vm);
        var restored = vm.SelectedTab!;
        Assert(vm.Tabs[1] == restored && restored.CurrentPath == b.CurrentPath && restored.ViewModel != b.ViewModel,
            "Top close/Side restore creates fresh resources at original position");
        Assert(restored.ViewModel.ViewMode == ViewMode.SmallIcons && restored.IsItemsLoaded && vm.ClosedTabs.Count == 0,
            "Restore retains view mode and consumes history after successful load");
        vm.CloseTabCommand.Execute(restored);
        vm.ChangeTabDisplayModeCommand.Execute(TabDisplayMode.Top);
        Restore(vm);
        Assert(vm.SelectedTab?.CurrentPath == b.CurrentPath && vm.ClosedTabs.Count == 0, "Side close/Top restore");
        vm.CloseTabCommand.Execute(c); vm.CloseTabCommand.Execute(vm.SelectedTab);
        Assert(vm.ClosedTabs.Select(e => e.Path).SequenceEqual(new[] { b.CurrentPath, c.CurrentPath }), "History uses inverse close order");
        Restore(vm); Restore(vm);
        Assert(vm.SelectedTab?.CurrentPath == c.CurrentPath, "Repeated restoration traverses close order backwards");

        var group = new Wpf.Ui.Controls.TabGroup { Header = "Group", IsExpanded = false };
        vm.TabGroups.Add(group);
        var member = Make("member"); member.GroupId = group.Id; vm.Tabs.Insert(1, member);
        vm.CloseTabCommand.Execute(member); Restore(vm);
        Assert(vm.SelectedTab?.GroupId == group.Id && group.IsExpanded, "Restore selects and expands surviving group");
        vm.CloseTabCommand.Execute(vm.SelectedTab); vm.TabGroups.Remove(group); Restore(vm);
        Assert(vm.SelectedTab?.GroupId == null && vm.TabGroups.Count == 0, "Deleted group stays deleted; restored tab ungrouped");
        var locked = Make("locked"); locked.IsLocked = true; vm.Tabs.Insert(0, locked);
        vm.CloseTabCommand.Execute(locked);
        vm.CloseTabsToLeftCommand.Execute(vm.Tabs.Last());
        Assert(vm.Tabs.Contains(locked) && !vm.ClosedTabs.Any(e => e.Path == locked.CurrentPath), "Individual/bulk close do not register protected tabs");
        vm.ClearClosedTabHistoryCommand.Execute(null);

        foreach (var batch in new[] { "Left", "Right", "Other" })
        {
            vm = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
            var tabs = Enumerable.Range(0, 5).Select(i => Make(batch + i)).ToArray();
            foreach (var tab in tabs) vm.Tabs.Add(tab);
            vm.SelectedTab = tabs[2];
            if (batch == "Left") vm.CloseTabsToLeftCommand.Execute(tabs[2]);
            else if (batch == "Right") vm.CloseTabsToRightCommand.Execute(tabs[2]);
            else vm.CloseOtherTabsCommand.Execute(tabs[2]);
            Assert(vm.ClosedTabs.Count == (batch == "Other" ? 4 : 2), batch + " bulk close records each tab");
            while (vm.ClosedTabs.Count > 0) Restore(vm);
            Assert(vm.Tabs.Select(t => t.CurrentPath).SequenceEqual(tabs.Select(t => t.CurrentPath)), batch + " batch restore retains original ordering");
        }

        vm = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
        vm.Tabs.Add(Make("anchor"));
        for (int i = 0; i < 22; i++) { var tab = Make("limit" + i); vm.Tabs.Add(tab); vm.CloseTabCommand.Execute(tab); }
        Assert(vm.ClosedTabs.Count == 20 && vm.ClosedTabs[^1].Title == "limit2", "History limit evicts oldest entries");
        var picked = vm.ClosedTabs[5]; Restore(vm, picked);
        Assert(vm.SelectedTab?.CurrentPath == picked.Path && vm.ClosedTabs.Count == 19 && !vm.ClosedTabs.Contains(picked), "Direct history selection consumes only selected entry");
        var missing = Make("missing"); vm.Tabs.Add(missing); vm.CloseTabCommand.Execute(missing);
        Directory.Delete(missing.CurrentPath);
        int notifications = 0;
        typeof(ExplorerPageViewModel).GetProperty("ClosedTabErrorNotifier", BindingFlags.Instance | BindingFlags.NonPublic)!
            .SetValue(vm, (Func<string, Task>)(_ => { notifications++; return Task.CompletedTask; }));
        int count = vm.Tabs.Count; var failure = vm.ClosedTabs[0];
        Restore(vm); Restore(vm);
        Assert(notifications == 2 && vm.ClosedTabs[0] == failure && vm.Tabs.Count == count && vm.ReopenClosedTabCommand.CanExecute(null),
            "Missing directory reports error, retains history and leaves open tabs unchanged");
        vm.ClearClosedTabHistoryCommand.Execute(null);
        Assert(vm.ClosedTabs.Count == 0 && !vm.ReopenClosedTabCommand.CanExecute(null), "Clear history disables restore");
        var fresh = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
        Assert(fresh.ClosedTabs.Count == 0, "New runtime manager has no persisted closed history");

        vm.Tabs.Add(Make("switch-left")); vm.CloseTabCommand.Execute(vm.Tabs.Last());
        vm.ToggleSplitPaneCommand.Execute(null); Restore(vm);
        Assert(vm.SelectedLeftPaneTab?.CurrentPath == Path.Combine(root, "closed-switch-left") && vm.ActivePane == 0, "Single restore targets Split logical left pane");
        var right = Make("switch-right"); vm.RightPaneTabs.Add(right); vm.CloseTabCommand.Execute(right);
        Restore(vm);
        Assert(vm.SelectedRightPaneTab?.CurrentPath == right.CurrentPath && vm.ActivePane == 2, "Right restore uses original right pane");
        vm.CloseTabCommand.Execute(vm.SelectedRightPaneTab);
        vm.ToggleSplitPaneCommand.Execute(null);
        int historyCount = vm.ClosedTabs.Count;
        Restore(vm);
        Assert(!vm.IsSplitPaneEnabled && vm.SelectedTab?.CurrentPath == right.CurrentPath && vm.ClosedTabs.Count == historyCount - 1,
            "Absent right pane falls back to Single without enabling Split");
        var before = vm.ClosedTabs.Count;
        vm.ToggleSplitPaneCommand.Execute(null); vm.ToggleSplitPaneCommand.Execute(null);
        vm.ChangeTabDisplayModeCommand.Execute(TabDisplayMode.Side);
        Assert(vm.ClosedTabs.Count == before, "Pane and display switches never register closed history");
        Assert(undoBefore.SequenceEqual(undoStack, ReferenceEqualityComparer.Instance) &&
            redoBefore.SequenceEqual(redoStack, ReferenceEqualityComparer.Instance), "Closed tab operations leave file Undo/Redo untouched");
    }

    private static void CheckClosedTabMenus(Application app, string root, string theme)
    {
        var service = FakeService(Path.Combine(root, "closed-menu-" + theme + ".json"));
        var vm = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
        var page = new ExplorerPage(vm);
        SetField(page, "_cachedWindowSettingsService", service);
        var window = new Window { Content = page, Width = 1200, Height = 600, Left = -10000, Top = -10000, ShowActivated = false, ShowInTaskbar = false };
        try
        {
            foreach (var title in new[] { "base", "restore" })
            {
                var tab = Tab(title, service); tab.CurrentPath = ""; tab.ViewModel.CurrentPath = ""; vm.Tabs.Add(tab);
            }
            vm.SelectedTab = vm.Tabs[0]; window.Show(); Pump();
            var tabMenu = (ContextMenu)page.Resources["TabContextMenu"];
            Invoke(page, "TabContextMenu_Opened", tabMenu, new RoutedEventArgs());
            var reopen = tabMenu.Items.OfType<MenuItem>().Single(i => i.Name == "ReopenClosedTabMenuItem");
            Assert(!reopen.IsEnabled, theme + ": empty tab context restore disabled");
            var emptyMenu = (ContextMenu)page.Resources["TabDisplayContextMenu"];
            Invoke(page, "TabDisplayContextMenu_Opened", emptyMenu, new RoutedEventArgs());
            Assert(!emptyMenu.Items.OfType<MenuItem>().Single(i => i.Name == "ReopenClosedTabMenuItem").IsEnabled,
                theme + ": empty background restore menu disabled");
            var backgroundItems = new List<MenuItem>();
            vm.CloseTabCommand.Execute(vm.Tabs[1]); Pump();
            Assert(reopen.IsEnabled, theme + ": history change immediately enables context menu command");
            foreach (bool split in new[] { false, true })
            {
                if (vm.IsSplitPaneEnabled != split) vm.ToggleSplitPaneCommand.Execute(null);
                foreach (var mode in new[] { TabDisplayMode.Top, TabDisplayMode.Side })
                {
                    vm.ChangeTabDisplayModeCommand.Execute(mode); Pump();
                    var owners = Descendants<TabView>(page).Where(v => v.IsVisible).ToArray();
                    foreach (var owner in owners)
                    {
                        var add = mode == TabDisplayMode.Top ? (Button)owner.Template.FindName("PART_AddButton", owner)
                            : (Button)Descendants<SideTabStrip>(owner).Single(s => s.IsVisible).FindName("AddTabButton");
                        Assert(add.ContextMenu != null, theme + mode + split + ": plus history menu attached");
                        var menu = add.ContextMenu!; menu.PlacementTarget = add; menu.IsOpen = true; Pump();
                        Assert(menu.Items.OfType<MenuItem>().Count() == 3, "Plus menu exposes reopen, recent list and clear");
                        Assert(menu.Items.OfType<MenuItem>().ElementAt(1).Items.Count == vm.ClosedTabs.Count, "Recent history populated on opening");
                        menu.IsOpen = false;
                        var surface = mode == TabDisplayMode.Top
                            ? (FrameworkElement)VisualTreeHelper.GetParent(add)
                            : Descendants<SideTabStrip>(owner).Single(s => s.IsVisible);
                        var backgroundMenu = surface.ContextMenu!;
                        Assert(backgroundMenu != null, theme + mode + split + ": blank tab surface has context menu");
                        backgroundMenu!.PlacementTarget = surface; backgroundMenu.IsOpen = true; Pump();
                        var backgroundReopen = backgroundMenu.Items.OfType<MenuItem>().Single(i => i.Name == "ReopenClosedTabMenuItem");
                        Assert(backgroundReopen.IsEnabled && backgroundReopen.Command == vm.ReopenClosedTabCommand,
                            theme + mode + split + ": blank surface restores shared closed history");
                        backgroundItems.Add(backgroundReopen);
                        backgroundMenu.IsOpen = false;
                        backgroundMenu.IsOpen = true; Pump();
                        Assert(backgroundMenu.Items.OfType<MenuItem>().Count() == 2, "Repeated blank menu opening preserves display menu without duplicates");
                        backgroundMenu.IsOpen = false;
                    }
                }
            }
            vm.ToggleSplitPaneCommand.Execute(null); Pump();
            var chord = typeof(ExplorerPage).GetMethod("TryReopenClosedTabShortcut", BindingFlags.Instance | BindingFlags.NonPublic)!;
            Assert(!(bool)chord.Invoke(page, new object[] { Key.T, ModifierKeys.Control })!, "Ctrl+T does not invoke restore");
            Assert(!(bool)chord.Invoke(page, new object[] { Key.T, ModifierKeys.Control | ModifierKeys.Shift | ModifierKeys.Alt })!, "Exact modifier chord required");
            Assert((bool)chord.Invoke(page, new object[] { Key.T, ModifierKeys.Control | ModifierKeys.Shift })!, "Ctrl+Shift+T handled");
            Await(vm.ReopenClosedTabCommand.ExecutionTask!); Pump();
            Models.Add(vm.SelectedTab!.ViewModel);
            Assert(vm.SelectedTab.ViewModel.IsHomePage && vm.ClosedTabs.Count == 0, "Shortcut restores shared home history");
            Assert(backgroundItems.All(i => !i.IsEnabled), "Consuming last history disables all background restore menus");
            Assert((bool)chord.Invoke(page, new object[] { Key.T, ModifierKeys.Control | ModifierKeys.Shift })!, "Empty history still consumes chord without tag editing");
        }
        finally { window.Close(); Pump(); }
    }
}

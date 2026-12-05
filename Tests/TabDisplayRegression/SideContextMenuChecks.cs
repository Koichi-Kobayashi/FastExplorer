using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Runtime.ExceptionServices;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Automation.Peers;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Data;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Threading;
using FastExplorer.Controls;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;
using TabView = Wpf.Ui.Controls.TabView;

internal static partial class Program
{
    private static void CheckSideContextMenuDuringContainerPreparation()
    {
        using var trace = new StringWriter();
        using var listener = new TextWriterTraceListener(trace);
        var bindingSource = PresentationTraceSources.DataBindingSource;
        var previousLevel = bindingSource.Switch.Level;
        bindingSource.Switch.Level = SourceLevels.Error;
        bindingSource.Listeners.Add(listener);
        try
        {
            var strip = new SideTabStrip { ItemContextMenu = new ContextMenu() };
            var list = (ListBox)strip.FindName("TabList");
            // 仮想化された行は親ツリーに追加される前にスタイルを適用される。
            var row = new ListBoxItem { Style = list.ItemContainerStyle };
            Pump();
            Assert(ReferenceEquals(row.ContextMenu, strip.ItemContextMenu),
                "The prepared row resolves its menu before attachment.");
            strip.ItemContextMenu = new ContextMenu();
            Pump();
            Assert(ReferenceEquals(row.ContextMenu, strip.ItemContextMenu),
                "The prepared row follows a replacement menu on the same strip.");
            listener.Flush();
            Assert(!trace.ToString().Contains("ItemContextMenu;", StringComparison.Ordinal),
                "Preparing a detached side tab produces no missing-menu-source binding error: " + trace);
        }
        finally
        {
            bindingSource.Listeners.Remove(listener);
            bindingSource.Switch.Level = previousLevel;
        }
    }

    private static void CheckSideContextMenus(Application app, WindowSettingsService service, bool interactive, bool ascending = false)
    {
        if (!interactive) CheckSideContextMenuDuringContainerPreparation();

        var vm = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
        foreach (string name in ascending
            ? new[] { "ダウンロード", "日本語 folder", "FastExplorer", "AppPackages", "KanjiVariants", "KanjiVariants.Benchmarks" }
            : new[] { "KanjiVariants", "FastExplorer", "Outside" })
        {
            var tab = Tab(name, service); tab.CurrentPath = ""; tab.ViewModel.CurrentPath = "";
            tab.ViewModel.IsHomePage = false; vm.Tabs.Add(tab);
        }
        vm.SelectedTab = ascending ? vm.Tabs.Last() : vm.Tabs[0];
        vm.ToggleSplitPaneCommand.Execute(null);
        vm.RightPaneTabs.Add(Tab("Right second", service));
        vm.ChangeTabDisplayModeCommand.Execute(TabDisplayMode.Side);
        var page = new ExplorerPage(vm);
        SetField(page, "_cachedWindowSettingsService", service);
        var host = new DockPanel();
        var tools = new StackPanel { Orientation = Orientation.Horizontal };
        DockPanel.SetDock(tools, Dock.Top);
        if (interactive) host.Children.Add(tools);
        host.Children.Add(page);
        void Tool(string title, Action action)
        {
            var button = new Button { Content = title, Margin = new Thickness(4) };
            button.Click += (_, _) => action(); tools.Children.Add(button);
        }
        Tool("Top / Side", () => vm.ChangeTabDisplayModeCommand.Execute(vm.TabDisplayMode == TabDisplayMode.Side ? TabDisplayMode.Top : TabDisplayMode.Side));
        Tool("Single / Split", () => vm.ToggleSplitPaneCommand.Execute(null));
        var window = new Window { Title = "Side context regression", Content = host, Width = 1100, Height = 650,
            Left = 100, Top = 100, ShowActivated = interactive };
#if DEBUG
        Directory.CreateDirectory("logs");
        using var trace = TextWriter.Synchronized(new StreamWriter(Path.GetFullPath("logs/side-context-" + DateTime.Now.ToString("yyyyMMdd-HHmmss-fff") + ".log")) { AutoFlush = true });
        var traceGate = new object();
        int traceActive = 1;
#endif
        int win32Exceptions = 0;
        int automationExceptions = 0;
        void Snapshot(string stage)
        {
#if DEBUG
            if (Volatile.Read(ref traceActive) == 0) return;
            foreach (var strip in Descendants<SideTabStrip>(page).Where(s => s.IsVisible))
            {
                var tabs = strip.Owner.Items.OfType<ExplorerTab>().ToArray();
                trace.WriteLine(stage + " active=" + vm.ActivePane + " pane=" + strip.Owner.Name + " selected=" + (strip.Owner.SelectedItem as ExplorerTab)?.Title +
                    " tabs=" + string.Join(";", tabs.Select(t => $"{t.Title}:{t.Id}:group={t.GroupId}")));
                var menu = strip.ItemContextMenu;
                trace.WriteLine($"menu open={menu.IsOpen} placement={menu.Placement} target={menu.PlacementTarget} data={(menu.DataContext as ExplorerTab)?.Title} source={PresentationSource.FromVisual(menu)}");
                if (((ListBox)strip.FindName("TabList")).Items.Groups is { } sections)
                    foreach (CollectionViewGroup section in sections)
                        trace.WriteLine("view-group=" + (section.Name.GetType().GetProperty("Group")!.GetValue(section.Name) as Wpf.Ui.Controls.TabGroup)?.Id +
                            " members=" + string.Join(";", section.Items.OfType<ExplorerTab>().Select(t => t.Id)));
            }
#endif
        }
        EventHandler<FirstChanceExceptionEventArgs> first = (_, e) =>
        {
            if (e.Exception is Win32Exception or ElementNotAvailableException ||
                e.Exception is InvalidOperationException && e.Exception.StackTrace?.Contains("MS.Internal.Automation", StringComparison.Ordinal) == true)
            {
                if (e.Exception is Win32Exception) Interlocked.Increment(ref win32Exceptions);
                else Interlocked.Increment(ref automationExceptions);
#if DEBUG
                // UIA may rethrow on a client/RPC thread. Never inspect the visual
                // tree or invoke the dispatcher from a first-chance callback.
                lock (traceGate)
                    if (traceActive != 0)
                        trace.WriteLine("FIRST CHANCE thread=" + Environment.CurrentManagedThreadId + " " + e.Exception + "\n" + new StackTrace(true));
#endif
            }
        };
#if DEBUG
        DispatcherUnhandledExceptionEventHandler unhandled = (_, e) => trace.WriteLine("DISPATCHER UNHANDLED " + e.Exception);
#endif
        AppDomain.CurrentDomain.FirstChanceException += first;
#if DEBUG
        app.DispatcherUnhandledException += unhandled;
#endif
        try
        {
            window.Show(); Pump();
            var owner = Descendants<TabView>(page).Single(v => v.Name == "LeftPaneTabControl");
            int groupStart = ascending ? 2 : 0;
            owner.TryCreateTabGroup(vm.LeftPaneTabs[groupStart], out var group);
            owner.TryAssignTabToGroup(vm.LeftPaneTabs[groupStart + 1], group!.Id);
            if (ascending)
            {
                owner.TryCreateTabGroup(vm.LeftPaneTabs[4], out var secondGroup);
                owner.TryAssignTabToGroup(vm.LeftPaneTabs[5], secondGroup!.Id);
                vm.ActivePane = 0;
            }
            Pump();
            Tool("Collapse / Expand", () => owner.TrySetGroupExpanded(group, !group.IsExpanded));
            foreach (var strip in Descendants<SideTabStrip>(page))
            {
                strip.AddHandler(UIElement.PreviewMouseRightButtonDownEvent, new MouseButtonEventHandler((_, _) => Snapshot("right-down")), true);
                strip.ItemContextMenu.Opened += (_, _) => Snapshot("opened");
                strip.ItemContextMenu.Closed += (_, _) => Snapshot("closed");
            }
            Snapshot("initial");
            if (interactive)
            {
                var frame = new DispatcherFrame();
                window.Closed += (_, _) => frame.Continue = false;
                Dispatcher.PushFrame(frame);
            }
            else
            {
                // Invoke WPF's actual service entry point (the MouseUp path), without
                // relying on the desktop pointer position or injecting native input.
                var serviceType = typeof(FrameworkElement).Assembly.GetType("System.Windows.Controls.PopupControlService")!;
                var popupService = serviceType.GetProperty("Current", BindingFlags.Static | BindingFlags.NonPublic)!.GetValue(null)!;
                var open = serviceType.GetMethods(BindingFlags.Instance | BindingFlags.NonPublic)
                    .Single(m => m.Name == "RaiseContextMenuOpeningEvent" && m.GetParameters().Length == 4);
                ContextMenu Open(FrameworkElement row, bool side)
                {
                    var tab = (ExplorerTab)row.DataContext;
                    var selected = vm.SelectedLeftPaneTab; var rightSelected = vm.SelectedRightPaneTab;
                    int active = vm.ActivePane;
                    var before = vm.LeftPaneTabs.Concat(vm.RightPaneTabs).Select(t => (t, t.GroupId)).ToArray();
                    // PreviewMouseRightButtonDown is a direct event re-raised by
                    // UIElement from the tunneling PreviewMouseDown event.
                    var down = new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Right) { RoutedEvent = Mouse.PreviewMouseDownEvent, Source = row };
                    row.RaiseEvent(down);
                    if (side) Assert(down.Handled && !row.ContextMenu.IsOpen, $"Side Down only suppresses selection; handled={down.Handled}, popup={row.ContextMenu.IsOpen}");
                    Assert((bool)open.Invoke(popupService, new object[] { row, 4d, 4d, false })!, "WPF service handles the opening");
                    Pump();
                    var menu = row.ContextMenu;
                    Assert(menu.IsOpen && ReferenceEquals(menu.PlacementTarget, row), "Service anchors to the live clicked row");
                    Assert(menu.Items.OfType<MenuItem>().Where(i => i.Name.EndsWith("TabMenuItem") || i.Name == "ToggleTabLockMenuItem").All(i => ReferenceEquals(i.Tag, tab)), "All tab actions target the clicked tab");
                    if (side)
                    {
                        Assert(menu.Placement == PlacementMode.Right, "Side uses row geometry, independent of mouse input HWND");
                        var position = menu.PointToScreen(new Point()); var anchor = row.PointToScreen(new Point());
                        Assert(position.X > anchor.X && Math.Abs(position.Y - anchor.Y) < 450, $"Actual Popup is near row: menu={position}, row={anchor}");
                    }
                    Assert(vm.SelectedLeftPaneTab == selected && vm.SelectedRightPaneTab == rightSelected && vm.ActivePane == active, "Menu preserves both selections and active pane");
                    Assert(vm.LeftPaneTabs.Concat(vm.RightPaneTabs).Select(t => (t, t.GroupId)).SequenceEqual(before), "Menu preserves model membership and order");
                    if (side)
                    {
                        var strip = stripsFor(row);
                        if (((ListBox)strip.FindName("TabList")).Items.Groups is { } sections)
                            foreach (CollectionViewGroup section in sections)
                            {
                                var definition = section.Name.GetType().GetProperty("Group")!.GetValue(section.Name) as Wpf.Ui.Controls.TabGroup;
                                Assert(section.Items.OfType<ExplorerTab>().All(t => t.GroupId == definition?.Id), "UI view membership agrees with model GroupId");
                            }
                    }
                    Snapshot("verified"); return menu;
                }
                SideTabStrip stripsFor(DependencyObject row)
                {
                    for (var current = row; current != null; current = System.Windows.Media.VisualTreeHelper.GetParent(current))
                        if (current is SideTabStrip strip) return strip;
                    throw new Exception("Row is detached from its strip");
                }
                ListBoxItem Row(SideTabStrip strip, ExplorerTab tab) => Descendants<ListBoxItem>(strip).Single(r => ReferenceEquals(r.DataContext, tab));
                var strips = Descendants<SideTabStrip>(page).Where(s => s.IsVisible).ToArray();
                if (ascending)
                {
                    var strip = strips.Single(s => !s.IsRightPane);
                    var original = vm.LeftPaneTabs.ToArray();
                    var membership = original.Select(t => t.GroupId).ToArray();
                    // Create the live automation tree too, rather than testing only visuals.
                    var peer = UIElementAutomationPeer.CreatePeerForElement((ListBox)strip.FindName("TabList"))!;
                    Assert(peer.GetChildren().Count > 0, "Ascending fixture exposes its automation tree");
                    foreach (var tab in original.Reverse())
                    {
                        var menu = Open(Row(strip, tab), true);
                        Assert(UIElementAutomationPeer.CreatePeerForElement(menu)!.GetChildren().Count > 0, "Each menu exposes live automation children");
                        if (tab == original[0])
                            Invoke(menu.Items.OfType<MenuItem>().Single(i => i.Name == "ToggleTabLockMenuItem"), "OnClick");
                        else menu.IsOpen = false;
                        Pump();
                    }
                    Assert(original[0].IsLocked && original.Skip(1).All(t => !t.IsLocked), "Ascending right clicks lock only Downloads");
                    Assert(vm.SelectedLeftPaneTab == original.Last(), "Bottom tab remains selected after Downloads is locked");
                    Assert(vm.LeftPaneTabs.SequenceEqual(original) && original.Select(t => t.GroupId).SequenceEqual(membership), "Ascending sequence preserves model order and membership");
                    Assert(peer.GetChildren().Count > 0, "Current automation tree remains accessible after lock");
                    Snapshot($"ascending-complete Win32={win32Exceptions} UIA={automationExceptions}");
                    // An external UIA client may query an expired provider. Record
                    // those first-chance notifications; do not label them unhandled
                    // app failures or suppress them. UI state is asserted above.
                    Assert(win32Exceptions == 0, "Ascending sequence has no first-chance Win32 exceptions");
                    return;
                }
                foreach (var strip in strips)
                {
                    var values = strip.Owner.Items.OfType<ExplorerTab>().ToArray();
                    foreach (var tab in values)
                    {
                        var menu = Open(Row(strip, tab), true); menu.IsOpen = false; Pump();
                    }
                    // Close and reopen without pumping the asynchronous close first.
                    for (int i = 0; i < 20; i++)
                    {
                        var menu = Open(Row(strip, values[i % values.Length]), true);
                        menu.IsOpen = false;
                    }
                    Pump();
                }
                var left = strips.Single(s => !s.IsRightPane);
                var target = vm.LeftPaneTabs[1];
                foreach (bool locked in new[] { true, false })
                {
                    var menu = Open(Row(left, target), true);
                    menu.Items.OfType<MenuItem>().Single(i => i.Name == "ToggleTabLockMenuItem").RaiseEvent(new RoutedEventArgs(MenuItem.ClickEvent));
                    menu.IsOpen = false; Pump();
                    Assert(target.IsLocked == locked && target.GroupId == group.Id, "Lock action changes the requested tab and preserves membership");
                }
                owner.TrySetGroupExpanded(group, false); Pump();
                Assert(!Row(left, target).IsVisible && target.GroupId == group.Id, "Collapsed member stays in model but is hidden in UI");
                var outside = vm.LeftPaneTabs.Single(t => t.GroupId == null);
                Open(Row(left, outside), true).IsOpen = false; Pump();
                owner.TrySetGroupExpanded(group, true); Pump();
                Assert(Row(left, target).IsVisible, "Expansion restores the member row");
                var closeMenu = Open(Row(left, target), true);
                closeMenu.Items.OfType<MenuItem>().Single(i => i.Name == "CloseTabsToRightMenuItem").RaiseEvent(new RoutedEventArgs(MenuItem.ClickEvent));
                closeMenu.IsOpen = false; Pump();
                Assert(!vm.LeftPaneTabs.Contains(outside) && vm.LeftPaneTabs.Contains(target), "Close-right action uses clicked tab instead of selection");
                vm.ChangeTabDisplayModeCommand.Execute(TabDisplayMode.Top); Pump();
                Open((FrameworkElement)owner.ItemContainerGenerator.ContainerFromItem(target), false).IsOpen = false; Pump();
                vm.ChangeTabDisplayModeCommand.Execute(TabDisplayMode.Side); Pump();
                Assert(target.GroupId == group.Id, "Top/Side transition retains membership");
                vm.SaveTabSession(service.GetSettings());
                Assert(service.GetSettings().LeftPaneTabGroupIds.SequenceEqual(vm.LeftPaneTabs.Select(t => t.GroupId)), "Session captures the current group membership and order");
                Assert(win32Exceptions == 0, "No first-chance Win32Exception in context-menu checks");
                Pump();
            }
        }
        finally
        {
            window.Close(); Pump();
            AppDomain.CurrentDomain.FirstChanceException -= first;
#if DEBUG
            app.DispatcherUnhandledException -= unhandled;
            // Drain a concurrent client callback before disposing its writer.
            lock (traceGate) traceActive = 0;
#endif
        }
    }
}

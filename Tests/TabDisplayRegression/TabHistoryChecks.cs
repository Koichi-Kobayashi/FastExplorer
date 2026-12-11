using System.IO;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Automation.Peers;
using System.Windows.Automation.Provider;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Threading;
using FastExplorer.Controls;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.ViewModels.Windows;
using FastExplorer.Views.Pages;
using FastExplorer.Views.Windows;
using Wpf.Ui.Abstractions;

internal static partial class Program
{
    private static void CheckTabSelectionHistory(WindowSettingsService service, string root)
    {
        var history = new TabSelectionHistory();
        Assert(history.Peek(-1) == null && history.Peek(1) == null, "Empty history");
        for (int i = 0; i <= 100; i++) history.Record($"tab-{i}");
        for (int i = 99; i >= 1; i--)
        {
            Assert(history.Peek(-1) == $"tab-{i}", "Capacity preserves newest selection order");
            history.Move(-1);
        }
        Assert(history.Peek(-1) == null, "History stores 100 selections");
        Assert(!history.Record("tab-1") && history.Peek(1) == "tab-2", "Repeated selection preserves forward history");
        Assert(history.Record("new") && history.Peek(1) == null, "New selection truncates forward history");
        history.Clear();
        foreach (var id in new[] { "A", "B", "A", "C" }) history.Record(id);
        history.Move(-1);
        history.RemoveUnavailable(id => id == "B");
        Assert(history.Peek(-1) == null && history.Peek(1) == "C", "Removing a tab collapses adjacent copies across the cursor");
        history.Clear();
        foreach (var id in new[] { "A", "B", "C" }) history.Record(id);
        history.Move(-1);
        history.RemoveUnavailable(id => id == "B");
        history.Record("D");
        Assert(history.Peek(-1) == "A" && history.Peek(1) == "C", "A close fallback keeps live entries on both sides");

        var model = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
        var tabs = new[] { Tab("A", service), Tab("B", service), Tab("C", service), Tab("D", service) };
        foreach (var tab in tabs) model.Tabs.Add(tab);
        model.SelectedTab = tabs[0];
        Assert(!model.CanGoBackInTabHistory && !model.CanGoForwardInTabHistory, "First selection has no navigation target");
        model.SelectedTab = tabs[2];
        model.SelectedTab = tabs[1];
        tabs[2].Title = "Renamed";
        tabs[2].IsLocked = true;
        model.Tabs.Move(2, 3);
        var folderBack = (Stack<string>)GetField(tabs[1].ViewModel, "_backHistory")!;
        folderBack.Push("C:\\Folder history");
        tabs[1].CurrentPath = root;
        Assert(model.NavigateTabHistory(-1) == tabs[2], "Back selects the same locked tab after rename and reorder");
        Assert(model.NavigateTabHistory(-1) == tabs[0] && !model.CanGoBackInTabHistory, "Back reaches the first entry");
        Assert(model.NavigateTabHistory(1) == tabs[2] && model.NavigateTabHistory(1) == tabs[1] &&
            !model.CanGoForwardInTabHistory && folderBack.Peek() == "C:\\Folder history", "Forward reaches the last entry and preserves folder history");
        model.CloseTabCommand.Execute(tabs[0]);
        Assert(model.NavigateTabHistory(-1) == tabs[2] && !model.CanGoBackInTabHistory, "Closing an inactive tab removes every reference");
        model.SelectedTab = tabs[3];
        Assert(!model.CanGoForwardInTabHistory, "Selecting a new tab after Back ends the old branch");
        model.CloseTabCommand.Execute(tabs[3]);
        Assert(model.SelectedTab != tabs[3] && model.NavigateTabHistory(1) == null, "Closing the current tab selects a live fallback");
        model.CloseOtherTabsCommand.Execute(tabs[2]);
        Assert(model.SelectedTab == tabs[2] && !model.CanGoBackInTabHistory, "Bulk close leaves only live selections");

        model.Tabs.Add(tabs[0] = Tab("New A", service));
        model.SelectedTab = tabs[0];
        model.ToggleSplitPaneCommand.Execute(null);
        Assert(model.NavigateTabHistory(-1) == tabs[2], "Single history follows the left pane");
        var rightInitial = model.SelectedRightPaneTab!;
        Models.Add(rightInitial.ViewModel);
        var rightNew = Tab("Right", service);
        model.RightPaneTabs.Add(rightNew);
        model.SelectedRightPaneTab = rightNew;
        model.ActivePane = 2;
        Assert(model.NavigateTabHistory(-1) == rightInitial && model.ActivePane == 2, "Right pane uses its own history");
        Assert(model.MoveTabToPane(tabs[0], right: true), "Tab moves to the right pane");
        model.ActivePane = 0;
        Assert(!model.CanGoForwardInTabHistory && model.NavigateTabHistory(1) == null, "Moved tab removed from origin history");
        model.ActivePane = 2;
        Assert(model.NavigateTabHistory(-1) == rightInitial, "Moved tab becomes the destination's newest selection");
        model.ToggleSplitPaneCommand.Execute(null);
        model.ToggleSplitPaneCommand.Execute(null);
        model.ActivePane = 2;
        Assert(!model.CanGoBackInTabHistory && !model.CanGoForwardInTabHistory, "Closing split discards the right pane's history");

        var restoreService = FakeService(Path.Combine(root, "history-restore.json"));
        restoreService.GetSettings().TabPaths = [root, root, root];
        restoreService.GetSettings().SelectedTabIndex = 1;
        var restored = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: restoreService);
        Invoke(restored, "RestoreTabs");
        Models.AddRange(restored.Tabs.Select(tab => tab.ViewModel));
        Assert(restored.Tabs.Count == 3 && !restored.CanGoBackInTabHistory && !restored.CanGoForwardInTabHistory,
            "Restoring several tabs seeds only the selected tab");
        var restoredSelection = restored.SelectedTab;
        restored.SelectedTab = restored.Tabs[0];
        Assert(restored.NavigateTabHistory(-1) == restoredSelection, "Restored selected tab becomes the first entry");
    }

    private sealed class HistoryPageProvider(ExplorerPage page) : INavigationViewPageProvider
    {
        public object? GetPage(Type pageType) => pageType == typeof(ExplorerPage) ? page : null;
    }

    private static void CheckTabHistoryWindow(WindowSettingsService service, string theme, string root, string[] args)
    {
        service.GetSettings().Theme = theme;
        bool checkFirstFrame = args.Contains("--first-window-frame-only");
        service.GetSettings().IsNavigationPaneOpen = checkFirstFrame;
        var model = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
        var group = new Wpf.Ui.Controls.TabGroup { Id = "projects", Header = "Projects", IsExpanded = true };
        var otherGroup = new Wpf.Ui.Controls.TabGroup { Id = "other", Header = "Archive", IsExpanded = false };
        model.TabGroups.Add(group);
        model.TabGroups.Add(otherGroup);
        var first = Tab("Project files", service);
        first.GroupId = group.Id;
        first.IsLocked = true;
        var middle = Tab("Downloads", service);
        var last = Tab("Shared folders", service);
        foreach (var sample in new[] { first, middle, last })
        {
            sample.CurrentPath = Directory.CreateDirectory(Path.Combine(root, sample.Title)).FullName;
            sample.ViewModel.CurrentPath = sample.CurrentPath;
            sample.ViewModel.IsHomePage = false;
            sample.ViewModel.ViewMode = ViewMode.Details;
        }
        if (checkFirstFrame)
            first.ViewModel.Items.Add(new FileSystemItem { Name = "First.txt", FullPath = Path.Combine(first.CurrentPath, "First.txt") });
        foreach (string fileName in new[] { "Meeting notes.txt", "Project plan.pdf", "Reference.xlsx" })
            middle.ViewModel.Items.Add(new FileSystemItem { Name = fileName, FullPath = Path.Combine(middle.CurrentPath, fileName), Size = 4096 });
        for (int i = 0; i < 90; i++)
        {
            string fileName = $"Sample {i:00}.txt";
            middle.ViewModel.Items.Add(new FileSystemItem { Name = fileName, FullPath = Path.Combine(middle.CurrentPath, fileName) });
        }
        model.Tabs.Add(first);
        model.Tabs.Add(middle);
        for (int i = 0; i < 12; i++) model.Tabs.Add(Tab($"Workspace {i + 1}", service));
        model.Tabs.Add(last);
        var archived = Tab("Archived files", service);
        archived.GroupId = otherGroup.Id;
        model.Tabs.Add(archived);
        model.SelectedTab = first;

        var page = new ExplorerPage(model);
        SetField(page, "_cachedWindowSettingsService", service);
        var provider = new HistoryPageProvider(page);
        var navigation = new Wpf.Ui.NavigationService(provider);
        var chrome = (MainWindowViewModel)RuntimeHelpers.GetUninitializedObject(typeof(MainWindowViewModel));
        chrome.ApplicationTitle = "Fast Explorer";
        var window = new MainWindow(chrome, provider, navigation, new Wpf.Ui.SnackbarService(), service)
        {
            Width = 1000, Height = 630, Left = 30, Top = 30,
            WindowStartupLocation = WindowStartupLocation.Manual, ShowInTaskbar = args.Contains("--interactive-tab-history")
        };
        SetField(window, "_cachedExplorerPageViewModel", model);
        Application.Current.MainWindow = window;
        bool rendered = false;
        window.ContentRendered += (_, _) => rendered = true;
        try
        {
            if (checkFirstFrame)
            {
                bool? simultaneous = null;
                void Observe(object? sender, EventArgs e)
                {
                    if (!window.IsVisible) return;
                    CompositionTarget.Rendering -= Observe;
                    var root = (StartupNavigationView)window.GetNavigation();
                    var menu = (FrameworkElement)root.Template.FindName("PaneGrid", root);
                    simultaneous = menu.IsVisible && menu.ActualWidth > root.CompactPaneLength &&
                        ReferenceEquals(root.CurrentContent, page) &&
                        Descendants<FrameworkElement>(page).Any(ContainsFirstRow);
                }

                bool ContainsFirstRow(FrameworkElement element)
                {
                    if (!element.IsVisible || !ReferenceEquals(element.DataContext, first)) return false;
                    if (element is DataGrid grid)
                        return grid.ItemContainerGenerator.ContainerFromIndex(0) is DataGridRow;
#if FASTDATAGRID_DETAILS
                    if (element is FastDataGrid.FastDataGrid fastGrid)
                        return fastGrid.RowCount > 0 && !fastGrid.GetVisibleCellBounds(0, 0).IsEmpty;
#endif
                    return false;
                }

                CompositionTarget.Rendering += Observe;
                try
                {
                    Await(window.ShowInitialPageAsync(typeof(ExplorerPage)));
                    StartupPumpUntil(() => simultaneous.HasValue);
                    Assert(simultaneous == true, "The first visible frame contains the navigation menu and the prepared file row.");
                }
                finally { CompositionTarget.Rendering -= Observe; }
                return;
            }

            window.Show();
            navigation.GetNavigationControl().ReplaceContent(page);
            StartupPumpUntil(() => rendered);
            Pump();
            var back = (Button)window.FindName("TabHistoryBackButton")!;
            var forward = (Button)window.FindName("TabHistoryForwardButton")!;
            var backPeer = UIElementAutomationPeer.CreatePeerForElement(back)!;
            var forwardPeer = UIElementAutomationPeer.CreatePeerForElement(forward)!;
            if (args.Contains("--tab-history-timing"))
            {
                MeasureTabHistorySwitches(page, model, first, middle);
                return;
            }
            if (args.Contains("--side-tab-history-keys-only"))
            {
                model.TabDisplayMode = TabDisplayMode.Side;
                model.SelectedTab = model.Tabs[model.Tabs.IndexOf(last) - 1];
                var previous = model.SelectedTab;
                model.SelectedTab = last;
                Pump();
                ListBoxItem Row(ExplorerTab tab)
                {
                    var side = Descendants<SideTabStrip>(page).Single(element => element.IsVisible);
                    var list = (ListBox)side.FindName("TabList")!;
                    return (ListBoxItem)list.ItemContainerGenerator.ContainerFromItem(tab);
                }
                Assert(Row(last).Focus(), "Focus the selected Side row before title navigation");
                InvokeHistoryButton(backPeer);
                Assert(model.SelectedTab == previous, "Title Back selects the previous Side tab");
                Assert(Row(previous!).IsKeyboardFocused, "Title Back retains keyboard focus on the selected Side row");
                PressNativeArrow(window, Key.Down);
                Assert(model.SelectedTab == last && Row(last).IsKeyboardFocused, "Side Down starts from the tab reached by Title Back");
                InvokeHistoryButton(backPeer);
                InvokeHistoryButton(forwardPeer);
                Assert(model.SelectedTab == last && Row(last).IsKeyboardFocused, "Title Forward restores the Side arrow selection and focus");
                PressNativeArrow(window, Key.Up);
                Assert(model.SelectedTab == previous && Row(previous!).IsKeyboardFocused, "Side Up starts from the tab reached by Title Forward");
                RunInteractiveTabHistory(window, args);
                return;
            }
            Assert(backPeer.GetAutomationId() == "TabHistoryBackButton" && forwardPeer.GetAutomationId() == "TabHistoryForwardButton",
                "Title bar exposes both automation IDs");
            Assert(backPeer.GetName() == LocalizationHelper.GetString("TabHistoryBack") &&
                forwardPeer.GetName() == LocalizationHelper.GetString("TabHistoryForward"), "Title bar exposes localized names");
            Assert(!backPeer.IsEnabled() && !forwardPeer.IsEnabled(), "Startup title buttons are disabled in UI Automation");
            var title = (Wpf.Ui.Controls.TitleBar)window.FindName("TitleBar")!;
            var caption = (FrameworkElement)title.Template.FindName("PART_CloseButton", title);
            Assert(back.PointToScreen(new Point(back.ActualWidth, 0)).X <= forward.PointToScreen(new Point()).X &&
                forward.PointToScreen(new Point(forward.ActualWidth, 0)).X < caption.PointToScreen(new Point()).X,
                "History buttons fit before the system caption controls");
            Assert(HitTestTitle(window, back, back.ActualWidth / 2) == 1, "Disabled history button stays in the client area");
            var header = (FrameworkElement)title.Header!;
            nint captionHit = HitTestTitle(window, header, header.ActualWidth / 2);
            Assert(captionHit == 2, $"The title text remains draggable (hit={captionHit})");

            foreach (var mode in new[] { TabDisplayMode.Top, TabDisplayMode.Side })
            {
                model.TabDisplayMode = mode;
                model.SelectedTab = middle;
                Pump();
                var grid = Descendants<DataGrid>(page).Single(element => element.IsVisible && element.DataContext == middle);
                var file = middle.ViewModel.Items[0];
                grid.SelectedItem = file;
                var listScroll = Child<ScrollViewer>(grid)!;
                listScroll.ScrollToVerticalOffset(listScroll.ScrollableHeight / 2);
                Pump();
                double fileListOffset = listScroll.VerticalOffset;
                Assert(fileListOffset > 0, $"{mode}: test folder has a scrolled file list");
                model.SelectedTab = last;
                group.IsExpanded = false;
                Pump();
                Assert(backPeer.IsEnabled() && !forwardPeer.IsEnabled(), $"{mode}: history buttons reflect end of history");
                Assert(HitTestTitle(window, back, back.ActualWidth / 2) == 1, $"{mode}: enabled history button is not caption");
                InvokeHistoryButton(backPeer);
                Assert(model.SelectedTab == middle, $"{mode}: UI Automation Back changes selected tab");
                var restoredGrid = Descendants<DataGrid>(page).Single(element => element.IsVisible && element.DataContext == middle);
                Assert(restoredGrid.SelectedItem == file, $"{mode}: history restores the existing file selection");
                Assert(Math.Abs(Child<ScrollViewer>(restoredGrid)!.VerticalOffset - fileListOffset) < 1,
                    $"{mode}: history restores the file list scroll position");
                if (mode == TabDisplayMode.Top && args.Contains("--history-screenshot"))
                    SaveHistoryScreenshot(window, theme, args);
                InvokeHistoryButton(backPeer);
                Assert(model.SelectedTab == first && group.IsExpanded && !otherGroup.IsExpanded,
                    $"{mode}: Back reveals the locked tab and expands only its group");
                InvokeHistoryButton(forwardPeer);
                InvokeHistoryButton(forwardPeer);
                Assert(model.SelectedTab == last && !forwardPeer.IsEnabled(), $"{mode}: Forward reaches the end");
                Assert(!back.IsKeyboardFocusWithin && !forward.IsKeyboardFocusWithin, $"{mode}: focus is clear of the title buttons");
                if (mode == TabDisplayMode.Top)
                {
                    var owner = (Wpf.Ui.Controls.TabView)page.FindName("SinglePaneTabControl")!;
                    var scroll = (ScrollViewer)owner.Template.FindName("PART_HeaderScroller", owner);
                    Assert(scroll.ScrollableWidth > 0 && scroll.HorizontalOffset > 0, "Top reveals a tab beyond the horizontal viewport");
                    InvokeHistoryButton(backPeer);
                    InvokeHistoryButton(backPeer);
                }
                else
                {
                    var strip = Descendants<SideTabStrip>(page).Single(element => element.IsVisible);
                    var list = (ListBox)strip.FindName("TabList")!;
                    var row = (FrameworkElement)list.ItemContainerGenerator.ContainerFromItem(last);
                    var point = row.TranslatePoint(new Point(0, row.ActualHeight / 2), list);
                    Assert(point.Y >= 0 && point.Y < list.ActualHeight, "Side reveals the selected tab in its vertical viewport");
                }
            }

            model.ToggleSplitPaneCommand.Execute(null);
            Pump();
            Assert(model.SelectedLeftPaneTab == last && backPeer.IsEnabled(),
                $"Split retains the left pane's Back state (pane={model.ActivePane}, left={model.SelectedLeftPaneTab?.Title})");
            var originalRight = model.SelectedRightPaneTab;
            if (originalRight != null) Models.Add(originalRight.ViewModel);
            model.ActivePane = 2;
            Pump();
            Assert(!backPeer.IsEnabled() && !forwardPeer.IsEnabled(), "Title buttons reflect the active right pane");
            var right = Tab("Right workspace", service);
            model.RightPaneTabs.Add(right);
            model.SelectedRightPaneTab = right;
            Pump();
            InvokeHistoryButton(backPeer);
            Assert(model.SelectedRightPaneTab == originalRight && model.SelectedLeftPaneTab == last && model.ActivePane == 2,
                "Title Back acts on the right pane without activating the left pane");
            model.ToggleSplitPaneCommand.Execute(null);
            Pump();
            Assert(model.SelectedTab == last && backPeer.IsEnabled(), "Returning to one pane restores its title button state");
            RunInteractiveTabHistory(window, args);
        }
        finally { if (window.IsLoaded) window.Close(); }
    }

    private static void MeasureTabHistorySwitches(ExplorerPage page, ExplorerPageViewModel model, ExplorerTab first, ExplorerTab second)
    {
        const int rounds = 24;
        foreach (var mode in new[] { TabDisplayMode.Top, TabDisplayMode.Side })
        {
            model.TabDisplayMode = mode;
            model.SelectedTab = first;
            model.SelectedTab = second;
            Pump();
            int headerRequests = 0;
            void CountHeaderRequests(object sender, RequestBringIntoViewEventArgs e)
            {
                if (e.TargetObject is FrameworkElement { DataContext: ExplorerTab } and (TabItem or ListBoxItem))
                    headerRequests++;
            }
            page.AddHandler(FrameworkElement.RequestBringIntoViewEvent, new RequestBringIntoViewEventHandler(CountHeaderRequests), true);
            try
            {
                var regular = new List<double>(rounds);
                var history = new List<double>(rounds);
                int regularRequests = 0, historyRequests = 0;
                for (int i = 0; i < rounds; i++)
                {
                    int before = headerRequests;
                    long started = System.Diagnostics.Stopwatch.GetTimestamp();
                    model.SelectedTab = first;
                    Pump();
                    model.SelectedTab = second;
                    Pump();
                    regular.Add(System.Diagnostics.Stopwatch.GetElapsedTime(started).TotalMilliseconds / 2);
                    regularRequests += headerRequests - before;

                    before = headerRequests;
                    started = System.Diagnostics.Stopwatch.GetTimestamp();
                    page.NavigateTabHistory(-1);
                    Pump();
                    page.NavigateTabHistory(1);
                    Pump();
                    history.Add(System.Diagnostics.Stopwatch.GetElapsedTime(started).TotalMilliseconds / 2);
                    historyRequests += headerRequests - before;
                    Assert(model.SelectedTab == second, $"{mode}: timing returns to the second tab");
                }
                regular.Sort();
                history.Sort();
                Console.WriteLine($"{mode} median per switch: normal={regular[rounds / 2]:F2} ms, history={history[rounds / 2]:F2} ms. " +
                    $"Header reveal requests: normal={regularRequests}, history={historyRequests} ({rounds * 2} switches each).");
            }
            finally
            {
                page.RemoveHandler(FrameworkElement.RequestBringIntoViewEvent, new RequestBringIntoViewEventHandler(CountHeaderRequests));
            }
        }
    }

    private static void RunInteractiveTabHistory(MainWindow window, string[] args)
    {
        if (!args.Contains("--interactive-tab-history")) return;
        var frame = new DispatcherFrame();
        void StopInteractiveTest(object? sender, System.ComponentModel.CancelEventArgs e)
        {
            e.Cancel = true;
            frame.Continue = false;
        }
        window.Closing += StopInteractiveTest;
        Console.WriteLine("READY: tab history window");
        try { Dispatcher.PushFrame(frame); }
        finally { window.Closing -= StopInteractiveTest; }
    }

    private static void InvokeHistoryButton(AutomationPeer peer)
    {
        ((IInvokeProvider)peer.GetPattern(PatternInterface.Invoke)).Invoke();
        Pump();
    }

    [DllImport("user32.dll", EntryPoint = "SendMessageW")]
    private static extern nint SendHistoryHitTest(nint hwnd, uint message, nint wParam, nint lParam);

    [DllImport("user32.dll")]
    private static extern bool GetCursorPos(out System.Drawing.Point position);

    [DllImport("user32.dll")]
    private static extern bool SetCursorPos(int x, int y);

    private static nint HitTestTitle(Window window, FrameworkElement element, double x)
    {
        var screen = element.PointToScreen(new Point(x, element.ActualHeight / 2));
        int xScreen = (int)screen.X, yScreen = (int)screen.Y;
        int packed = (ushort)(short)xScreen | ((ushort)(short)yScreen << 16);
        // WPF-UI prefers the live cursor over lParam for its own caption hit test.
        bool moved = GetCursorPos(out var previous) && SetCursorPos(xScreen, yScreen);
        try { return SendHistoryHitTest(new WindowInteropHelper(window).Handle, 0x0084, 0, packed); }
        finally { if (moved) SetCursorPos(previous.X, previous.Y); }
    }

    private static void SaveHistoryScreenshot(MainWindow window, string theme, string[] args)
    {
        window.Activate();
        Pump();
        var root = (FrameworkElement)window.FindName("RootGrid")!;
        var topLeft = root.PointToScreen(new Point());
        var bottomRight = root.PointToScreen(new Point(root.ActualWidth, 170));
        using var bitmap = new System.Drawing.Bitmap((int)(bottomRight.X - topLeft.X), (int)(bottomRight.Y - topLeft.Y));
        using var graphics = System.Drawing.Graphics.FromImage(bitmap);
        graphics.CopyFromScreen((int)topLeft.X, (int)topLeft.Y, 0, 0, bitmap.Size);
        string directory = args[Array.IndexOf(args, "--history-screenshot") + 1];
        using var file = File.Create(Path.Combine(directory, $"tab-history-{theme.ToLowerInvariant()}.png"));
        bitmap.Save(file, System.Drawing.Imaging.ImageFormat.Png);
    }
}

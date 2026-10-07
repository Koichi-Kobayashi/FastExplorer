using System.Collections.ObjectModel;
using System.IO;
using System.Reflection;
using System.Runtime.CompilerServices;
using System.Text.Json;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Data;
using System.Windows.Markup;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using System.Xml.Linq;
using FastExplorer.Controls;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;

internal static class Program
{
    private static int _checks;
    private static readonly List<ExplorerViewModel> Models = new();

    [STAThread]
    private static void Main()
    {
        var root = Path.Combine(Path.GetTempPath(), "FastExplorer-tabs-" + Guid.NewGuid());
        Directory.CreateDirectory(root);
        var app = new Application { ShutdownMode = ShutdownMode.OnExplicitShutdown };
        SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
        try
        {
            var service = FakeService(Path.Combine(root, "settings.json"));
            CheckTooltip();
            CheckSession(service);
            CheckNavigation(service, root);
            foreach (var theme in new[] { "Light", "Dark" }) CheckLayout(app, service, theme);
            CheckDelayedRestoration(service);
            CheckPage(app, service);
            CheckWiring();
            Console.WriteLine($"PASS: {_checks} tab display checks (state, panes, session, tooltips, widths, scrolling, commands and Light/Dark WPF layouts).");
        }
        finally
        {
            foreach (var model in Models)
                typeof(ExplorerViewModel).GetMethod("CleanupTabResources", BindingFlags.NonPublic | BindingFlags.Instance)!.Invoke(model, null);
            if (Path.GetDirectoryName(root) != Path.TrimEndingDirectorySeparator(Path.GetTempPath())) throw new Exception("Unexpected test path");
            Directory.Delete(root, true);
            app.Shutdown();
        }
    }

    private static WindowSettingsService FakeService(string path)
    {
        var service = (WindowSettingsService)RuntimeHelpers.GetUninitializedObject(typeof(WindowSettingsService));
        SetField(service, "_settingsFilePath", path);
        SetField(service, "_settings", new WindowSettings());
        return service;
    }

    private static void CheckTooltip()
    {
        var tab = new ExplorerTab();
        int notifications = 0;
        tab.PropertyChanged += (_, e) => { if (e.PropertyName == nameof(ExplorerTab.ParentPath)) notifications++; };
        foreach (var pair in new[]
        {
            ("C:\\Users\\kobayashi\\Pictures\\page", "C:\\Users\\kobayashi\\Pictures"),
            ("D:\\Test", "D:\\"), ("D:\\Test\\", "D:\\"), ("D:\\", "D:\\"),
            ("\\\\server\\share\\folder", "\\\\server\\share"), ("", "")
        })
        {
            tab.CurrentPath = pair.Item1;
            Assert(tab.ParentPath == pair.Item2, "Parent tooltip: " + pair.Item1);
        }
        Assert(notifications == 6, "Parent tooltip notifies on every path change");
    }

    private static ExplorerTab Tab(string title, WindowSettingsService service)
    {
        var model = new ExplorerViewModel(new FileSystemService(), windowSettingsService: service);
        Models.Add(model);
        return new ExplorerTab { Title = title, CurrentPath = "shell:RecycleBinFolder", ViewModel = model, IsItemsLoaded = true };
    }

    private static void CheckSession(WindowSettingsService service)
    {
        var vm = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
        var tab = Tab("Selected", service);
        vm.Tabs.Add(tab);
        vm.SelectedTab = tab;
        var back = (Stack<string>)GetField(tab.ViewModel, "_backHistory")!;
        var forward = (Stack<string>)GetField(tab.ViewModel, "_forwardHistory")!;
        back.Push("D:\\History"); forward.Push("D:\\Forward");
        var settingsVm = new SettingsViewModel(service);
        foreach (var mode in new[] { TabDisplayMode.Side, TabDisplayMode.Top, TabDisplayMode.Side })
        {
            settingsVm.TabDisplayMode = mode;
            Assert(vm.TabDisplayMode == mode && vm.SelectedTab == tab && vm.Tabs[0] == tab, "Mode preserves collection and selected tab");
            Assert(back.Peek() == "D:\\History" && forward.Peek() == "D:\\Forward", "Mode preserves history");
        }
        vm.ChangeTabDisplayModeCommand.Execute(TabDisplayMode.Top);
        Assert(settingsVm.TabDisplayMode == TabDisplayMode.Top, "Context menu command updates settings view model");
        vm.ChangeTabDisplayModeCommand.Execute(TabDisplayMode.Side);
        vm.ToggleSplitPaneCommand.Execute(null);
        Assert(vm.TabDisplayMode == TabDisplayMode.Side && vm.SelectedLeftPaneTab == tab, "Side Single to Split");
        vm.ToggleSplitPaneCommand.Execute(null);
        Assert(vm.TabDisplayMode == TabDisplayMode.Side && vm.SelectedTab == tab && vm.RightPaneTabs.Count == 0, "Side Split to Single keeps existing left-pane policy");
        for (int i = 0; i < 3; i++) { vm.ToggleSplitPaneCommand.Execute(null); vm.ToggleSplitPaneCommand.Execute(null); }
        Assert(vm.TabDisplayMode == TabDisplayMode.Side && vm.SelectedTab == tab, "Repeated split changes preserve display mode");

        var settings = service.GetSettings();
        settings.TabPaths = new() { "shell:RecycleBinFolder", "shell:MyComputerFolder", "shell:RecycleBinFolder" };
        settings.SelectedTabIndex = 2;
        settings.LeftPaneTabPaths = new(settings.TabPaths);
        settings.RightPaneTabPaths = new() { "shell:MyComputerFolder", "shell:RecycleBinFolder" };
        settings.SelectedLeftPaneTabIndex = 1;
        settings.SelectedRightPaneTabIndex = 1;
        service.SaveSettings(settings);
        var json = File.ReadAllText((string)GetField(service, "_settingsFilePath")!);
        var decoded = JsonSerializer.Deserialize<WindowSettings>(json, new JsonSerializerOptions
        { NumberHandling = System.Text.Json.Serialization.JsonNumberHandling.AllowNamedFloatingPointLiterals })!;
        Assert(decoded.TabDisplayMode == TabDisplayMode.Side && decoded.SelectedTabIndex == 2, "Mode and selected index serialize");
        var restored = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
        Invoke(restored, "RestoreTabs"); Pump();
        Assert(restored.Tabs.Select(t => t.CurrentPath).SequenceEqual(settings.TabPaths), "Session restores tab order including duplicate paths");
        Assert(restored.SelectedTab == restored.Tabs[2], "Session restores selected duplicate by index");
        var split = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service) { IsSplitPaneEnabled = true };
        Invoke(split, "RestoreTabs"); Pump();
        Assert(split.SelectedLeftPaneTab == split.LeftPaneTabs[1] && split.SelectedRightPaneTab == split.RightPaneTabs[1], "Both selected tabs restore independently");
        foreach (var t in restored.Tabs.Concat(split.LeftPaneTabs).Concat(split.RightPaneTabs)) Models.Add(t.ViewModel);

        var immediate = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
        Invoke(immediate, "RestoreTabs");
        Assert(immediate.Tabs.Count == settings.TabPaths.Count && immediate.SelectedTab == immediate.Tabs[2],
            "Saved selection is ready before startup navigation and user actions");
        immediate.SelectedTab = immediate.Tabs[0];
        Pump();
        Assert(immediate.SelectedTab == immediate.Tabs[0], "Deferred restoration does not overwrite a newer selection");
        foreach (var t in immediate.Tabs) Models.Add(t.ViewModel);
        var earlySplit = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
        Invoke(earlySplit, "RestoreTabs");
        var expectedTabs = earlySplit.Tabs.ToArray();
        earlySplit.ToggleSplitPaneCommand.Execute(null); Pump();
        Assert(earlySplit.LeftPaneTabs.SequenceEqual(expectedTabs) && earlySplit.Tabs.Count == 0,
            "Splitting immediately after restore does not leave tabs in a hidden collection");
        foreach (var t in earlySplit.LeftPaneTabs.Concat(earlySplit.RightPaneTabs)) Models.Add(t.ViewModel);
    }

    private static void CheckNavigation(WindowSettingsService service, string root)
    {
        var first = Path.Combine(root, "parent", "first");
        var child = Path.Combine(first, "child");
        Directory.CreateDirectory(child);
        var vm = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
        var tab = (ExplorerTab)typeof(ExplorerPageViewModel).GetMethod("CreateAndRestoreTab", BindingFlags.NonPublic | BindingFlags.Instance)!.Invoke(vm, new object[] { first })!;
        Models.Add(tab.ViewModel);
        Await(tab.ViewModel.TryNavigateToPathAsync(first)); Pump();
        Assert(tab.ParentPath == Path.GetDirectoryName(first), "Tooltip after initial folder navigation");
        Await(tab.ViewModel.TryNavigateToPathAsync(child)); Pump();
        Assert(tab.ParentPath == first, "Tooltip updates after folder navigation");
        tab.ViewModel.NavigateToParentCommand.Execute(null); WaitForNavigation(tab, first); Pump();
        Assert(tab.CurrentPath == first && tab.ParentPath == Path.GetDirectoryName(first), "Tooltip updates after Back");
        tab.ViewModel.NavigateForwardCommand.Execute(null); WaitForNavigation(tab, child); Pump();
        Assert(tab.CurrentPath == child && tab.ParentPath == first, "Tooltip updates after Forward");

        var startup = Path.Combine(root, "startup"); Directory.CreateDirectory(startup);
        var startupService = FakeService(Path.Combine(root, "startup-settings.json"));
        startupService.GetSettings().TabPaths = new() { first, first, child };
        startupService.GetSettings().SelectedTabIndex = 2;
        var startupVm = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: startupService);
        var initialization = (Task)typeof(ExplorerPageViewModel).GetMethod("InitializeNormalModeAsync", BindingFlags.NonPublic | BindingFlags.Instance)!.Invoke(startupVm, new object[] { startup })!;
        Await(initialization); Pump(); WaitForNavigation(startupVm.SelectedTab!, startup);
        Assert(startupVm.SelectedTab == startupVm.Tabs[2] && startupVm.Tabs[2].CurrentPath == startup && startupVm.Tabs[0].CurrentPath == first,
            "Startup path opens in the restored selected tab and is not overwritten later");
        foreach (var restoredTab in startupVm.Tabs) Models.Add(restoredTab.ViewModel);
    }

    private static void CheckLayout(Application app, WindowSettingsService service, string theme)
    {
        app.Resources.MergedDictionaries.Clear();
        app.Resources.MergedDictionaries.Add((ResourceDictionary)XamlReader.Parse(
            $"<ui:ThemesDictionary xmlns:ui=\"clr-namespace:Wpf.Ui.Markup;assembly=Wpf.Ui\" Theme=\"{theme}\" />"));
        app.Resources.MergedDictionaries.Add((ResourceDictionary)XamlReader.Parse(
            "<ui:ControlsDictionary xmlns:ui=\"clr-namespace:Wpf.Ui.Markup;assembly=Wpf.Ui\" />"));
        var settings = service.GetSettings();
        settings.LeftSideTabWidth = 180; settings.RightSideTabWidth = 220;
        settings.LeftSideTabVerticalOffset = 160; settings.RightSideTabVerticalOffset = 240;
        var tabs = new ObservableCollection<ExplorerTab>(Enumerable.Range(0, 30).Select(i => Tab($"Folder {i} with a very long title for trimming", service)));
        var owner = new TabControl { ItemsSource = tabs, DisplayMemberPath = nameof(ExplorerTab.Title), SelectedItem = tabs[12] };
        var strip = new SideTabStrip { Owner = owner, Mode = TabDisplayMode.Side, SettingsService = service };
        var dock = new DockPanel { LastChildFill = true, Background = (Brush)app.FindResource("ApplicationBackgroundBrush") };
        DockPanel.SetDock(strip, Dock.Left); dock.Children.Add(strip); dock.Children.Add(owner);
        var window = new Window { Width = 640, Height = 420, Content = dock, Left = -10000, Top = -10000, ShowActivated = false, ShowInTaskbar = false };
        try
        {
            window.Show(); Pump();
            var header = (FrameworkElement)owner.Template.FindName("HeaderPanel", owner)!;
            var row = (FrameworkElement)VisualTreeHelper.GetParent(header);
            var content = owner.Template.FindName("PART_SelectedContentHost", owner);
            var list = (ListBox)strip.FindName("TabList");
            var scroll = Child<ScrollViewer>(list)!;
            Assert(row.Visibility == Visibility.Collapsed && strip.IsVisible, theme + " Side header and list");
            Assert(ReferenceEquals(list.ItemsSource, tabs) && ReferenceEquals(list.SelectedItem, owner.SelectedItem), "Shared items and selection");
            Assert(Math.Abs(strip.ActualWidth - 180) < 1 && scroll.ScrollableHeight > 300, "Width and isolated vertical overflow");
            Assert(Math.Abs(scroll.VerticalOffset - 160) < 1, "Startup scroll offset");
            list.SelectedItem = tabs[15]; Pump();
            Assert(owner.SelectedItem == tabs[15], "Side selection forwards to owner");
            scroll.ScrollToVerticalOffset(200); Pump();
            strip.Mode = TabDisplayMode.Top; Pump();
            Assert(row.Visibility == Visibility.Visible && !strip.IsVisible && owner.SelectedItem == tabs[15], "Top preserves selection");
            Assert(ReferenceEquals(content, owner.Template.FindName("PART_SelectedContentHost", owner)), "Content host is never recreated");
            strip.Mode = TabDisplayMode.Side; Pump();
            Assert(Math.Abs(scroll.VerticalOffset - 200) < 1, "Top to Side restores scroll offset");
            list.Template = (ControlTemplate)XamlReader.Parse(
                "<ControlTemplate xmlns=\"http://schemas.microsoft.com/winfx/2006/xaml/presentation\" TargetType=\"ListBox\"><ScrollViewer HorizontalScrollBarVisibility=\"Disabled\" VerticalScrollBarVisibility=\"Auto\" CanContentScroll=\"False\"><ItemsPresenter /></ScrollViewer></ControlTemplate>");
            Pump();
            scroll = Child<ScrollViewer>(list)!;
            Assert(Math.Abs(scroll.VerticalOffset - 200) < 1, "Recreating the side list template restores scroll position");
            tabs.Move(25, 1); Pump();
            Assert(list.Items[1] == tabs[1] && owner.Items[1] == tabs[1] && owner.SelectedItem == tabs[16], "Reorder shares order and selection");
            var dragged = tabs[25];
            var targetItem = (ListBoxItem)list.ItemContainerGenerator.ContainerFromIndex(1);
            var selected = owner.SelectedItem;
            var constructor = typeof(DragEventArgs).GetConstructors(BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic).Single(c => c.GetParameters().Length == 5);
            var drop = (DragEventArgs)constructor.Invoke(new object[]
            {
                new DataObject("FastExplorer.SideTabReorder", dragged), DragDropKeyStates.None,
                DragDropEffects.Move, targetItem, new Point(0, 0)
            });
            drop.RoutedEvent = UIElement.DropEvent;
            drop.Source = targetItem;
            Invoke(strip, "Tabs_Drop", list, drop); Pump();
            Assert(tabs[1] == dragged && owner.SelectedItem == selected && drop.Handled, "Side drop reorders original collection without changing selection");
            var beforeForeignDrop = tabs.ToArray();
            var foreignDrop = (DragEventArgs)constructor.Invoke(new object[]
            {
                new DataObject("FastExplorer.SideTabReorder", Tab("Other pane", service)), DragDropKeyStates.None,
                DragDropEffects.Move, targetItem, new Point(0, 0)
            });
            foreignDrop.RoutedEvent = UIElement.DropEvent; foreignDrop.Source = targetItem;
            Invoke(strip, "Tabs_Drop", list, foreignDrop); Pump();
            Assert(tabs.SequenceEqual(beforeForeignDrop) && owner.SelectedItem == selected, "A foreign pane drop does not remove or insert tabs");
            Invoke(strip, "Width_DragDelta", strip, new DragDeltaEventArgs(40, 0));
            Invoke(strip, "Width_DragCompleted", strip, new DragCompletedEventArgs(40, 0, false)); Pump();
            Assert(Math.Abs(settings.LeftSideTabWidth - 220) < 1, "Drag width persists");
            dock.Visibility = Visibility.Collapsed; Pump();
            settings.LeftSideTabWidth = 190;
            dock.Visibility = Visibility.Visible; Pump();
            Assert(Math.Abs(strip.Width - 190) < 1, "Pane reappearance restores width");
            settings.LeftSideTabVerticalOffset = 100000;
            strip.Mode = TabDisplayMode.Top; strip.Mode = TabDisplayMode.Side; Pump();
            Assert(Math.Abs(scroll.VerticalOffset - scroll.ScrollableHeight) < 1, "Offset clamps to current extent");
            strip.IsRightPane = true; strip.Mode = TabDisplayMode.Top; strip.Mode = TabDisplayMode.Side; Pump();
            Assert(Math.Abs(strip.Width - 220) < 1 && Math.Abs(scroll.VerticalOffset - 240) < 1, "Independent right width and offset");
            window.Width = 300; Pump();
            Assert(strip.ActualWidth <= dock.ActualWidth * .45 + 1, "Side width leaves file content visible");
            window.Width = 640; Pump();
            for (int i = tabs.Count - 1; i >= 5; i--) tabs.RemoveAt(i);
            Pump();
            Assert(scroll.VerticalOffset <= scroll.ScrollableHeight && double.IsFinite(settings.RightSideTabVerticalOffset), "Removing many tabs clamps the current scroll offset");
            Assert(Math.Abs(settings.RightSideTabVerticalOffset - scroll.VerticalOffset) < 1, "Removing tabs persists the clamped offset");
            strip.Mode = TabDisplayMode.Top; strip.Mode = TabDisplayMode.Side; Pump();
            Assert(list.Items.Count == 5 && ReferenceEquals(list.SelectedItem, owner.SelectedItem), "Mode switching after tab removal keeps selection synchronized");
            list.SelectedItem = tabs[3]; Pump();
            var bitmap = new RenderTargetBitmap((int)dock.ActualWidth, (int)dock.ActualHeight, 96, 96, PixelFormats.Pbgra32);
            bitmap.Render(dock);
            var encoder = new PngBitmapEncoder(); encoder.Frames.Add(BitmapFrame.Create(bitmap));
            using var output = File.Create(Path.Combine(AppContext.BaseDirectory, "side-" + theme + ".png")); encoder.Save(output);
        }
        finally { window.Close(); }
    }

    private static void CheckWiring()
    {
        var source = XDocument.Load(Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "../../../../../FastExplorer/Views/Pages/ExplorerPage.xaml")));
        Assert(source.Descendants().Count(e => e.Name.LocalName == "SideTabStrip") == 3, "Side strip wired in Single, Left and Right panes");
        Assert(source.Descendants().Where(e => e.Name.LocalName == "SideTabStrip").All(e => (string?)e.Attribute("Mode") == "{Binding ViewModel.TabDisplayMode}"), "All panes use the global display mode");
        Assert(source.Descendants().Where(e => e.Name.LocalName == "SideTabStrip").All(e => (string?)e.Attribute("ItemContextMenu") == "{StaticResource TabContextMenu}"), "Existing context menu is shared");
        foreach (var lang in new[] { "ja-JP", "en-US", "de-DE", "es-ES", "fr-FR", "ko-KR", "zh-Hans", "hi-IN" })
        {
            var strings = XDocument.Load(Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, $"../../../../../FastExplorer/Strings/{lang}/Resources.resw")));
            foreach (var key in new[] { "TabDisplay", "TopTabs", "SideTabs", "Tabs", "NewTab", "CloseTab" })
                Assert(strings.Descendants("data").Count(e => (string?)e.Attribute("name") == key) == 1, lang + " string " + key);
        }
    }

    private static void CheckDelayedRestoration(WindowSettingsService service)
    {
        var settings = service.GetSettings();
        settings.LeftSideTabVerticalOffset = 160;
        var tabs = new ObservableCollection<ExplorerTab>();
        var owner = new TabControl { ItemsSource = tabs };
        var strip = new SideTabStrip { Owner = owner, Mode = TabDisplayMode.Side, SettingsService = service };
        var dock = new DockPanel(); DockPanel.SetDock(strip, Dock.Left); dock.Children.Add(strip); dock.Children.Add(owner);
        var window = new Window { Content = dock, Width = 640, Height = 420, Left = -10000, Top = -10000, ShowActivated = false, ShowInTaskbar = false };
        try
        {
            window.Show(); Pump();
            Assert(settings.LeftSideTabVerticalOffset == 160, "Empty startup view does not overwrite the saved offset before tabs restore");
            for (int i = 0; i < 30; i++) tabs.Add(Tab("Restored " + i, service));
            Pump();
            var scroll = Child<ScrollViewer>((ListBox)strip.FindName("TabList"))!;
            Assert(Math.Abs(scroll.VerticalOffset - 160) < 1, "Startup offset restores after asynchronous tab population");
        }
        finally { window.Close(); }
    }

    private static void CheckPage(Application app, WindowSettingsService service)
    {
        var appSource = XDocument.Load(Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "../../../../../FastExplorer/App.xaml")));
        XNamespace x = "http://schemas.microsoft.com/winfx/2006/xaml";
        foreach (var element in appSource.Descendants().Where(e => e.Name.NamespaceName == "clr-namespace:FastExplorer.Helpers.Converter"))
            app.Resources[(string)element.Attribute(x + "Key")!] = Activator.CreateInstance(typeof(ExplorerTab).Assembly.GetType("FastExplorer.Helpers.Converter." + element.Name.LocalName)!)!;
        var vm = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
        var original = Tab("Original", service); original.ViewModel.IsHomePage = false;
        vm.Tabs.Add(original); vm.SelectedTab = original;
        var page = new FastExplorer.Views.Pages.ExplorerPage(vm);
        SetField(page, "_cachedWindowSettingsService", service);
        page.Measure(new Size(1200, 600)); page.Arrange(new Rect(0, 0, 1200, 600)); page.UpdateLayout();
        var strips = Descendants<SideTabStrip>(page).ToArray();
        foreach (var strip in strips) strip.SettingsService = service;
        Assert(strips.Length == 3, "Actual ExplorerPage creates all three side strips");
        var window = new Window { Content = page, Width = 1200, Height = 600, Left = -10000, Top = -10000, ShowActivated = false, ShowInTaskbar = false };
        try
        {
            window.Show(); Pump();
            foreach (var split in new[] { false, true })
            {
                if (vm.IsSplitPaneEnabled != split) vm.ToggleSplitPaneCommand.Execute(null);
                if (vm.SelectedRightPaneTab != null) vm.SelectedRightPaneTab.ViewModel.IsHomePage = false;
                foreach (var mode in new[] { TabDisplayMode.Top, TabDisplayMode.Side })
                {
                    vm.ChangeTabDisplayModeCommand.Execute(mode); Pump();
                    Assert(strips.Count(s => s.IsVisible) == (mode == TabDisplayMode.Top ? 0 : split ? 2 : 1), "Actual ExplorerPage " + mode + (split ? " Split" : " Single"));
                    Assert((split ? vm.SelectedLeftPaneTab : vm.SelectedTab) == original, "Actual page mode preserves selected tab");
                }
            }
            var left = strips.Single(s => s.Owner.Name == "LeftPaneTabControl");
            var right = strips.Single(s => s.Owner.Name == "RightPaneTabControl");
            Assert(!ReferenceEquals(left.Owner.ItemsSource, right.Owner.ItemsSource), "Each side strip uses its own pane collection");
            var rightSelected = vm.SelectedRightPaneTab;
            vm.ActivePane = 0;
            var rightList = (ListBox)right.FindName("TabList");
            rightList.Focus(); Pump();
            Assert(vm.ActivePane == 2, "Keyboard focus on the right side list activates the right pane");
            right.AddCommand.Execute(null); Pump();
            Assert(vm.SelectedRightPaneTab != rightSelected && right.Owner.SelectedItem == vm.SelectedRightPaneTab, "Side plus uses the right-pane new-tab command");
            right.CloseCommand.Execute(vm.SelectedRightPaneTab); Pump();
            Assert(vm.SelectedRightPaneTab == rightSelected, "Side close uses existing close command");
            Invoke(page, "TabDisplayContextMenu_Opened", left.ContextMenu, new RoutedEventArgs());
            var display = left.ContextMenu.Items.OfType<MenuItem>().Single(i => i.Name == "TabDisplayModeMenu");
            var modes = display.Items.OfType<MenuItem>().ToArray();
            Assert(modes[1].IsChecked && !modes[0].IsChecked, "Context menu indicates current mode");
            modes[0].Command.Execute(modes[0].CommandParameter); Pump();
            Assert(vm.TabDisplayMode == TabDisplayMode.Top && strips.All(s => !s.IsVisible), "Side context menu returns both panes to Top");
            vm.ChangeTabDisplayModeCommand.Execute(TabDisplayMode.Side);
            vm.ToggleSplitPaneCommand.Execute(null); Pump();
            Assert(strips.Count(s => s.IsVisible) == 1 && vm.TabDisplayMode == TabDisplayMode.Side, "Actual Side Split to Single stays Side");
            vm.ToggleSplitPaneCommand.Execute(null); Pump();
            Assert(strips.Count(s => s.IsVisible) == 2 && vm.TabDisplayMode == TabDisplayMode.Side, "Actual Side Single to Split stays Side");
            var settingsVm = new SettingsViewModel(service);
            var appearance = new FastExplorer.Views.Pages.SettingsPage.AppearanceSettingsPage(settingsVm);
            appearance.Measure(new Size(800, 600)); appearance.Arrange(new Rect(0, 0, 800, 600)); appearance.UpdateLayout(); Pump();
            var selector = Descendants<ComboBox>(appearance).Single(c => c.Items.OfType<ComboBoxItem>().Any(i => i.Tag is TabDisplayMode));
            Assert(selector.SelectedValue is TabDisplayMode.Side, "Opening Appearance preserves the saved Side mode");
            Invoke(page, "TabDisplayContextMenu_Opened", left.ContextMenu, new RoutedEventArgs());
            var currentModes = left.ContextMenu.Items.OfType<MenuItem>().Single(i => i.Name == "TabDisplayModeMenu").Items.OfType<MenuItem>().ToArray();
            selector.SelectedValue = TabDisplayMode.Top; Pump();
            Assert(vm.TabDisplayMode == TabDisplayMode.Top && strips.All(s => !s.IsVisible), "Appearance selector immediately changes both panes");
            Assert(currentModes[0].IsChecked && !currentModes[1].IsChecked, "An already-open tab menu updates its checkmarks when Appearance changes the mode");
            vm.ChangeTabDisplayModeCommand.Execute(TabDisplayMode.Side); Pump();
            Assert(selector.SelectedValue is TabDisplayMode.Side, "Context menu mode change updates Appearance selector");
            var savedLeftTabs = vm.LeftPaneTabs.ToArray();
            var savedRightTabs = vm.RightPaneTabs.ToArray();
            var savedLeftSelection = vm.SelectedLeftPaneTab;
            var savedRightSelection = vm.SelectedRightPaneTab;
            int modeEvents = 0;
            service.TabDisplayModeChanged += (_, _) => modeEvents++;
            void CheckSynchronized(TabDisplayMode expected)
            {
                Pump();
                Assert(service.GetSettings().TabDisplayMode == expected && vm.TabDisplayMode == expected && settingsVm.TabDisplayMode == expected,
                    "Both setting routes share the latest value");
                Assert(Equals(selector.SelectedValue, expected), "Appearance selector follows the latest operation");
                Assert(strips.Count(s => s.IsVisible) == (expected == TabDisplayMode.Side ? 2 : 0), "Both panes follow the latest setting");
                Assert(currentModes[0].IsChecked == (expected == TabDisplayMode.Top) && currentModes[1].IsChecked == (expected == TabDisplayMode.Side),
                    "Retained menu checkmarks follow the latest operation");
                using var json = JsonDocument.Parse(File.ReadAllText((string)GetField(service, "_settingsFilePath")!),
                    new JsonDocumentOptions { AllowTrailingCommas = true });
                Assert(json.RootElement.GetProperty("TabDisplayMode").GetInt32() == (int)expected, "Latest operation is persisted");
                Assert(vm.LeftPaneTabs.SequenceEqual(savedLeftTabs) && vm.RightPaneTabs.SequenceEqual(savedRightTabs)
                    && vm.SelectedLeftPaneTab == savedLeftSelection && vm.SelectedRightPaneTab == savedRightSelection,
                    "Alternating setting routes preserve pane tabs and selections");
            }
            foreach (var expected in new[] { TabDisplayMode.Top, TabDisplayMode.Side, TabDisplayMode.Top, TabDisplayMode.Side })
            {
                Invoke(currentModes[(int)expected], "OnClick");
                CheckSynchronized(expected);
                int eventsBeforeRepeat = modeEvents;
                Invoke(currentModes[(int)expected], "OnClick");
                CheckSynchronized(expected);
                Assert(modeEvents == eventsBeforeRepeat, "Choosing the already-selected menu mode is idempotent");
                selector.SelectedValue = expected == TabDisplayMode.Top ? TabDisplayMode.Side : TabDisplayMode.Top;
                CheckSynchronized(expected == TabDisplayMode.Top ? TabDisplayMode.Side : TabDisplayMode.Top);
            }
            settingsVm.TabDisplayMode = TabDisplayMode.Side;
            currentModes[0].Command.Execute(currentModes[0].CommandParameter);
            settingsVm.TabDisplayMode = TabDisplayMode.Side;
            CheckSynchronized(TabDisplayMode.Side);
            settingsVm.TabDisplayMode = TabDisplayMode.Top;
            currentModes[1].Command.Execute(currentModes[1].CommandParameter);
            currentModes[0].Command.Execute(currentModes[0].CommandParameter);
            CheckSynchronized(TabDisplayMode.Top);
            Await(settingsVm.OnNavigatedFromAsync());
            CheckSynchronized(TabDisplayMode.Top);
            var reopenedSettings = new SettingsViewModel(service);
            var reopenedAppearance = new FastExplorer.Views.Pages.SettingsPage.AppearanceSettingsPage(reopenedSettings);
            reopenedAppearance.Measure(new Size(800, 600)); reopenedAppearance.Arrange(new Rect(0, 0, 800, 600)); reopenedAppearance.UpdateLayout(); Pump();
            var reopenedSelector = Descendants<ComboBox>(reopenedAppearance).Single(c => c.Items.OfType<ComboBoxItem>().Any(i => i.Tag is TabDisplayMode));
            Assert(reopenedSelector.SelectedValue is TabDisplayMode.Top, "Reopened Appearance reads the latest menu choice");
        }
        finally { window.Close(); }
    }

    private static IEnumerable<T> Descendants<T>(DependencyObject parent) where T : DependencyObject
    {
        for (int i = 0; i < VisualTreeHelper.GetChildrenCount(parent); i++)
        {
            var child = VisualTreeHelper.GetChild(parent, i);
            if (child is T match) yield return match;
            foreach (var nested in Descendants<T>(child)) yield return nested;
        }
    }

    private static void Pump() => Dispatcher.CurrentDispatcher.Invoke(() => { }, DispatcherPriority.SystemIdle);
    private static void WaitForNavigation(ExplorerTab tab, string expectedPath)
    {
        var frame = new DispatcherFrame();
        var timeout = DateTime.UtcNow.AddSeconds(5);
        var timer = new DispatcherTimer(DispatcherPriority.Background) { Interval = TimeSpan.FromMilliseconds(10) };
        timer.Tick += (_, _) =>
        {
            if ((tab.CurrentPath == expectedPath && !(bool)GetField(tab.ViewModel, "_isNavigating")!) || DateTime.UtcNow >= timeout)
                frame.Continue = false;
        };
        timer.Start();
        try { Dispatcher.PushFrame(frame); }
        finally { timer.Stop(); }
    }
    private static void Await(Task task)
    {
        if (!task.IsCompleted)
        {
            var frame = new DispatcherFrame();
            task.GetAwaiter().OnCompleted(() => frame.Continue = false);
            Dispatcher.PushFrame(frame);
        }
        task.GetAwaiter().GetResult();
    }
    private static void Assert(bool condition, string message) { _checks++; if (!condition) throw new Exception(message); }
    private static object? GetField(object target, string name) => target.GetType().GetField(name, BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(target);
    private static void SetField(object target, string name, object value) => target.GetType().GetField(name, BindingFlags.Instance | BindingFlags.NonPublic)!.SetValue(target, value);
    private static void Invoke(object target, string name, params object[] args) => target.GetType().GetMethod(name, BindingFlags.Instance | BindingFlags.NonPublic)!.Invoke(target, args);
    private static T? Child<T>(DependencyObject parent) where T : DependencyObject
    {
        for (int i = 0; i < VisualTreeHelper.GetChildrenCount(parent); i++)
        {
            var child = VisualTreeHelper.GetChild(parent, i);
            if (child is T match) return match;
            if (Child<T>(child) is { } found) return found;
        }
        return null;
    }
}

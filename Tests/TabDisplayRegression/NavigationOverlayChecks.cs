using System.IO;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Threading;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages.SettingsPage;
using Wpf.Ui.Controls;

internal static partial class Program
{
    private static void CheckNavigationOverlay(string theme)
    {
        CheckMainWindowXamlStartup(theme);
        CheckNavigationStartup(theme, false);
        CheckNavigationStartup(theme, true);
        var navigation = new NavigationView { PaneDisplayMode = NavigationViewPaneDisplayMode.Left, IsPaneOpen = false,
            OpenPaneLength = 250, IsGridSplitterEnabled = true };
        var group = new NavigationViewItem { Content = "Group", IsExpanded = false };
        var leaf = new NavigationViewItem { Content = "Leaf" };
        group.MenuItems.Add(leaf); navigation.MenuItems.Add(group);
        var window = new Window { Style = new Style(typeof(Window)), Content = navigation, Width = 800, Height = 600,
            Left = -10000, Top = -10000, ShowActivated = false, ShowInTaskbar = false };
        var type = typeof(ExplorerTab).Assembly.GetType("FastExplorer.Controls.NavigationPaneOverlay")!;
        var overlay = Activator.CreateInstance(type, BindingFlags.Instance | BindingFlags.NonPublic, null,
            new object[] { window, navigation }, null)!;
        bool Temporary() => (bool)type.GetProperty("IsTemporary", BindingFlags.NonPublic | BindingFlags.Instance)!.GetValue(overlay)!;
        try
        {
            window.Show(); Await(Task.Delay(200)); Pump(); window.UpdateLayout();
            var column = (ColumnDefinition)navigation.Template.FindName("PART_PaneColumn", navigation);
            double collapsed = column.ActualWidth;
            Invoke(overlay, "BeginNavigationOverlay", group); Pump(); window.UpdateLayout();
            Assert(Temporary() && navigation.IsPaneOpen && group.IsExpanded, theme + ": child group temporarily expands");
            Assert(Math.Abs(column.ActualWidth - collapsed) < 0.1, theme + ": overlay leaves the collapsed column and content width unchanged");
            leaf.RaiseEvent(new RoutedEventArgs(ButtonBase.ClickEvent)); Pump(); window.UpdateLayout();
            Assert(!Temporary() && !navigation.IsPaneOpen && !group.IsExpanded, "Child click restores collapsed state without permanent expansion");
            Invoke(overlay, "BeginNavigationOverlay", group);
            var source = PresentationSource.FromVisual(window)!;
            bool PressEscape(UIElement target)
            {
                var escape = new KeyEventArgs(Keyboard.PrimaryDevice, source, 0, Key.Escape)
                    { RoutedEvent = Keyboard.PreviewKeyDownEvent };
                target.RaiseEvent(escape);
                return escape.Handled;
            }
            Assert(PressEscape(group) && !Temporary() && !navigation.IsPaneOpen && !group.IsExpanded,
                "Escape ends temporary navigation and restores the group");
            var toggle = (ButtonBase)navigation.Template.FindName("PART_ToggleButton", navigation);
            toggle.RaiseEvent(new RoutedEventArgs(ButtonBase.ClickEvent));
            Assert(navigation.IsPaneOpen && !Temporary(), "Menu toggle opens the regular navigation pane");
            Assert(PressEscape(window) && !navigation.IsPaneOpen, "Escape closes the regular pane even from outside it");
            Assert(!PressEscape(window), "Escape remains available to other controls while navigation is closed");
            Invoke(overlay, "BeginNavigationOverlay", group);
            window.RaiseEvent(new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Left) { RoutedEvent = UIElement.PreviewMouseDownEvent });
            Assert(!Temporary() && !navigation.IsPaneOpen, "Outside click ends temporary navigation");
            Invoke(overlay, "BeginNavigationOverlay", group);
            navigation.IsPaneOpen = false; Pump(); window.UpdateLayout();
            Assert(!Temporary() && Math.Abs(column.ActualWidth - collapsed) < 0.1,
                $"Explicit collapse ends overlay and preserves content width (temporary={Temporary()}, before={collapsed}, after={column.ActualWidth}, width={column.Width})");
            Invoke(overlay, "BeginNavigationOverlay", group);
            Invoke(overlay, "EndNavigationOverlay", true); Await(Task.Delay(200)); Pump(); window.UpdateLayout();
            Assert(!Temporary() && navigation.IsPaneOpen && column.ActualWidth > collapsed, "Explicit expansion returns to normal layout");
            group.MenuItems.Clear();
            navigation.IsPaneOpen = false;
            group.RaiseEvent(new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Left) { RoutedEvent = UIElement.PreviewMouseDownEvent });
            Assert(!Temporary(), "Dynamic removal of children makes an item a normal leaf");
        }
        finally { window.Close(); }

    }

    private static void CheckMainWindowXamlStartup(string theme)
    {
        var vm = (FastExplorer.ViewModels.Windows.MainWindowViewModel)
            System.Runtime.CompilerServices.RuntimeHelpers.GetUninitializedObject(
                typeof(FastExplorer.ViewModels.Windows.MainWindowViewModel));
        SetField(vm, "_menuItems", new System.Collections.ObjectModel.ObservableCollection<object>());
        SetField(vm, "_footerMenuItems", new System.Collections.ObjectModel.ObservableCollection<object>());
        var shared = (WindowSettingsService)FastExplorer.App.Services.GetService(typeof(WindowSettingsService))!;
        var settingsFile = Path.ChangeExtension((string)GetField(shared, "_settingsFilePath")!, "sidebar.json");
        File.WriteAllText(settingsFile, "{}");
        foreach (var (isOpen, toggleEnabled) in new[] { (true, false), (false, true) })
        {
            var settings = new WindowSettingsService(settingsFile);
            settings.GetSettings().IsNavigationPaneOpen = isOpen;
            // Run the production constructor and compiled MainWindow BAML. The
            // control-only tests cannot detect XAML event-delegate failures.
            var window = new FastExplorer.Views.Windows.MainWindow(vm, null!, null!,
                new Wpf.Ui.SnackbarService(), settings);
            // Keep close-time session persistence on this test's isolated service.
            SetField(window, "_cachedExplorerPageViewModel",
                new FastExplorer.ViewModels.Pages.ExplorerPageViewModel(new FileSystemService(), windowSettingsService: settings));
            var navigation = (Wpf.Ui.Controls.NavigationView)window.FindName("RootNavigation");
            Assert(navigation != null && navigation.IsPaneOpen == isOpen,
                $"{theme}: MainWindow BAML loads and restores pane state before Show (open={isOpen})");
            var page = new GeneralSettingsPage(new SettingsViewModel(settings));
            var toggle = (ToggleSwitch)page.FindName("PaneToggleOnEmptySpaceToggle");
            Assert(toggle.IsChecked == toggleEnabled && navigation!.IsPaneToggleOnEmptySpaceEnabled == toggleEnabled,
                $"{theme}: Empty-space clicks default to off and follow the saved preference on startup");
            toggle.SetCurrentValue(ToggleSwitch.IsCheckedProperty, !toggleEnabled);
            Pump();
            Assert(navigation!.IsPaneToggleOnEmptySpaceEnabled == !toggleEnabled && navigation.IsPaneOpen == isOpen,
                $"{theme}: Changing empty-space clicks takes effect immediately without moving the pane");
            Assert(new WindowSettingsService(settingsFile).GetSettings().IsPaneToggleOnEmptySpaceEnabled == !toggleEnabled,
                $"{theme}: The empty-space click preference persists");
            navigation.IsPaneOpen = !isOpen;
            Assert(settings.GetSettings().IsNavigationPaneOpen == !isOpen,
                $"{theme}: MainWindow pane events remain connected after XAML loading");
            // MainWindow.OnClosed shuts down the application. Keep these unshown
            // windows alive until the test application's final shutdown.
        }
    }

    private static void CheckNavigationStartup(string theme, bool isOpen)
    {
        var navigation = new FastExplorer.Controls.StartupNavigationView
        {
            PaneDisplayMode = NavigationViewPaneDisplayMode.Left,
            IsPaneOpen = isOpen, OpenPaneLength = 250, IsGridSplitterEnabled = true,
            TransitionDuration = 350
        };
        var window = new Window { Style = new Style(typeof(Window)), Content = navigation,
            Width = 800, Height = 600, Left = -10000, Top = -10000,
            ShowActivated = false, ShowInTaskbar = false };
        try
        {
            window.Show();
            var pane = (FrameworkElement)navigation.Template.FindName("PaneGrid", navigation);
            var expected = isOpen ? 250 : navigation.CompactPaneLength;
            Assert(Math.Abs(pane.ActualWidth - expected) < 0.1,
                $"{theme}: first layout uses restored pane width (open={isOpen}, width={pane.ActualWidth})");
            var presenter = (NavigationViewContentPresenter)navigation.Template.FindName("PART_NavigationViewContentPresenter", navigation);
            Assert(presenter.TransitionDuration == 0, $"{theme}: startup content bypasses the page transition");
            var firstPage = new Border();
            Assert(navigation.ReplaceContent(firstPage), "First navigation starts");
            Pump();
            Assert(ReferenceEquals(presenter.Content, firstPage) && firstPage.Opacity == 1 &&
                !DependencyPropertyHelper.GetValueSource(firstPage, UIElement.OpacityProperty).IsAnimated,
                $"{theme}: the first page is fully visible on its first layout");
            Assert(presenter.TransitionDuration == 350, $"{theme}: subsequent navigation uses the configured transition duration");
            Await(Task.Delay(50)); Pump(); window.UpdateLayout();
            Assert(Math.Abs(pane.ActualWidth - expected) < 0.1,
                $"{theme}: startup pane stays at restored width during the animation interval");
            navigation.IsPaneOpen = !isOpen;
            Await(Task.Delay(30)); Pump();
            var root = (FrameworkElement)pane.Parent;
            var state = System.Windows.VisualStateManager.GetVisualStateGroups(root)
                .Cast<VisualStateGroup>().Single(g => g.Name == "PaneStates").CurrentState!;
            Assert(state.Storyboard!.GetCurrentState(root) == System.Windows.Media.Animation.ClockState.Active,
                $"{theme}: user pane toggle still animates after startup");
            Await(Task.Delay(200)); Pump(); window.UpdateLayout();
            Assert(Math.Abs(pane.ActualWidth - (isOpen ? navigation.CompactPaneLength : 250)) < 0.1,
                $"{theme}: user pane toggle reaches its final width");
        }
        finally { window.Close(); }
    }
}

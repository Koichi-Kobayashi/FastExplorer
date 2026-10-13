using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Threading;
using FastExplorer.Models;
using Wpf.Ui.Controls;

internal static partial class Program
{
    private static void CheckNavigationOverlay(string theme)
    {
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
            group.RaiseEvent(new KeyEventArgs(Keyboard.PrimaryDevice, source, 0, Key.Escape) { RoutedEvent = Keyboard.PreviewKeyDownEvent });
            Assert(!Temporary() && !navigation.IsPaneOpen, "Escape ends temporary navigation");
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
}

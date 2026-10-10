using System.Windows;
using System.Windows.Controls;
using FastExplorer.Helpers;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;
using Wpf.Ui.Controls;
using MenuItem = System.Windows.Controls.MenuItem;

namespace FastExplorer.Controls;

/// <summary>Application history menu shared by native Top and application Side add buttons.</summary>
public static class ClosedTabMenus
{
    public static readonly DependencyProperty IsEnabledProperty = DependencyProperty.RegisterAttached(
        "IsEnabled", typeof(bool), typeof(ClosedTabMenus), new PropertyMetadata(false, EnabledChanged));
    public static bool GetIsEnabled(DependencyObject obj) => (bool)obj.GetValue(IsEnabledProperty);
    public static void SetIsEnabled(DependencyObject obj, bool value) => obj.SetValue(IsEnabledProperty, value);
    private static readonly object Marker = new();
    private static readonly DependencyProperty AttachedProperty = DependencyProperty.RegisterAttached(
        "Attached", typeof(bool), typeof(ClosedTabMenus));
    private static readonly DependencyProperty UpdaterProperty = DependencyProperty.RegisterAttached(
        "Updater", typeof(EventHandler), typeof(ClosedTabMenus));

    private static void EnabledChanged(DependencyObject obj, DependencyPropertyChangedEventArgs e)
    {
        if (obj is not FrameworkElement element) return;
        if ((bool)e.NewValue)
        {
            element.Loaded += Loaded;
            if (element is TabView)
            {
                EventHandler updater = (_, _) => Attach(element);
                element.SetValue(UpdaterProperty, updater);
                element.LayoutUpdated += updater;
            }
            Attach(element);
        }
        else
        {
            element.Loaded -= Loaded;
            if (element.GetValue(UpdaterProperty) is EventHandler updater) element.LayoutUpdated -= updater;
            element.ClearValue(UpdaterProperty);
        }
    }
    private static void Loaded(object sender, RoutedEventArgs e) => Attach((FrameworkElement)sender);
    private static void Attach(FrameworkElement element)
    {
        var button = element is TabView view
            ? view.Template?.FindName("PART_AddButton", view) as System.Windows.Controls.Button
            : element as System.Windows.Controls.Button;
        if (button == null || (bool)button.GetValue(AttachedProperty)) return;
        button.SetValue(AttachedProperty, true);
        var menu = button.ContextMenu ?? new ContextMenu();
        menu.Opened += (_, _) =>
        {
            var vm = (element.DataContext as ExplorerPage)?.ViewModel ?? element.DataContext as ExplorerPageViewModel;
            if (vm != null) Populate(menu, vm);
        };
        button.ContextMenu = menu;
    }
    internal static void Populate(ContextMenu menu, ExplorerPageViewModel vm)
    {
        foreach (var old in menu.Items.OfType<FrameworkElement>().Where(i => i.Tag == Marker).ToArray()) menu.Items.Remove(old);
        if (menu.Items.Count > 0) menu.Items.Add(new Separator { Tag = Marker });
        menu.Items.Add(new MenuItem { Tag = Marker, Header = LocalizationHelper.GetString("ReopenClosedTab"),
            InputGestureText = "Ctrl+Shift+T", Command = vm.ReopenClosedTabCommand });
        var recent = new MenuItem { Tag = Marker, Header = LocalizationHelper.GetString("RecentlyClosedTabs"), IsEnabled = vm.ClosedTabs.Count > 0 };
        foreach (var entry in vm.ClosedTabs)
            recent.Items.Add(new MenuItem { Header = entry.Title, ToolTip = entry.Path,
                Command = vm.RestoreClosedTabCommand, CommandParameter = entry });
        menu.Items.Add(recent);
        menu.Items.Add(new MenuItem { Tag = Marker, Header = LocalizationHelper.GetString("ClearClosedTabHistory"), Command = vm.ClearClosedTabHistoryCommand });
    }
}

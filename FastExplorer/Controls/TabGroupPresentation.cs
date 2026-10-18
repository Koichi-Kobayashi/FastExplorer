using FastExplorer.Services;
using System.Collections.ObjectModel;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using FastExplorer.Models;
using FastExplorer.Views.Pages;
using Wpf.Ui.Controls;
using MenuItem = System.Windows.Controls.MenuItem;

namespace FastExplorer.Controls;

/// <summary>Routes alternate header gestures to WPF-UI's shared group operations.</summary>
public static class TabGroupPresentation
{
    private const string DragFormat = "FastExplorer.TopTabGroupReorder";
    public static readonly DependencyProperty IsEnabledProperty = DependencyProperty.RegisterAttached(
        "IsEnabled", typeof(bool), typeof(TabGroupPresentation), new PropertyMetadata(false, EnabledChanged));
    public static bool GetIsEnabled(DependencyObject obj) => (bool)obj.GetValue(IsEnabledProperty);
    public static void SetIsEnabled(DependencyObject obj, bool value) => obj.SetValue(IsEnabledProperty, value);

    private sealed class Gesture { public TabGroup? Group; public Point Start; public bool Dragged; public EventHandler? MenuUpdater; }
    private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<TabView, Gesture> Gestures = new();
    private static void EnabledChanged(DependencyObject obj, DependencyPropertyChangedEventArgs e)
    {
        if (obj is not TabView view) return;
        if ((bool)e.NewValue)
        {
            view.PreviewMouseLeftButtonDown += MouseDown; view.PreviewMouseMove += MouseMove; view.PreviewMouseLeftButtonUp += MouseUp;
            var gesture = Gestures.GetOrCreateValue(view);
            gesture.MenuUpdater = (_, _) => UpdateGroupMenus(view);
            view.LayoutUpdated += gesture.MenuUpdater;
        }
        else
        {
            view.PreviewMouseLeftButtonDown -= MouseDown; view.PreviewMouseMove -= MouseMove; view.PreviewMouseLeftButtonUp -= MouseUp;
            if (Gestures.TryGetValue(view, out var gesture)) view.LayoutUpdated -= gesture.MenuUpdater;
            Gestures.Remove(view);
        }
    }

    private static readonly object GroupMenuMarker = new();

    private static void UpdateGroupMenus(TabView view)
    {
        if (view.Template?.FindName("PART_GroupHeaders", view) is not Panel panel) return;
        foreach (var header in panel.Children.OfType<System.Windows.Controls.Button>())
        {
            if (header.Tag is not TabGroup group || header.ContextMenu != null) continue;
            // The standard control honors a header's custom ContextMenu for mouse and keyboard opening.
            var menu = TabGroupMenus.CreateGroupMenu(view, group, header);
            if (menu == null) continue;
            menu.Tag = GroupMenuMarker;
            menu.Opened += (_, _) =>
            {
                // Resolve the current application language and state on every opening.
                var current = TabGroupMenus.CreateGroupMenu(view, group, header);
                menu.Items.Clear();
                if (current == null) { menu.IsOpen = false; return; }
                foreach (var item in current.Items.Cast<object>().ToArray()) { current.Items.Remove(item); menu.Items.Add(item); }
            };
            header.ContextMenu = menu;
        }
    }

    private static void MouseDown(object sender, MouseButtonEventArgs e)
    {
        var view = (TabView)sender;
        var gesture = Gestures.GetOrCreateValue(view);
        gesture.Group = Header(e.OriginalSource as DependencyObject)?.Tag as TabGroup;
        gesture.Start = e.GetPosition(view);
        gesture.Dragged = false;
    }

    private static void MouseMove(object sender, MouseEventArgs e)
    {
        var view = (TabView)sender;
        var gesture = Gestures.GetOrCreateValue(view);
        if (e.LeftButton != MouseButtonState.Pressed) { gesture.Group = null; return; }
        if (gesture.Group == null) return;
        var point = e.GetPosition(view);
        if (Math.Abs(point.X - gesture.Start.X) < SystemParameters.MinimumHorizontalDragDistance &&
            Math.Abs(point.Y - gesture.Start.Y) < SystemParameters.MinimumVerticalDragDistance) return;
        var group = gesture.Group;
        gesture.Group = null;
        gesture.Dragged = true;
        e.Handled = true;
        using var drag = new TabDragData(group, DragFormat);
        try { DragDrop.DoDragDrop(view, drag.Data, DragDropEffects.Move); }
        finally { PaneTabDrop.ClearAll(); }
    }

    private static void MouseUp(object sender, MouseButtonEventArgs e)
    {
        if (Gestures.TryGetValue((TabView)sender, out var gesture) && gesture.Dragged)
        {
            e.Handled = true;
            Header(e.OriginalSource as DependencyObject)?.ReleaseMouseCapture();
            gesture.Dragged = false;
        }
    }

    private static System.Windows.Controls.Button? Header(DependencyObject? source)
    {
        System.Windows.Controls.Button? result = null;
        while (source != null)
        {
            if (source is SideTabStrip) return null;
            if (source is System.Windows.Controls.Button { Tag: TabGroup } header) result = header;
            source = source is Visual ? VisualTreeHelper.GetParent(source) : LogicalTreeHelper.GetParent(source);
        }
        return result;
    }

    private static IEnumerable<FrameworkElement> Headers(DependencyObject root)
    {
        for (int i = 0; i < VisualTreeHelper.GetChildrenCount(root); i++)
        {
            var child = VisualTreeHelper.GetChild(root, i);
            if (child is FrameworkElement element && element.IsVisible &&
                (element is TabViewItem || element is System.Windows.Controls.Button { Tag: TabGroup })) yield return element;
            foreach (var descendant in Headers(child)) yield return descendant;
        }
    }

    internal static bool HandleDrop(TabControl control, DragEventArgs e, ExplorerTab? tab, bool apply)
    {
        if (control is not TabView view || view.ItemsSource is not ObservableCollection<ExplorerTab> tabs) return false;
        var group = TabDragData.GetData(e.Data, DragFormat) as TabGroup;
        if (group == null && (tab == null || view.TabGroups?.Any() != true || !tabs.Contains(tab))) return false;
        // Side gestures are handled by the nested strip.
        if (e.Data.GetDataPresent(SideTabStrip.DragFormat) || e.Data.GetDataPresent(SideTabStrip.GroupDragFormat)) return false;
        var point = e.GetPosition(view);
        var entries = Headers(view).ToArray();
        bool inHeader = entries.Length > 0 && point.Y >= 0 && point.Y <= entries.Max(h => h.TranslatePoint(new Point(0, h.ActualHeight), view).Y);
        var target = inHeader ? entries.OrderBy(h =>
        {
            var bounds = new Rect(h.TranslatePoint(new Point(), view), h.RenderSize);
            return point.X < bounds.Left ? bounds.Left - point.X : point.X > bounds.Right ? point.X - bounds.Right : 0;
        }).FirstOrDefault() : null;
        if (entries.Length > 0 && point.X > entries.Max(h => h.TranslatePoint(new Point(h.ActualWidth, 0), view).X) + 8) target = null;
        var targetGroup = target?.Tag as TabGroup;
        var anchor = target?.DataContext as ExplorerTab;
        targetGroup ??= view.TabGroups?.FirstOrDefault(g => g.Id == anchor?.GroupId);
        bool after = target == null || e.GetPosition(target).X > target.ActualWidth / 2;
        if (target?.Tag is TabGroup) { anchor = null; after = group == null || after; }
        bool valid = inHeader;
        if (group != null)
        {
            bool local = view.TabGroups?.Contains(group) == true;
            var ownerPage = view.DataContext as ExplorerPage;
            bool right = ReferenceEquals(tabs, ownerPage?.ViewModel.RightPaneTabs);
            var source = local ? tabs : right ? ownerPage?.ViewModel.LeftPaneTabs : ownerPage?.ViewModel.RightPaneTabs;
            var members = source?.Where(t => t.GroupId == group.Id).ToArray() ?? [];
            var placement = TabDropPlacement.ForGroup(tabs, members, targetGroup?.Id, anchor, after);
            valid &= members.Length > 0 && (local ? targetGroup != group && view.CanMoveTabGroup(group, null, placement.Anchor, placement.After)
                : ownerPage?.ViewModel.CanMoveTabGroupToPane(group, right, placement.Anchor) == true);
            if (valid && apply)
                valid = local ? view.TryMoveTabGroup(group, null, placement.Anchor, placement.After)
                    : ownerPage!.MoveTabGroupToPane(group, right, placement.Anchor, placement.After);
            if (valid && !apply) PaneTabDrop.ShowPlacement(view, placement, false, false);
            else PaneTabDrop.Clear(view);
        }
        else
        {
            valid &= tab!.GroupId != targetGroup?.Id || anchor == null || TabOrderRules.CanTarget(tab, anchor);
            valid &= valid && (apply ? view.TryMoveTabToGroup(tab!, targetGroup?.Id, anchor, after) : view.CanMoveTabToGroup(tab!, targetGroup?.Id, anchor, after));
        }
        e.Effects = valid ? DragDropEffects.Move : DragDropEffects.None;
        e.Handled = true;
        if (valid && apply && view.DataContext is ExplorerPage page) page.ViewModel.NormalizeTabLocks(tabs);
        return true;
    }

    internal static void AddMenu(ContextMenu menu, ExplorerTab? tab)
    {
        var old = menu.Items.OfType<MenuItem>().FirstOrDefault(item => item.Name == "TabGroupMenu");
        if (old != null) menu.Items.Remove(old);
        if (tab == null || menu.PlacementTarget is not FrameworkElement placement) return;
        TabView? owner = null;
        for (DependencyObject? current = placement; current != null; current = current is Visual ? VisualTreeHelper.GetParent(current) : LogicalTreeHelper.GetParent(current))
        {
            if (current is SideTabStrip strip) { owner = strip.Owner as TabView; break; }
            if (current is TabView view) { owner = view; break; }
        }
        var source = owner == null ? null : TabGroupMenus.CreateTabMenu(owner, tab, placement);
        if (source == null) return;
        var submenu = new MenuItem { Name = "TabGroupMenu", Header = Helpers.LocalizationHelper.GetString("TabGroup", "タブグループ") };
        foreach (var item in source.Items.Cast<object>().ToArray()) { source.Items.Remove(item); submenu.Items.Add(item); }
        menu.Items.Add(submenu);
    }
}

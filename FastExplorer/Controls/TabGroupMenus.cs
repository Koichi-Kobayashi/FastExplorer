using System.Collections.ObjectModel;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Views.Pages;
using Wpf.Ui.Controls;
using Button = Wpf.Ui.Controls.Button;
using MenuItem = System.Windows.Controls.MenuItem;
using TextBox = Wpf.Ui.Controls.TextBox;
using TextBlock = System.Windows.Controls.TextBlock;

namespace FastExplorer.Controls;

/// <summary>Application-owned group menus; all group mutations use the public TabView APIs.</summary>
internal static class TabGroupMenus
{
    private static string Text(string key, string fallback) => LocalizationHelper.GetString(key, fallback);
    private static bool Owns(TabView view, TabGroup group) => view.TabGroups?.Any(g => ReferenceEquals(g, group)) == true;
    private static bool Editable(TabView view) => view.ItemsSource is ObservableCollection<ExplorerTab>;
    private sealed class EditorState { internal int Request; internal Popup? Popup; }
    private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<TabView, EditorState> Editors = new();
    internal static Popup? ActiveEditor(TabView view) => Editors.TryGetValue(view, out var state) ? state.Popup : null;

    internal static ContextMenu? CreateTabMenu(TabView view, ExplorerTab tab, FrameworkElement target)
    {
        if (!view.Items.Contains(tab)) return null;
        var menu = new ContextMenu { PlacementTarget = target };
        menu.Opened += (_, _) => ContextMenuPresentation.Apply(menu, menu.PlacementTarget as FrameworkElement ?? target);
        var host = PresentationHost(view, target);
        Add(menu.Items, Text("TabGroupCreate", "Add to new group…"), Editable(view), item =>
        {
            if (view.TryCreateTabGroup(tab, out var group)) QueueEditor(view, group, host, item);
            else ShowError(target);
        });
        var existing = new MenuItem { Header = Text("TabGroupAssign", "Add to existing group") };
        foreach (var group in view.TabGroups ?? Enumerable.Empty<TabGroup>())
            Add(existing.Items, group.Header, Editable(view) && group.Id != tab.GroupId, () =>
            {
                if (!Owns(view, group) || !view.TryAssignTabToGroup(tab, group.Id)) ShowError(target);
            });
        existing.IsEnabled = existing.Items.OfType<MenuItem>().Any(item => item.IsEnabled);
        menu.Items.Add(existing);
        if (tab.GroupId != null)
            Add(menu.Items, Text("TabGroupRemoveTab", "Remove from group"), Editable(view), () =>
            {
                if (!view.TryAssignTabToGroup(tab, null)) ShowError(target);
            });
        return menu;
    }

    internal static ContextMenu? CreateGroupMenu(TabView view, TabGroup group, FrameworkElement target)
    {
        if (!Owns(view, group)) return null;
        var menu = new ContextMenu { PlacementTarget = target };
        menu.Opened += (_, _) => ContextMenuPresentation.Apply(menu, menu.PlacementTarget as FrameworkElement ?? target);
        var host = PresentationHost(view, target);
        Add(menu.Items, Text("TabGroupEdit", "Edit group name and color…"), !group.IsFrozen, item => QueueEditor(view, group, host, item));
        Add(menu.Items, Text("TabGroupUngroup", "Ungroup tabs"), Editable(view) && !group.IsFrozen, () =>
        {
            if (!view.TryRemoveTabGroup(group)) ShowError(target);
        });
        Add(menu.Items, Text("TabGroupAddTab", "Add new tab to this group"), view.CanAddTabs && Editable(view) && !group.IsFrozen, () =>
        {
            if (!Owns(view, group) || view.ItemsSource is not ObservableCollection<ExplorerTab> tabs) return;
            var before = tabs.ToHashSet();
            // Preserve the application's existing TabAdding event and pane-specific commands.
            view.AddTab();
            view.UpdateLayout();
            if (view.SelectedItem is not ExplorerTab added || before.Contains(added)) return;
            if (!Owns(view, group) || !view.TryMoveTabToGroup(added, group.Id)) { ShowError(target); return; }
            if (!view.TrySetGroupExpanded(group, true)) ShowError(target);
            if (view.DataContext is ExplorerPage page) page.ViewModel.NormalizeTabLocks(tabs);
        });
        return menu;
    }

    private static void Add(ItemCollection items, object title, bool enabled, Action action)
        => Add(items, title, enabled, _ => action());

    private static void Add(ItemCollection items, object title, bool enabled, Action<MenuItem> action)
    {
        var item = new MenuItem { Header = title, IsEnabled = enabled };
        item.Click += (_, e) => { e.Handled = true; action(item); };
        items.Add(item);
    }

    private static FrameworkElement PresentationHost(TabView view, FrameworkElement target)
    {
        for (DependencyObject? current = target; current != null; current = current is Visual ? VisualTreeHelper.GetParent(current) : LogicalTreeHelper.GetParent(current))
            if (current is SideTabStrip strip) return strip;
        return view;
    }

    private static IEnumerable<FrameworkElement> Elements(DependencyObject root)
    {
        for (int i = 0; i < VisualTreeHelper.GetChildrenCount(root); i++)
        {
            var child = VisualTreeHelper.GetChild(root, i);
            if (child is FrameworkElement element) yield return element;
            foreach (var descendant in Elements(child)) yield return descendant;
        }
    }

    private static FrameworkElement EditorAnchor(TabView view, TabGroup group, FrameworkElement host)
    {
        if (host is SideTabStrip { IsLoaded: true })
            return Elements(host).FirstOrDefault(e => e is System.Windows.Controls.Button && e.IsLoaded && e.IsVisible && ReferenceEquals(e.Tag, group)) ?? host;
        if (view.Template?.FindName("PART_GroupHeaders", view) is Panel headers)
            return headers.Children.OfType<FrameworkElement>().FirstOrDefault(e => e.IsLoaded && e.IsVisible && ReferenceEquals(e.Tag, group)) ?? view;
        return view;
    }

    private static void QueueEditor(TabView view, TabGroup group, FrameworkElement host, MenuItem clicked)
    {
        var state = Editors.GetOrCreateValue(view);
        int request = ++state.Request;
        state.Popup?.SetCurrentValue(Popup.IsOpenProperty, false);
        void Schedule()
        {
            // Side refreshes its grouped CollectionView before rendering. A second idle turn also
            // lets generated group containers and their layout settle before resolving the anchor.
            view.Dispatcher.BeginInvoke(DispatcherPriority.ContextIdle, new Action(() =>
            {
                if (state.Request != request || !view.IsLoaded || !Owns(view, group)) return;
                host.UpdateLayout();
                view.Dispatcher.BeginInvoke(DispatcherPriority.ContextIdle, new Action(() =>
                {
                    if (state.Request != request || !view.IsLoaded || !Owns(view, group) || group.IsFrozen) return;
                    var popup = BuildEditor(view, group, EditorAnchor(view, group, host));
                    state.Popup = popup;
                    popup.Closed += (_, _) => { if (ReferenceEquals(state.Popup, popup)) state.Popup = null; };
                    popup.IsOpen = true;
                }));
            }));
        }
        // Menu items are transplanted into submenus/Top menus, so find their actual owner,
        // rather than waiting on the factory's temporary ContextMenu.
        ItemsControl? parent = ItemsControl.ItemsControlFromItemContainer(clicked);
        while (parent is MenuItem) parent = ItemsControl.ItemsControlFromItemContainer(parent);
        if (parent is ContextMenu { IsOpen: true } menu)
        {
            RoutedEventHandler? closed = null;
            closed = (_, _) => { menu.Closed -= closed; Schedule(); };
            menu.Closed += closed;
            menu.IsOpen = false;
        }
        else Schedule();
    }

    internal static Popup BuildEditor(TabView view, TabGroup group, FrameworkElement target)
    {
        var content = new StackPanel { Width = 264 };
        content.Children.Add(new TextBlock { Text = Text("TabGroupName", "Group name"), Margin = new Thickness(0, 0, 0, 6) });
        var name = new TextBox { Name = "GroupName", Text = group.Header };
        content.Children.Add(name);
        Color selectedColor = group.Color;
        var preview = new TabGroupColorPreview(view, group, target);
        var palette = new WrapPanel { Margin = new Thickness(0, 8, 0, 8) };
        var colors = new[] { Colors.DodgerBlue, Colors.MediumSeaGreen, Colors.Goldenrod, Colors.OrangeRed, Colors.MediumPurple, Colors.DeepPink, Colors.Gray, group.Color }.Distinct();
        foreach (var color in colors)
        {
            var swatch = new Button
            {
                Tag = color, Width = 30, Height = 30, Padding = new Thickness(0), Margin = new Thickness(1),
                ToolTip = color.ToString(), BorderThickness = new Thickness(color == selectedColor ? 2 : 1),
                Content = new Border { Width = 16, Height = 16, CornerRadius = new CornerRadius(8), Background = new SolidColorBrush(color) },
            };
            swatch.Click += (_, e) =>
            {
                e.Handled = true;
                selectedColor = color;
                preview.SetColor(color);
                foreach (Button button in palette.Children) button.BorderThickness = new Thickness(Equals(button.Tag, color) ? 2 : 1);
            };
            palette.Children.Add(swatch);
        }
        content.Children.Add(palette);
        var error = new TextBlock { Name = "GroupEditorError", Text = Text("TabGroupUpdateError", "Unable to update this group."), TextWrapping = TextWrapping.Wrap, Visibility = Visibility.Collapsed };
        content.Children.Add(error);
        var actions = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right };
        var apply = new Button { Name = "ApplyGroupChanges", Content = Text("Apply", "適用"), MinWidth = 72 };
        var cancel = new Button { Name = "CancelGroupChanges", Content = Text("Cancel", "キャンセル"), MinWidth = 72, Margin = new Thickness(8, 0, 0, 0) };
        actions.Children.Add(apply); actions.Children.Add(cancel); content.Children.Add(actions);
        var popup = CreatePopup(target, content);
        void Close() { preview.Dispose(); popup.IsOpen = false; }
        void Commit()
        {
            if (Owns(view, group) && view.TryEditTabGroup(group, name.Text, selectedColor)) Close();
            else error.Visibility = Visibility.Visible;
        }
        apply.Click += (_, _) => Commit();
        cancel.Click += (_, _) => Close();
        content.PreviewKeyDown += (_, e) =>
        {
            if (e.Key == Key.Escape) { Close(); e.Handled = true; }
            else if (e.Key == Key.Enter) { Commit(); e.Handled = true; }
        };
        var host = PresentationHost(view, target);
        EventHandler validate = (_, _) =>
        {
            if (!Owns(view, group) || !view.IsLoaded) { Close(); return; }
            if (popup.PlacementTarget is not FrameworkElement { IsLoaded: true })
            {
                popup.PlacementTarget = EditorAnchor(view, group, host);
                preview.Retarget((FrameworkElement)popup.PlacementTarget);
            }
        };
        popup.Opened += (_, _) => { view.LayoutUpdated += validate; name.Focus(); name.SelectAll(); };
        popup.Closed += (_, _) => { view.LayoutUpdated -= validate; preview.Dispose(); };
        return popup;
    }

    private static Popup CreatePopup(FrameworkElement target, UIElement content)
    {
        var border = new Border { Child = content, Padding = new Thickness(12), CornerRadius = new CornerRadius(8), BorderThickness = new Thickness(1) };
        border.SetResourceReference(Border.BackgroundProperty, "SolidBackgroundFillColorBaseBrush");
        border.SetResourceReference(Border.BorderBrushProperty, "ControlStrokeColorDefaultBrush");
        border.SetResourceReference(TextElement.ForegroundProperty, "TextFillColorPrimaryBrush");
        return new Popup { PlacementTarget = target, Placement = PlacementMode.Bottom, Child = border, StaysOpen = false, AllowsTransparency = true };
    }

    private static void ShowError(FrameworkElement target) => CreatePopup(target, new TextBlock { Text = Text("TabGroupUpdateError", "Unable to update this group.") }).IsOpen = true;
}

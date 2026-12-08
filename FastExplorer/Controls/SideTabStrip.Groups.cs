using FastExplorer.Services;
using System.Collections;
using System.Collections.ObjectModel;
using System.Collections.Specialized;
using System.ComponentModel;
using System.Globalization;
using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using FastExplorer.Models;
using Wpf.Ui.Controls;
using Button = System.Windows.Controls.Button;

namespace FastExplorer.Controls;

public partial class SideTabStrip
{
    internal const string GroupDragFormat = "FastExplorer.SideTabGroupReorder";
    private INotifyCollectionChanged? _groupDefinitions;
    private INotifyCollectionChanged? _groupTabsSource;
    private readonly HashSet<ExplorerTab> _groupTabs = new();
    private ListCollectionView? _groupView;
    private DispatcherOperation? _groupRefresh;
    private TabGroup? _dragGroup;
    private Point _groupDragStart;
    private bool _groupDragFinished;

    private void AttachGroups()
    {
        if (Owner is not TabView view) return;
        _groupDefinitions = view.TabGroups as INotifyCollectionChanged;
        if (_groupDefinitions != null) _groupDefinitions.CollectionChanged += Groups_Changed;
        _groupTabsSource = view.ItemsSource as INotifyCollectionChanged;
        if (_groupTabsSource != null) _groupTabsSource.CollectionChanged += GroupTabs_Changed;
        RefreshGroupTabSubscriptions();
        // Prepare sections during Loaded, before the first frame can show raw tab items.
        RefreshGroups();
    }

    private void DetachGroups()
    {
        if (_groupDefinitions != null) _groupDefinitions.CollectionChanged -= Groups_Changed;
        _groupDefinitions = null;
        if (_groupTabsSource != null) _groupTabsSource.CollectionChanged -= GroupTabs_Changed;
        _groupTabsSource = null;
        foreach (var tab in _groupTabs) PropertyChangedEventManager.RemoveHandler(tab, GroupMembership_Changed, nameof(ExplorerTab.GroupId));
        _groupTabs.Clear();
        _groupRefresh?.Abort();
        _groupRefresh = null;
        _dragGroup = null;
    }

    private void Groups_Changed(object? sender, NotifyCollectionChangedEventArgs e) { ClearDropFeedback(); QueueGroupRefresh(); }

    private void GroupTabs_Changed(object? sender, NotifyCollectionChangedEventArgs e)
    {
        ClearDropFeedback();
        RefreshGroupTabSubscriptions();
        // ListCollectionView removes the row from its existing section. Rebuilding the groups
        // also resets the virtualizing panel, which can move the viewport before it is restored.
        if (e.Action != NotifyCollectionChangedAction.Remove && (Owner as TabView)?.TabGroups?.Any() == true)
            QueueGroupRefresh();
    }

    private void GroupMembership_Changed(object? sender, PropertyChangedEventArgs e) { ClearDropFeedback(); QueueGroupRefresh(); }

    private void RefreshGroupTabSubscriptions()
    {
        // The owner binding can be cleared before Unloaded during pane switches.
        var current = (_groupTabsSource as IEnumerable)?.OfType<ExplorerTab>().ToHashSet() ?? new HashSet<ExplorerTab>();
        foreach (var tab in _groupTabs.Except(current).ToArray())
        {
            PropertyChangedEventManager.RemoveHandler(tab, GroupMembership_Changed, nameof(ExplorerTab.GroupId));
            _groupTabs.Remove(tab);
        }
        foreach (var tab in current.Except(_groupTabs))
        {
            PropertyChangedEventManager.AddHandler(tab, GroupMembership_Changed, nameof(ExplorerTab.GroupId));
            _groupTabs.Add(tab);
        }
    }

    private void QueueGroupRefresh()
    {
        if (_groupRefresh?.Status == DispatcherOperationStatus.Pending) return;
        // Batch membership transactions, but finish before layout/render instead of idle.
        _groupRefresh = Dispatcher.BeginInvoke(DispatcherPriority.DataBind, new Action(() =>
        {
            _groupRefresh = null;
            RefreshGroups();
        }));
    }

    private void RefreshGroups()
    {
        if (!IsLoaded || Owner is not TabView view || Owner.ItemsSource is not IList source) return;
        ClearDropFeedback();
        var selected = Owner.SelectedItem;
        bool restoring = _restoring;
        _restoring = true;
        try
        {
            if (view.TabGroups?.Any(g => !string.IsNullOrEmpty(g.Id)) != true)
            {
                _groupView = null;
                TabList.SetCurrentValue(ItemsControl.ItemsSourceProperty, source);
            }
            else
            {
                if (_groupView == null || !ReferenceEquals(_groupView.SourceCollection, source))
                    _groupView = new ListCollectionView(source);
                using (_groupView.DeferRefresh())
                {
                    _groupView.GroupDescriptions.Clear();
                    _groupView.GroupDescriptions.Add(new PropertyGroupDescription(null, new GroupNameConverter(view)));
                    // Refresh memberships in one guarded pass. Live grouping asynchronously
                    // removes/reinserts a selected item and can clear the owner's selection.
                    _groupView.IsLiveGrouping = false;
                }
                TabList.SetCurrentValue(ItemsControl.ItemsSourceProperty, _groupView);
            }
            Owner.SetCurrentValue(TabControl.SelectedItemProperty, selected);
            TabList.SetCurrentValue(ListBox.SelectedItemProperty, selected);
        }
        finally { _restoring = restoring; }
        QueueRestore();
    }

    // View-only sections reference native definitions; each ungrouped tab retains its own slot.
    private sealed class SideGroupSection(TabGroup? group)
    {
        public TabGroup? Group { get; } = group;
    }

    internal static TabGroup? ResolveGroup(TabView? owner, string? groupId) =>
        string.IsNullOrEmpty(groupId) ? null : owner?.TabGroups?.FirstOrDefault(g => g.Id == groupId);

    private sealed class GroupNameConverter(TabView owner) : IValueConverter
    {
        private readonly Dictionary<TabGroup, SideGroupSection> _sections = new();
        private readonly ConditionalWeakTable<ExplorerTab, SideGroupSection> _memberships = new();

        public object Convert(object value, Type targetType, object parameter, CultureInfo culture)
        {
            var tab = (ExplorerTab)value;
            // This is a non-live grouped view. WPF processes Move using the groups it
            // already contains; reading a newly written GroupId here makes it move an
            // item inside a destination group which does not contain that item yet.
            // Keep the view's membership stable until RefreshGroups replaces this
            // converter after the complete native membership/order transaction.
            if (_memberships.TryGetValue(tab, out var membership)) return membership;
            var group = ResolveGroup(owner, tab.GroupId);
            var section = group == null ? new SideGroupSection(null) : GetGroupSection(group);
            _memberships.Add(tab, section);
            return section;
        }

        private SideGroupSection GetGroupSection(TabGroup group)
        {
            if (!_sections.TryGetValue(group, out var section))
                _sections[group] = section = new SideGroupSection(group);
            return section;
        }

        public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture) => Binding.DoNothing;
    }

    private FrameworkElement? FindGroupedKeyboardTarget(ListBoxItem? current, FrameworkElement source, int direction)
    {
        if (_groupView?.Groups is not { } groups ||
            FindAncestor<GroupItem>(source)?.Content is not CollectionViewGroup section ||
            section.Name is not SideGroupSection name)
            return null;

        // グループの表示順と折りたたみ状態から移動先を決め、未生成の行や見出しも扱う。
        if (current?.DataContext is ExplorerTab tab)
        {
            int next = section.Items.IndexOf(tab) + direction;
            if (next >= 0 && next < section.Items.Count && section.Items[next] is ExplorerTab member)
                return RevealTabRow(member);
            if (direction < 0 && name.Group != null) return RevealGroupHeader(section);
        }
        else if (direction > 0 && name.Group?.IsExpanded == true && section.Items[0] is ExplorerTab first)
        {
            return RevealTabRow(first);
        }

        int index = groups.IndexOf(section) + direction;
        if (index < 0 || index >= groups.Count || groups[index] is not CollectionViewGroup neighbor ||
            neighbor.Name is not SideGroupSection neighborName)
            return null;
        if (neighborName.Group is { } group && (direction > 0 || !group.IsExpanded))
            return RevealGroupHeader(neighbor);
        int memberIndex = direction > 0 ? 0 : neighbor.Items.Count - 1;
        return neighbor.Items[memberIndex] is ExplorerTab edge ? RevealTabRow(edge) : null;
    }

    private Button? RevealGroupHeader(CollectionViewGroup section)
    {
        if (TabList.ItemContainerGenerator.ContainerFromItem(section) is not GroupItem)
        {
            // WPF の ScrollIntoView は項目を受け取るため、最初の所属タブから見出しを実体化する。
            TabList.ScrollIntoView(section.Items[0]);
            TabList.UpdateLayout();
        }

        var container = TabList.ItemContainerGenerator.ContainerFromItem(section) as GroupItem;
        return container?.Template?.FindName("GroupHeader", container) as Button;
    }

    private void GroupHeader_Click(object sender, RoutedEventArgs e)
    {
        e.Handled = true;
        if (_groupDragFinished) { _groupDragFinished = false; return; }
        if (sender is FrameworkElement { Tag: TabGroup group } && Owner is TabView view)
        {
            ActivatePane();
            view.TrySetGroupExpanded(group, !group.IsExpanded);
        }
    }

    private void GroupHeader_ContextMenuOpening(object sender, ContextMenuEventArgs e)
    {
        if (sender is FrameworkElement { Tag: TabGroup group } header && Owner is TabView view)
        {
            e.Handled = true;
            ActivatePane();
            var menu = TabGroupMenus.CreateGroupMenu(view, group, header);
            if (menu != null) menu.IsOpen = true;
        }
    }

    private void GroupHeader_MouseDown(object sender, MouseButtonEventArgs e)
    {
        _dragGroup = (sender as FrameworkElement)?.Tag as TabGroup;
        _groupDragStart = e.GetPosition(TabList);
        _groupDragFinished = false;
    }

    private void GroupHeader_MouseMove(object sender, MouseEventArgs e)
    {
        if (e.LeftButton != MouseButtonState.Pressed) { _dragGroup = null; return; }
        if (_dragGroup == null) return;
        var point = e.GetPosition(TabList);
        if (Math.Abs(point.X - _groupDragStart.X) < SystemParameters.MinimumHorizontalDragDistance &&
            Math.Abs(point.Y - _groupDragStart.Y) < SystemParameters.MinimumVerticalDragDistance) return;
        var group = _dragGroup;
        _dragGroup = null;
        using var drag = new TabDragData(group, GroupDragFormat);
        try { DragDrop.DoDragDrop((DependencyObject)sender, drag.Data, DragDropEffects.Move); }
        finally { _groupDragFinished = true; PaneTabDrop.ClearAll(); }
    }

    private (TabGroup? Group, ExplorerTab? Anchor, bool After) GroupDropTarget(DragEventArgs e)
    {
        var point = e.GetPosition(TabList);
        // Empty space below all visible entries is an ungrouped append target.
        var entries = FindChildren<FrameworkElement>(TabList)
            .Where(element => element.IsVisible && (element is ListBoxItem || element is System.Windows.Controls.Button { Tag: TabGroup }))
            .ToArray();
        var target = entries.OrderBy(element =>
        {
            var bounds = new Rect(element.TranslatePoint(new Point(), TabList), element.RenderSize);
            return point.Y < bounds.Top ? bounds.Top - point.Y : point.Y > bounds.Bottom ? point.Y - bounds.Bottom : 0;
        }).FirstOrDefault();
        if (target == null || point.Y > target.TranslatePoint(new Point(0, target.ActualHeight), TabList).Y + 12)
            return (null, null, true);
        if (target.Tag is TabGroup group)
        {
            // The leading edge inserts outside a group, including collapsed groups.
            if (e.GetPosition(target).Y < 4 && Owner.ItemsSource is IEnumerable<ExplorerTab> tabs)
                return (null, tabs.FirstOrDefault(t => t.GroupId == group.Id), false);
            return (group, null, e.GetPosition(target).Y > target.ActualHeight / 2);
        }
        var tab = target.DataContext as ExplorerTab;
        var membership = (Owner as TabView)?.TabGroups?.FirstOrDefault(g => g.Id == tab?.GroupId);
        return (membership, tab, e.GetPosition(target).Y > target.ActualHeight / 2);
    }

    private bool HandleGroupDrop(DragEventArgs e, bool apply)
    {
        if (Owner is not TabView view || Owner.ItemsSource is not ObservableCollection<ExplorerTab> tabs) return false;
        if (e.Data.GetDataPresent(DataFormats.FileDrop) || e.Data.GetDataPresent("FileSystemItem")) return false;
        var point = e.GetPosition(TabList);
        bool append = IsAppendDrop(e);
        bool inside = append || point.X >= 0 && point.X <= TabList.ActualWidth && point.Y >= 0 && point.Y <= TabList.ActualHeight;
        var destination = append ? (Group: (TabGroup?)null, Anchor: (ExplorerTab?)null, After: true) : GroupDropTarget(e);
        if (TabDragData.GetData(e.Data, GroupDragFormat) is TabGroup group)
        {
            bool local = view.TabGroups?.Contains(group) == true;
            bool right = ReferenceEquals(tabs, _pageViewModel?.RightPaneTabs);
            var source = local ? tabs : right ? _pageViewModel?.LeftPaneTabs : _pageViewModel?.RightPaneTabs;
            var members = source?.Where(t => t.GroupId == group.Id).ToArray() ?? [];
            var plan = TabDropPlacement.ForGroup(tabs, members, destination.Group?.Id, destination.Anchor, destination.After);
            bool allowed = inside && members.Length > 0 && (local
                ? destination.Group != group && view.CanMoveTabGroup(group, null, plan.Anchor, plan.After)
                : _pageViewModel?.CanMoveTabGroupToPane(group, right, plan.Anchor) == true);
            if (allowed && apply)
                allowed = local ? view.TryMoveTabGroup(group, null, plan.Anchor, plan.After)
                    : DataContext is Views.Pages.ExplorerPage page && page.MoveTabGroupToPane(group, right, plan.Anchor, plan.After);
            e.Effects = allowed ? DragDropEffects.Move : DragDropEffects.None;
            e.Handled = true;
            if (allowed && apply) NormalizeDropOrder(tabs);
            // The moving block still occupies its old visual slot. For an unchanged
            // order, resolving the next stationary row draws a misleading line below it.
            if (!apply && allowed && (!local || !plan.Order.SequenceEqual(tabs)))
                PaneTabDrop.ShowPlacement(TabList, plan, true, false);
            else ClearDropFeedback();
            return true;
        }
        if (TabDragData.GetData(e.Data, DragFormat) is not ExplorerTab tab) return false;
        bool after = destination.Group != null && destination.Anchor == null || destination.After;
        bool same = tab.GroupId == destination.Group?.Id;
        bool cross = !tabs.Contains(tab);
        bool toRight = ReferenceEquals(tabs, _pageViewModel?.RightPaneTabs);
        var anchor = destination.Anchor;
        // Returning to the source group's name means its first slot. Incoming tabs
        // retain the existing append behavior; lock normalization still applies.
        if (!cross && same && destination.Group != null && anchor == null)
        {
            anchor = tabs.FirstOrDefault(t => t.GroupId == destination.Group.Id);
            after = false;
        }
        var placement = TabDropPlacement.ForTab(tabs, tab, destination.Group?.Id, anchor, after);
        bool valid = inside && (cross
            ? !(tab.IsLocked && destination.Anchor?.IsLocked == false) &&
              _pageViewModel?.CanMoveTabToPane(tab, toRight, placement.GroupId, true, placement.Anchor, placement.After) == true
            : (!same || destination.Anchor == null || TabOrderRules.CanTarget(tab, destination.Anchor)) &&
              (view.TabGroups == null ? true : view.CanMoveTabToGroup(tab, placement.GroupId, placement.Anchor, placement.After)));
        bool moved = valid;
        bool changed = cross || !same || !placement.Order.SequenceEqual(tabs);
        if (valid && apply && (!append || changed))
            moved = cross ? DataContext is Views.Pages.ExplorerPage page && page.MoveTabToPane(tab, toRight, placement.GroupId, true, placement.Anchor, placement.After)
                : view.TabGroups == null ? TabOrderRules.Move(tabs, tab, Array.IndexOf(placement.Order, tab))
                : view.TryMoveTabToGroup(tab, placement.GroupId, placement.Anchor, placement.After);
        e.Effects = moved ? DragDropEffects.Move : DragDropEffects.None;
        e.Handled = true;
        if (moved && apply && (!append || changed)) NormalizeDropOrder(tabs);
        if (moved && !apply) PaneTabDrop.ShowPlacement(TabList, placement, true, placement.GroupId != null);
        else ClearDropFeedback();
        return true;
    }

    private void NormalizeDropOrder(ObservableCollection<ExplorerTab> tabs)
    {
        if (_pageViewModel != null) _pageViewModel.NormalizeTabLocks(tabs);
        else TabOrderRules.NormalizeLocks(tabs);
    }
}

public sealed class SideGroupSelectedConverter : IMultiValueConverter
{
    public object Convert(object[] values, Type targetType, object parameter, CultureInfo culture) =>
        values.Length == 2 && values[0] is string id && id.Length > 0 && Equals(id, values[1]);
    public object[] ConvertBack(object value, Type[] targetTypes, object parameter, CultureInfo culture) => throw new NotSupportedException();
}

public sealed class SideGroupColorConverter : IValueConverter
{
    public object Convert(object value, Type targetType, object parameter, CultureInfo culture) =>
        value is Color color ? new SolidColorBrush(color) : Brushes.Transparent;
    public object ConvertBack(object value, Type targetType, object parameter, CultureInfo culture) => Binding.DoNothing;
}

/// <summary>Resolves the existing pane-owned definition; Color is observed by the nested binding.</summary>
public sealed class SideTabGroupConverter : IMultiValueConverter
{
    public object? Convert(object[] values, Type targetType, object parameter, CultureInfo culture) =>
        values.Length == 2 ? SideTabStrip.ResolveGroup(values[1] as TabView, values[0] as string) : null;
    public object[] ConvertBack(object value, Type[] targetTypes, object parameter, CultureInfo culture) => throw new NotSupportedException();
}

using System.Collections.ObjectModel;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Media;
using FastExplorer.Models;
using FastExplorer.Views.Pages;
using Wpf.Ui.Controls;

namespace FastExplorer.Controls;

/// <summary>Shared pane ownership validation, header geometry and feedback for both tab layouts.</summary>
internal static class PaneTabDrop
{
    internal const string Format = "FastExplorer.PaneTabMove";
    private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<FrameworkElement, Feedback> Indicators = new();

    public static bool Handle(ExplorerPage page, TabControl owner, FrameworkElement surface,
        DragEventArgs e, ExplorerTab? tab, bool vertical, bool apply, bool append = false)
    {
        if (tab == null || !page.ViewModel.IsSplitPaneEnabled ||
            owner.ItemsSource is not ObservableCollection<ExplorerTab> tabs || tabs.Contains(tab)) return false;
        bool right = ReferenceEquals(tabs, page.ViewModel.RightPaneTabs);
        var point = e.GetPosition(surface);
        var entries = Entries(surface, vertical).ToArray();
        bool inSurface = append || point.X >= 0 && point.X <= surface.ActualWidth && point.Y >= 0 && point.Y <= surface.ActualHeight;
        if (!vertical) inSurface &= point.Y <= (entries.Length == 0 ? Math.Min(40, surface.ActualHeight)
            : entries.Max(h => h.TranslatePoint(new Point(0, h.ActualHeight), surface).Y));
        double coordinate = vertical ? point.Y : point.X;
        double Start(FrameworkElement h) { var p = h.TranslatePoint(new Point(), surface); return vertical ? p.Y : p.X; }
        double End(FrameworkElement h) => Start(h) + (vertical ? h.ActualHeight : h.ActualWidth);
        var target = entries.OrderBy(h => coordinate < Start(h) ? Start(h) - coordinate : coordinate > End(h) ? coordinate - End(h) : 0).FirstOrDefault();
        if (target != null && coordinate > entries.Max(End) + 8) target = null;
        if (append) target = null;
        var anchor = target?.DataContext as ExplorerTab;
        var group = target?.Tag as TabGroup ?? (owner as TabView)?.TabGroups?.FirstOrDefault(g => g.Id == anchor?.GroupId);
        bool after = target == null || coordinate > (Start(target) + End(target)) / 2;
        if (target?.Tag is TabGroup) { anchor = null; after = true; }
        if (!tab.IsLocked && anchor?.IsLocked == true)
        {
            // Match Top's existing transfer rule: normal tabs enter the normal section.
            anchor = tabs.FirstOrDefault(t => t.GroupId == group?.Id && !t.IsLocked);
            after = anchor == null;
            anchor ??= tabs.LastOrDefault(t => t.GroupId == group?.Id);
        }
        var placement = TabDropPlacement.ForTab(tabs, tab, group?.Id, anchor, after);
        bool valid = inSurface && !(tab.IsLocked && anchor?.IsLocked == false) &&
            page.ViewModel.CanMoveTabToPane(tab, right, placement.GroupId, true, placement.Anchor, placement.After);
        e.Handled = true;
        e.Effects = valid ? DragDropEffects.Move : DragDropEffects.None;
        if (apply)
        {
            Clear(surface);
            if (valid && !page.MoveTabToPane(tab, right, placement.GroupId, true, placement.Anchor, placement.After)) e.Effects = DragDropEffects.None;
        }
        else if (valid) ShowPlacement(surface, placement, vertical, group != null);
        else Clear(surface);
        return true;
    }

    internal static IEnumerable<FrameworkElement> Entries(DependencyObject root, bool vertical)
    {
        for (int i = 0; i < VisualTreeHelper.GetChildrenCount(root); i++)
        {
            var child = VisualTreeHelper.GetChild(root, i);
            if (child is FrameworkElement element && element.IsVisible &&
                ((vertical ? element is ListBoxItem : element is TabItem) ||
                element is System.Windows.Controls.Button { Tag: TabGroup }))
                yield return (FrameworkElement)child;
            foreach (var descendant in Entries(child, vertical)) yield return descendant;
        }
    }

    internal static void ShowAppend(FrameworkElement surface, double top)
    {
        Show(surface, null, false, true, true, false);
        if (Indicators.TryGetValue(surface, out var indicator))
        {
            indicator.AppendTop = top;
            indicator.InvalidateVisual();
        }
    }

    public static void Clear(FrameworkElement surface)
    {
        if (Indicators.TryGetValue(surface, out var indicator))
        {
            indicator.Layer.Remove(indicator);
            Indicators.Remove(surface);
            surface.Unloaded -= Surface_Unloaded;
        }
    }

    private static void Surface_Unloaded(object sender, RoutedEventArgs e) => Clear((FrameworkElement)sender);

    public static void ClearAll()
    {
        foreach (var surface in Indicators.Select(pair => pair.Key).ToArray()) Clear(surface);
    }

    internal static void ShowPlacement(FrameworkElement surface, TabDropPlacement placement, bool vertical, bool grouped)
    {
        var entries = Entries(surface, vertical).ToArray();
        int index = Array.FindIndex(placement.Order, t => placement.Moving.Contains(t));
        var others = placement.Order.Where(t => !placement.Moving.Contains(t)).ToArray();
        int before = placement.Order.Take(index).Count(t => !placement.Moving.Contains(t));
        FrameworkElement? Visual(ExplorerTab tab) => entries.FirstOrDefault(e => ReferenceEquals(e.DataContext, tab));
        FrameworkElement? Header(ExplorerTab tab) => entries.FirstOrDefault(e => e.Tag is TabGroup g && g.Id == tab.GroupId);
        // At the start of a group's locked/normal region, include the moving tab's
        // current visual too. Excluding it shifts an unchanged first slot to the
        // next row (or to an unrelated boundary when it is the only member).
        if (grouped && placement.Moving is [var moving] &&
            !placement.Order.Take(index).Any(t => t.GroupId == placement.GroupId && t.IsLocked == moving.IsLocked) &&
            entries.FirstOrDefault(e => e.DataContext is ExplorerTab t && t.GroupId == placement.GroupId && t.IsLocked == moving.IsLocked) is { } first)
        {
            Show(surface, first, false, vertical, true, true);
            return;
        }
        FrameworkElement? target = null;
        bool after = false;
        // グループ末尾は次のグループ外タブの上端ではなく、末尾メンバーの下端に描く。
        // ドラッグ中のタブが間に残っていると、次のタブ基準では一行分ずれてしまう。
        if (grouped && placement.GroupId != null &&
            (before == others.Length || others[before].GroupId != placement.GroupId))
        {
            var previous = others.Take(before).LastOrDefault(tab => tab.GroupId == placement.GroupId);
            target = previous == null ? null : Visual(previous) ?? Header(previous);
            target ??= entries.FirstOrDefault(entry => entry.Tag is TabGroup group && group.Id == placement.GroupId);
            Show(surface, target, true, vertical, true, true);
            return;
        }
        if (before < others.Length)
        {
            var next = others[before];
            target = Visual(next) ?? Header(next);
            if (!grouped && next.GroupId != null) target = Header(next) ?? target;
        }
        if (target == null && before > 0)
        {
            var previous = others[before - 1];
            target = Visual(previous) ?? Header(previous);
            after = true;
        }
        if (grouped && (target == null || target.Tag is TabGroup))
        {
            target = entries.FirstOrDefault(e => e.Tag is TabGroup g && g.Id == placement.GroupId) ?? target;
            after = true;
        }
        Show(surface, target, after, vertical, true, grouped);
    }

    private static void Show(FrameworkElement surface, FrameworkElement? target, bool after, bool vertical, bool valid, bool grouped)
    {
        Clear(surface);
        if (!valid) return;
        if (AdornerLayer.GetAdornerLayer(surface) is not { } layer) return;
        var bounds = target == null ? new Rect(0, 0, surface.ActualWidth, surface.ActualHeight)
            : new Rect(target.TranslatePoint(new Point(), surface), target.RenderSize);
        var brush = surface.TryFindResource("SystemAccentColorPrimaryBrush") as Brush ?? SystemColors.HighlightBrush;
        var indicator = new Feedback(surface, bounds, after, vertical, brush, grouped, valid, layer) { IsHitTestVisible = false };
        Indicators.Add(surface, indicator);
        surface.Unloaded += Surface_Unloaded;
        layer.Add(indicator);
    }

    private sealed class Feedback(FrameworkElement surface, Rect bounds, bool after, bool vertical, Brush brush, bool grouped, bool valid, AdornerLayer layer) : Adorner(surface)
    {
        internal AdornerLayer Layer => layer;
        internal Rect Bounds => bounds;
        internal bool After => after;
        internal double? AppendTop { get; set; }
        protected override void OnRender(DrawingContext dc)
        {
            IsHitTestVisible = false;
            var pen = new Pen(brush, 2) { DashStyle = valid ? DashStyles.Solid : DashStyles.Dash };
            if (vertical) { double y = AppendTop ?? (after ? bounds.Bottom : bounds.Top); dc.DrawLine(pen, new Point(grouped ? Math.Max(16, bounds.Left) : 4, y), new Point(surface.ActualWidth - 4, y)); }
            else { double x = after ? bounds.Right : bounds.Left; dc.DrawLine(pen, new Point(x, bounds.Top), new Point(x, bounds.Bottom)); }
        }
    }
}

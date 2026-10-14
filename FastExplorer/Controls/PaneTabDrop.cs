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
        DragEventArgs e, ExplorerTab? tab, bool vertical, bool apply)
    {
        if (tab == null || !page.ViewModel.IsSplitPaneEnabled ||
            owner.ItemsSource is not ObservableCollection<ExplorerTab> tabs || tabs.Contains(tab)) return false;
        bool right = ReferenceEquals(tabs, page.ViewModel.RightPaneTabs);
        var point = e.GetPosition(surface);
        var entries = Entries(surface, vertical).ToArray();
        bool inSurface = point.X >= 0 && point.X <= surface.ActualWidth && point.Y >= 0 && point.Y <= surface.ActualHeight;
        if (!vertical) inSurface &= point.Y <= (entries.Length == 0 ? Math.Min(40, surface.ActualHeight)
            : entries.Max(h => h.TranslatePoint(new Point(0, h.ActualHeight), surface).Y));
        double coordinate = vertical ? point.Y : point.X;
        double Start(FrameworkElement h) { var p = h.TranslatePoint(new Point(), surface); return vertical ? p.Y : p.X; }
        double End(FrameworkElement h) => Start(h) + (vertical ? h.ActualHeight : h.ActualWidth);
        var target = entries.OrderBy(h => coordinate < Start(h) ? Start(h) - coordinate : coordinate > End(h) ? coordinate - End(h) : 0).FirstOrDefault();
        if (target != null && coordinate > entries.Max(End) + 8) target = null;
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
        bool valid = inSurface && page.ViewModel.CanMoveTabToPane(tab, right, group?.Id, true, anchor);
        e.Handled = true;
        e.Effects = valid ? DragDropEffects.Move : DragDropEffects.None;
        if (apply)
        {
            Clear(surface);
            if (valid && !page.MoveTabToPane(tab, right, group?.Id, true, anchor, after)) e.Effects = DragDropEffects.None;
        }
        else Show(surface, target, after, vertical, valid, group != null);
        return true;
    }

    private static IEnumerable<FrameworkElement> Entries(DependencyObject root, bool vertical)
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

    public static void Clear(FrameworkElement surface)
    {
        if (Indicators.TryGetValue(surface, out var indicator))
        {
            AdornerLayer.GetAdornerLayer(surface)?.Remove(indicator);
            Indicators.Remove(surface);
        }
    }

    public static void ClearAll()
    {
        foreach (var surface in Indicators.Select(pair => pair.Key).ToArray()) Clear(surface);
    }

    private static void Show(FrameworkElement surface, FrameworkElement? target, bool after, bool vertical, bool valid, bool grouped)
    {
        Clear(surface);
        if (AdornerLayer.GetAdornerLayer(surface) is not { } layer) return;
        var bounds = target == null ? new Rect(0, 0, surface.ActualWidth, surface.ActualHeight)
            : new Rect(target.TranslatePoint(new Point(), surface), target.RenderSize);
        var brush = surface.TryFindResource(valid ? "TextFillColorPrimaryBrush" : "TextFillColorDisabledBrush") as Brush ?? Brushes.Gray;
        var indicator = new Feedback(surface, bounds, after, vertical, brush, grouped, valid) { IsHitTestVisible = false };
        Indicators.Add(surface, indicator);
        layer.Add(indicator);
    }

    private sealed class Feedback(FrameworkElement surface, Rect bounds, bool after, bool vertical, Brush brush, bool grouped, bool valid) : Adorner(surface)
    {
        protected override void OnRender(DrawingContext dc)
        {
            IsHitTestVisible = false;
            var pen = new Pen(brush, 2) { DashStyle = valid ? DashStyles.Solid : DashStyles.Dash };
            if (grouped) dc.DrawRectangle(null, pen, bounds);
            else if (vertical) { double y = after ? bounds.Bottom : bounds.Top; dc.DrawLine(pen, new Point(bounds.Left, y), new Point(bounds.Right, y)); }
            else { double x = after ? bounds.Right : bounds.Left; dc.DrawLine(pen, new Point(x, bounds.Top), new Point(x, bounds.Bottom)); }
        }
    }
}

using System.Collections.ObjectModel;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using FastExplorer.Controls;
using FastExplorer.Models;
using FastExplorer.Services;
using Wpf.Ui.Controls;
using Button = System.Windows.Controls.Button;

internal static partial class Program
{
    private static void CheckSideGroupDragFeedback(WindowSettingsService service, string theme)
    {
        foreach (bool expanded in new[] { true, false })
        {
            var before = Tab("Before group", service); var member = Tab("Member", service); var after = Tab("After group", service);
            var group = new TabGroup { Id = "feedback", Header = "Group", IsExpanded = expanded };
            member.GroupId = group.Id;
            var tabs = new ObservableCollection<ExplorerTab> { before, member, after };
            var owner = new TabView { ItemsSource = tabs, SelectedItem = before, TabGroups = new ObservableCollection<TabGroup> { group } };
            var style = new Style(typeof(TabViewItem));
            style.Setters.Add(new Setter(TabViewItem.GroupIdProperty, new Binding(nameof(ExplorerTab.GroupId)) { Mode = BindingMode.TwoWay }));
            owner.ItemContainerStyle = style;
            var strip = new SideTabStrip { Owner = owner, Mode = TabDisplayMode.Side, SettingsService = service };
            var panel = new DockPanel(); DockPanel.SetDock(strip, Dock.Left); panel.Children.Add(strip); panel.Children.Add(owner);
            var window = new Window { Content = panel, Width = 700, Height = 500, Left = -10000, Top = -10000, ShowActivated = false, ShowInTaskbar = false };
            try
            {
                window.Show(); Pump();
                var list = (ListBox)strip.FindName("TabList");
                var row = (FrameworkElement)list.ItemContainerGenerator.ContainerFromItem(before);
                var constructor = typeof(DragEventArgs).GetConstructors(BindingFlags.Instance | BindingFlags.NonPublic | BindingFlags.Public).Single(c => c.GetParameters().Length == 5);
                DragEventArgs Args(FrameworkElement target, double y)
                {
                    var e = (DragEventArgs)constructor.Invoke([new DataObject("FastExplorer.SideTabGroupReorder", group), DragDropKeyStates.None, DragDropEffects.Move, list, target.TranslatePoint(new Point(30, y), list)]);
                    e.RoutedEvent = UIElement.PreviewDragOverEvent;
                    return e;
                }
                Adorner? Feedback() => AdornerLayer.GetAdornerLayer(list)?.GetAdorners(list)?.SingleOrDefault(a => a.GetType().Name == "Feedback");
                // Starting upwards reaches the lower half of the preceding row first.
                // This requests the unchanged order; its line used to jump below the group.
                var unchanged = Args(row, row.ActualHeight - 2);
                Invoke(strip, "Tabs_DragOver", list, unchanged);
                Assert(unchanged.Handled && Feedback() == null && tabs.SequenceEqual(new[] { before, member, after }),
                    theme + expanded + ": upward group drag has no misleading line at unchanged position");
                var upward = Args(row, 2);
                Invoke(strip, "Tabs_DragOver", list, upward);
                var feedback = Feedback();
                Assert(upward.Effects == DragDropEffects.Move && feedback != null,
                    theme + expanded + ": upward group drag shows its real destination");
                var bounds = (Rect)feedback!.GetType().GetProperty("Bounds", BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(feedback)!;
                bool lineAfter = (bool)feedback.GetType().GetProperty("After", BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(feedback)!;
                Assert(Math.Abs((lineAfter ? bounds.Bottom : bounds.Top) - row.TranslatePoint(new Point(), list).Y) < 1,
                    theme + expanded + ": upward insertion line is above preceding row");
                // Returning across the midpoint must also remove an already visible line.
                Invoke(strip, "Tabs_DragOver", list, unchanged);
                Assert(Feedback() == null, theme + expanded + ": returning to unchanged position clears feedback");
                var header = Descendants<Button>(list).Single(button => button.IsVisible && ReferenceEquals(button.Tag, group));
                Invoke(strip, "Tabs_DragOver", list, Args(header, header.ActualHeight / 2));
                Assert(Feedback() == null, theme + expanded + ": dragging over source group has no feedback");
                upward.RoutedEvent = UIElement.PreviewDropEvent;
                Invoke(strip, "Tabs_Drop", list, upward); Pump();
                Assert(tabs.SequenceEqual(new[] { member, before, after }) && member.GroupId == group.Id && group.IsExpanded == expanded && ReferenceEquals(owner.SelectedItem, before),
                    theme + expanded + ": upward drop matches line and preserves membership, expansion and selection");
            }
            finally { window.Close(); Pump(); }
        }
    }
}

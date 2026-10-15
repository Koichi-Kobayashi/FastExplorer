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
    private static void CheckSameGroupHeaderDrop(WindowSettingsService service, string theme)
    {
        foreach (var sample in new (int Count, int Moving, int Locked, bool Expanded)[] { (3, 2, 0, true), (3, 0, 0, true), (3, 1, 0, true), (3, 1, 1, true), (1, 0, 0, true), (3, 2, 1, true), (3, 1, 2, true), (3, 2, 0, false) })
        {
            var members = Enumerable.Range(0, sample.Count).Select(i => { var tab = Tab("Header fixture " + i, service); tab.GroupId = "header-group"; tab.IsLocked = i < sample.Locked; return tab; }).ToArray();
            var before = Tab("Before", service); var after = Tab("After", service);
            var tabs = new ObservableCollection<ExplorerTab>(new[] { before }.Concat(members).Append(after));
            var moving = members[sample.Moving]; var selected = members[0];
            var group = new TabGroup { Id = "header-group", Header = "Group", IsExpanded = sample.Expanded };
            var owner = new TabView { ItemsSource = tabs, SelectedItem = selected, TabGroups = new ObservableCollection<TabGroup> { group } };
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
                var header = Descendants<Button>(list).Single(button => button.IsVisible && ReferenceEquals(button.Tag, group));
                var regionFirst = members.First(tab => tab.IsLocked == moving.IsLocked);
                var firstRow = (FrameworkElement)list.ItemContainerGenerator.ContainerFromItem(regionFirst);
                var expectedY = sample.Expanded ? firstRow.TranslatePoint(new Point(), list).Y : header.TranslatePoint(new Point(0, header.ActualHeight), list).Y;
                var constructor = typeof(DragEventArgs).GetConstructors(BindingFlags.Instance | BindingFlags.NonPublic | BindingFlags.Public).Single(c => c.GetParameters().Length == 5);
                var point = header.TranslatePoint(new Point(30, header.ActualHeight / 2), list);
                var e = (DragEventArgs)constructor.Invoke([new DataObject("FastExplorer.SideTabReorder", moving), DragDropKeyStates.None, DragDropEffects.Move, list, point]);
                for (int hover = 0; hover < 3; hover++)
                {
                    if (sample.Expanded)
                    {
                        var row = (FrameworkElement)list.ItemContainerGenerator.ContainerFromItem(members.Last());
                        var fromRow = (DragEventArgs)constructor.Invoke([e.Data, DragDropKeyStates.None, DragDropEffects.Move, list, row.TranslatePoint(new Point(30, row.ActualHeight * .75), list)]);
                        fromRow.RoutedEvent = UIElement.PreviewDragOverEvent;
                        Invoke(strip, "Tabs_DragOver", list, fromRow);
                    }
                    e.RoutedEvent = UIElement.PreviewDragOverEvent;
                    Invoke(strip, "Tabs_DragOver", list, e);
                    Assert(e.Effects == DragDropEffects.Move && tabs.SequenceEqual(new[] { before }.Concat(members).Append(after)), theme + sample + ": own header hover does not mutate order");
                    var feedback = AdornerLayer.GetAdornerLayer(list)?.GetAdorners(list)?.SingleOrDefault(a => a.GetType().Name == "Feedback");
                    Assert(feedback != null, theme + sample + ": own header shows destination");
                    var bounds = (Rect)feedback!.GetType().GetProperty("Bounds", BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(feedback)!;
                    bool lineAfter = (bool)feedback.GetType().GetProperty("After", BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(feedback)!;
                    Assert(Math.Abs((lineAfter ? bounds.Bottom : bounds.Top) - expectedY) < 1, theme + sample + ": own header keeps line at first eligible member, not source row");
                }
                var expected = members.Where(tab => tab != moving).ToList();
                expected.Insert(moving.IsLocked ? 0 : expected.Count(tab => tab.IsLocked), moving);
                e.RoutedEvent = UIElement.PreviewDropEvent;
                Invoke(strip, "Tabs_Drop", list, e); Pump();
                Assert(tabs.SequenceEqual(new[] { before }.Concat(expected).Append(after)) && moving.GroupId == group.Id && group.IsExpanded == sample.Expanded && ReferenceEquals(owner.SelectedItem, selected),
                    theme + sample + ": header drop matches preview and preserves membership, expansion and selection");
                Assert(AdornerLayer.GetAdornerLayer(list)?.GetAdorners(list)?.Any(a => a.GetType().Name == "Feedback") != true, theme + sample + ": drop removes feedback");
            }
            finally { window.Close(); Pump(); }
        }
    }
}

using System.Collections.ObjectModel;
using System.Reflection;
using System.Runtime.ExceptionServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using FastExplorer.Controls;
using FastExplorer.Models;
using FastExplorer.Services;
using Wpf.Ui.Controls;
using Button = System.Windows.Controls.Button;

internal static partial class Program
{
    private static void CheckGroupDropMembershipMove(Application app, WindowSettingsService service, string theme)
    {
        // The original tests changed membership without changing the source index.
        // Each fixture here requires both changes in the same native drop transaction.
        var cases = new (string Name, string?[] Groups, int Moving, int Anchor, bool Header, bool Collapsed, bool Locked)[]
        {
            ("ungrouped to first member", ["a", "a", "a", null, null], 4, 0, false, false, false),
            ("ungrouped to middle member", ["a", "a", "a", null, null], 4, 1, false, false, false),
            ("ungrouped to header", [null, null, "a", "a", "a"], 0, 2, true, false, false),
            ("ungrouped to collapsed header", [null, null, "a", "a", "a"], 0, 2, true, true, false),
            ("locked to header", [null, null, "a", "a", "a"], 0, 2, true, false, true),
            ("between groups backward", ["a", "a", null, "b", "b"], 4, 0, false, false, false),
            ("between groups forward", ["a", "a", null, "b", "b"], 0, 3, false, false, false),
            ("leave group", ["a", "a", "a", null, null], 0, 4, false, false, false),
        };
        foreach (var sample in cases)
        {
            var tabs = new ObservableCollection<ExplorerTab>(sample.Groups.Select((id, i) =>
            {
                var tab = Tab("Membership fixture " + i, service); tab.GroupId = id; return tab;
            }));
            var original = tabs.ToArray();
            var moving = tabs[sample.Moving]; var anchor = tabs[sample.Anchor];
            moving.IsLocked = sample.Locked;
            var groups = new ObservableCollection<TabGroup>(new[] { "a", "b" }.Select(id => new TabGroup { Id = id, Header = id, IsExpanded = !sample.Collapsed }));
            var owner = new TabView { ItemsSource = tabs, SelectedItem = original[2], CanReorderTabs = false, TabGroups = groups };
            var style = new Style(typeof(TabViewItem));
            style.Setters.Add(new Setter(TabViewItem.GroupIdProperty, new Binding(nameof(ExplorerTab.GroupId)) { Mode = BindingMode.TwoWay }));
            owner.ItemContainerStyle = style;
            var strip = new SideTabStrip { Owner = owner, Mode = TabDisplayMode.Side, SettingsService = service };
            var panel = new DockPanel(); DockPanel.SetDock(strip, Dock.Left); panel.Children.Add(strip); panel.Children.Add(owner);
            var window = new Window { Content = panel, Width = 700, Height = 600, Left = -10000, Top = -10000, ShowActivated = false, ShowInTaskbar = false };
            int rangeExceptions = 0;
            EventHandler<FirstChanceExceptionEventArgs> capture = (_, e) =>
            {
                if (e.Exception is ArgumentOutOfRangeException)
                {
                    rangeExceptions++;
                    Console.WriteLine(theme + ": " + sample.Name + " FIRST CHANCE thread=" + Environment.CurrentManagedThreadId + "\n" + e.Exception);
                }
            };
            try
            {
                window.Show(); Pump();
                AppDomain.CurrentDomain.FirstChanceException += capture;
                var list = (ListBox)strip.FindName("TabList");
                var destinationId = anchor.GroupId;
                var row = sample.Header
                    ? Descendants<Button>(list).Single(h => h.IsVisible && h.Tag is TabGroup g && g.Id == destinationId)
                    : (FrameworkElement)list.ItemContainerGenerator.ContainerFromItem(anchor);
                var point = row.TranslatePoint(new Point(30, sample.Header ? row.ActualHeight / 2 : 5), list);
                var constructor = typeof(DragEventArgs).GetConstructors(BindingFlags.Instance | BindingFlags.NonPublic | BindingFlags.Public).Single(c => c.GetParameters().Length == 5);
                var e = (DragEventArgs)constructor.Invoke([new DataObject("FastExplorer.SideTabReorder", moving), DragDropKeyStates.None, DragDropEffects.Move, list, point]);
                e.RoutedEvent = UIElement.PreviewDragOverEvent;
                Invoke(strip, "Tabs_DragOver", list, e);
                Assert(e.Effects == DragDropEffects.Move, theme + ": " + sample.Name + " preflight accepted");
                e.RoutedEvent = UIElement.PreviewDropEvent;
                Invoke(strip, "Tabs_Drop", list, e); Pump();
                Assert(e.Effects == DragDropEffects.Move && moving.GroupId == destinationId && tabs.IndexOf(moving) != sample.Moving,
                    theme + ": " + sample.Name + " changes membership and index");
                Assert(list.Items.Cast<ExplorerTab>().ToHashSet().SetEquals(original) && list.Items.Count == original.Length && tabs.Distinct().Count() == original.Length,
                    theme + ": " + sample.Name + " preserves every tab instance");
                Assert(ReferenceEquals(owner.SelectedItem, original[2]) && moving.IsLocked == sample.Locked,
                    theme + ": " + sample.Name + " preserves selection and lock");
                Assert(((ListCollectionView)list.ItemsSource).Groups!.Cast<CollectionViewGroup>().All(section =>
                    section.Items.Cast<ExplorerTab>().All(tab => tab.GroupId == (section.Name.GetType().GetProperty("Group")!.GetValue(section.Name) as TabGroup)?.Id)),
                    theme + ": " + sample.Name + " refreshes displayed membership");
                // Top and other callers share the source while the Side view remains bound.
                // Two moves without a dispatcher pump must keep that view consistent too.
                groups[0].IsExpanded = true; groups[1].IsExpanded = true; Pump();
                Assert(owner.TryMoveTabToGroup(moving, "b") && owner.TryMoveTabToGroup(moving, null),
                    theme + ": " + sample.Name + " consecutive native API moves accepted");
                Pump();
                Assert(moving.GroupId == null && list.Items.Count == original.Length && rangeExceptions == 0,
                    theme + ": " + sample.Name + " no first-chance range exception");
            }
            finally { AppDomain.CurrentDomain.FirstChanceException -= capture; window.Close(); Pump(); }
        }
    }
}

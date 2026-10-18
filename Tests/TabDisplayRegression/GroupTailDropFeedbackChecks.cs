using System.Collections.ObjectModel;
using System.IO;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using FastExplorer.Controls;
using FastExplorer.Models;
using FastExplorer.Services;
using Wpf.Ui.Controls;
using Button = System.Windows.Controls.Button;

internal static partial class Program
{
    private static void CheckGroupTailDropFeedback(WindowSettingsService service, string theme)
    {
        foreach (var sample in new (int Count, bool AlreadyGrouped, bool FollowingGroup, bool Expanded, bool AtEnd)[] {
            (1, false, false, true, false), (2, false, false, true, false),
            (1, true, false, true, false), (2, false, true, true, false),
            (2, false, false, false, false), (2, false, false, true, true)
        })
        {
            var group = new TabGroup { Id = "tail-group", Header = "New group 4", IsExpanded = sample.Expanded };
            var members = Enumerable.Range(0, sample.Count).Select(index => {
                var tab = Tab(index == 0 ? "ホーム" : "グループ内のタブ", service); tab.GroupId = group.Id; return tab;
            }).ToArray();
            var moving = Tab("ScreenCapture", service);
            if (sample.AlreadyGrouped) moving.GroupId = group.Id;
            var following = Tab("repos", service);
            var groups = new ObservableCollection<TabGroup> { group };
            if (sample.FollowingGroup) { following.GroupId = "following-group"; groups.Add(new TabGroup { Id = following.GroupId, Header = "次のグループ" }); }
            var tabs = new ObservableCollection<ExplorerTab>(members.Append(moving).Concat(sample.AtEnd ? [] : new[] { following }));
            var owner = new TabView { ItemsSource = tabs, SelectedItem = members[0], TabGroups = groups };
            var style = new Style(typeof(TabViewItem));
            style.Setters.Add(new Setter(TabViewItem.GroupIdProperty, new Binding(nameof(ExplorerTab.GroupId)) { Mode = BindingMode.TwoWay }));
            owner.ItemContainerStyle = style;
            var strip = new SideTabStrip { Owner = owner, Mode = TabDisplayMode.Side, SettingsService = service };
            var panel = new DockPanel(); DockPanel.SetDock(strip, Dock.Left); panel.Children.Add(strip); panel.Children.Add(owner);
            var window = new Window { Content = panel, Width = 700, Height = 500, Left = -10000, Top = -10000, ShowActivated = false, ShowInTaskbar = false };
            window.SetResourceReference(Window.BackgroundProperty, "ApplicationBackgroundBrush");
            try
            {
                window.Show(); Pump();
                var list = (ListBox)strip.FindName("TabList");
                var header = Descendants<Button>(list).Single(button => button.IsVisible && ReferenceEquals(button.Tag, group));
                var target = sample.Expanded ? (FrameworkElement)list.ItemContainerGenerator.ContainerFromItem(members[^1]) : header;
                double expected = target.TranslatePoint(new Point(0, target.ActualHeight), list).Y;
                var point = target.TranslatePoint(new Point(30, target.ActualHeight * .75), list);
                var constructor = typeof(DragEventArgs).GetConstructors(BindingFlags.Instance | BindingFlags.NonPublic | BindingFlags.Public).Single(c => c.GetParameters().Length == 5);
                DragEventArgs Args(RoutedEvent routed)
                {
                    var args = (DragEventArgs)constructor.Invoke([new DataObject("FastExplorer.SideTabReorder", moving), DragDropKeyStates.None, DragDropEffects.Move, list, point]);
                    args.RoutedEvent = routed; return args;
                }
                var before = tabs.ToArray();
                var over = Args(UIElement.PreviewDragOverEvent);
                Invoke(strip, "Tabs_DragOver", list, over);
                Assert(over.Effects == DragDropEffects.Move && tabs.SequenceEqual(before), "グループ末尾へのホバーで順序を変更しない");
                var feedback = AdornerLayer.GetAdornerLayer(list)!.GetAdorners(list)!.Single(adorner => adorner.GetType().Name == "Feedback");
                var bounds = (Rect)feedback.GetType().GetProperty("Bounds", BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(feedback)!;
                bool after = (bool)feedback.GetType().GetProperty("After", BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(feedback)!;
                Assert(Math.Abs((after ? bounds.Bottom : bounds.Top) - expected) < 1,
                    theme + sample + ": グループ末尾の線を最後の固定メンバー直下に表示する（ドラッグ元や次のグループの下にずらさない）");
                string? preview = Environment.GetEnvironmentVariable("FASTEXPLORER_TAB_DROP_PREVIEW_DIR");
                if (preview != null && sample == (1, false, false, true, false))
                {
                    Directory.CreateDirectory(preview);
                    var bitmap = new RenderTargetBitmap((int)window.ActualWidth, (int)window.ActualHeight, 96, 96, PixelFormats.Pbgra32);
                    bitmap.Render(window);
                    var encoder = new PngBitmapEncoder();
                    var origin = strip.TranslatePoint(new Point(), window);
                    encoder.Frames.Add(BitmapFrame.Create(new CroppedBitmap(bitmap,
                        new Int32Rect((int)origin.X, (int)origin.Y, (int)strip.ActualWidth, (int)strip.ActualHeight))));
                    using var output = File.Create(Path.Combine(preview, "group-tail-" + theme + ".png")); encoder.Save(output);
                }
                Invoke(strip, "Tabs_Drop", list, Args(UIElement.PreviewDropEvent)); Pump();
                Assert(moving.GroupId == group.Id && tabs.IndexOf(moving) == tabs.IndexOf(members[^1]) + 1,
                    "実際のドロップ位置をグループ末尾の挿入線と一致させる");
                Assert(sample.AtEnd || tabs.IndexOf(following) > tabs.IndexOf(moving), "次のグループやグループ外タブを後ろに保つ");
                Assert(AdornerLayer.GetAdornerLayer(list)?.GetAdorners(list)?.Any(adorner => adorner.GetType().Name == "Feedback") != true,
                    "ドロップ完了後は挿入線を消す");
            }
            finally { window.Close(); Pump(); }
        }
    }
}

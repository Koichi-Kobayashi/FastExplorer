using System.Collections.ObjectModel;
using System.Diagnostics;
using System.Windows;
using System.Windows.Controls;
using FastExplorer.Controls;
using FastExplorer.Models;
using FastExplorer.Services;
using Wpf.Ui.Controls;
using Window = System.Windows.Window;

internal static partial class Program
{
    private static void CheckSideTabVirtualization(WindowSettingsService service, bool baseline, bool legacyScrollTemplate)
    {
        var settings = service.GetSettings();
        foreach (var grouped in new[] { false, true })
        {
            var layoutTimes = new List<double>();
            var allocations = new List<long>();
            var scrollTimes = new List<double>();
            var jumpTimes = new List<double>();
            for (int run = 0; run < 4; run++)
            {
                var tabs = new ObservableCollection<ExplorerTab>(Enumerable.Range(0, 400)
                    .Select(i => Tab($"Folder {i:000} with a long side tab title", service)));
                var groups = new ObservableCollection<TabGroup>();
                if (grouped)
                {
                    for (int i = 0; i < 20; i++)
                        groups.Add(new TabGroup { Id = $"group-{i}", Header = $"Group {i}", IsExpanded = true });
                    for (int i = 0; i < tabs.Count; i++)
                        tabs[i].GroupId = groups[i / 20].Id;
                }
                var owner = new TabView { ItemsSource = tabs, TabGroups = groups, SelectedItem = tabs[0] };
                var strip = new SideTabStrip { Owner = owner, Mode = TabDisplayMode.Side, SettingsService = service };
                if (legacyScrollTemplate)
                {
                    // 同じ実行ファイルで旧 WPF UI テンプレートと性能を比較する。
                    var list = (ListBox)strip.FindName("TabList");
                    var style = new Style(typeof(PassiveScrollViewer), (Style)strip.FindResource(typeof(ScrollViewer)));
                    style.Setters.Add(new Setter(FrameworkElement.MarginProperty, new Thickness(0, 0, 0, 16)));
                    list.Resources[typeof(PassiveScrollViewer)] = style;
                }
                settings.LeftSideTabVerticalOffset = 0;
                var window = new Window
                {
                    Content = strip, Width = 220, Height = 460, Left = -10000, Top = -10000,
                    ShowActivated = false, ShowInTaskbar = false
                };
                try
                {
                    var start = Stopwatch.GetTimestamp();
                    long allocated = GC.GetAllocatedBytesForCurrentThread();
                    window.Show();
                    Pump();
                    double layout = Stopwatch.GetElapsedTime(start).TotalMilliseconds;
                    long bytes = GC.GetAllocatedBytesForCurrentThread() - allocated;
                    var list = (ListBox)strip.FindName("TabList");
                    var scroll = Child<ScrollViewer>(list)!;
                    if (run == 0)
                        Assert(scroll is PassiveScrollViewer &&
                            scroll.Template.TargetType == (legacyScrollTemplate ? typeof(ScrollViewer) : typeof(PassiveScrollViewer)),
                            "The performance run exercises the requested WPF UI scroll template");
                    int initialRows = Descendants<ListBoxItem>(list).Count();
                    if (!baseline)
                    {
                        Assert(initialRows > 0 && initialRows < tabs.Count / 3,
                            $"Side tabs bound the realized rows at startup: grouped={grouped}, realized={initialRows}");
                        Assert(ReferenceEquals(list.SelectedItem, tabs[0]), "Initial selection survives side tab realization");
                    }

                    start = Stopwatch.GetTimestamp();
                    for (int i = 1; i <= 24; i++)
                    {
                        scroll.ScrollToVerticalOffset(i * 16);
                        Pump();
                    }
                    double scrolling = Stopwatch.GetElapsedTime(start).TotalMilliseconds;
                    start = Stopwatch.GetTimestamp();
                    scroll.ScrollToBottom();
                    Pump();
                    double jump = Stopwatch.GetElapsedTime(start).TotalMilliseconds;
                    var last = list.ItemContainerGenerator.ContainerFromItem(tabs[^1]) as ListBoxItem;
                    double bottom = last?.TranslatePoint(new Point(0, last.ActualHeight), scroll).Y ?? double.PositiveInfinity;
                    if (!baseline)
                    {
                        Assert(last is { IsVisible: true } && bottom <= scroll.ViewportHeight + 1,
                            $"The last side tab is visible after scrolling: grouped={grouped}, rowBottom={bottom}, viewport={scroll.ViewportHeight}");
                        Assert(ReferenceEquals(list.SelectedItem, tabs[0]), "Scrolling does not change the selected tab");
                        Assert(Math.Abs(settings.LeftSideTabVerticalOffset - scroll.VerticalOffset) < 1,
                            "Pixel offset persists after virtualized scrolling");
                    }
                    if (run > 0)
                    {
                        layoutTimes.Add(layout);
                        allocations.Add(bytes);
                        scrollTimes.Add(scrolling);
                        jumpTimes.Add(jump);
                        Console.WriteLine($"SIDE grouped={grouped} rows={initialRows} layout={layout:F1}ms " +
                            $"allocated={bytes / 1024}KiB scroll24={scrolling:F1}ms jump={jump:F1}ms");
                    }
                }
                finally { window.Close(); Pump(); }
            }
            Console.WriteLine($"SIDE MEDIAN grouped={grouped} layout={layoutTimes.Order().ElementAt(1):F1}ms " +
                $"allocated={allocations.Order().ElementAt(1) / 1024}KiB scroll24={scrollTimes.Order().ElementAt(1):F1}ms jump={jumpTimes.Order().ElementAt(1):F1}ms");
        }
    }
}

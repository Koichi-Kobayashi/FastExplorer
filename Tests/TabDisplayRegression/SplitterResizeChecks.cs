using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Documents;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;

internal static partial class Program
{
    private static void CheckSplitterResize(WindowSettingsService service)
    {
        foreach (var placement in new[] { TabDisplayMode.Top, TabDisplayMode.Side })
        foreach (int width in new[] { 1475, 1476 })
        {
            var vm = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service) { TabDisplayMode = placement };
            var tab = Tab("splitter", service); vm.Tabs.Add(tab); vm.SelectedTab = tab;
            vm.ToggleSplitPaneCommand.Execute(null);
            var page = new ExplorerPage(vm); SetField(page, "_cachedWindowSettingsService", service);
            var host = new Grid { Width = width, Height = 700 };
            host.Children.Add(page);
            var window = new Window { Content = new AdornerDecorator { Child = host }, Width = 1600, Height = 800,
                Left = -10000, Top = -10000, ShowInTaskbar = false };
            try
            {
                window.Show(); Await(Task.Delay(100)); Pump();
                var grid = (Grid)page.FindName("SplitPaneGrid");
                var splitter = (GridSplitter)page.FindName("SplitPaneGridSplitter");
                Assert(splitter.ShowsPreview, "Production central splitter uses the standard preview");
                double total = grid.ColumnDefinitions.Sum(c => c.ActualWidth);
                Assert(Math.Abs(total - grid.ActualWidth) < 0.1, "Splitter columns fill their available width");
                // Model the real GUI trace: resizing child content changes its
                // available width by 1px before the next pointer event. This is
                // a routed WPF regression test, separate from real mouse QA.
                foreach (bool preview in new[] { false, true })
                {
                    host.Width = width;
                    grid.ColumnDefinitions[0].Width = new GridLength(1, GridUnitType.Star);
                    grid.ColumnDefinitions[2].Width = new GridLength(1, GridUnitType.Star);
                    splitter.ShowsPreview = preview; window.UpdateLayout(); Pump(); splitter.Focus();
                    var original = grid.ColumnDefinitions[0].Width;
                    double before = grid.ColumnDefinitions[0].ActualWidth;
                    splitter.RaiseEvent(new DragStartedEventArgs(0, 0) { RoutedEvent = Thumb.DragStartedEvent });
                    splitter.RaiseEvent(new DragDeltaEventArgs(7, 0) { RoutedEvent = Thumb.DragDeltaEvent });
                    window.UpdateLayout(); Pump();
                    if (grid.ColumnDefinitions[0].Width != original)
                    {
                        host.Width = width - 1;
                        window.UpdateLayout(); Pump();
                    }
                    splitter.RaiseEvent(new DragDeltaEventArgs(30, 0) { RoutedEvent = Thumb.DragDeltaEvent });
                    window.UpdateLayout(); Pump();
                    if (preview)
                        Assert(grid.ColumnDefinitions[0].Width == original, "Preview defers pane layout until release");
                    splitter.RaiseEvent(new DragCompletedEventArgs(30, 0, false) { RoutedEvent = Thumb.DragCompletedEvent });
                    window.UpdateLayout(); Pump();
                    if (preview)
                        Assert(grid.ColumnDefinitions[0].ActualWidth > before + 20, "Release commits the drag after the next pointer event");
                    else
                        Assert(grid.ColumnDefinitions[0].Width == original, "Live resize reproduces WPF cancellation after the 1px change");
                }
                Console.WriteLine($"Splitter resize: {placement}, width={width}");
            }
            finally { window.Close(); }
        }
    }
}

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
                Assert(splitter is FastExplorer.Controls.LivePaneGridSplitter && !splitter.ShowsPreview, "Central splitter uses stable native live resize");
                Assert(grid.ColumnDefinitions[1].ActualWidth == 0, "The resize target overlays the pane edges without exposing the window background");
                CheckSplitterHitArea(page, splitter);
                if (placement == TabDisplayMode.Side)
                {
                    var sideThumbs = Descendants<Thumb>(grid).Where(thumb => thumb.Name == "WidthResizeThumb" && thumb.IsVisible).ToArray();
                    Assert(sideThumbs.Length == 2, "Both side-tab strips expose a resize thumb");
                    foreach (var thumb in sideThumbs) CheckSplitterHitArea(page, thumb);
                }
                double total = grid.ColumnDefinitions.Sum(c => c.ActualWidth);
                Assert(Math.Abs(total - grid.ActualWidth) < 0.1, "Splitter columns fill their available width");
                var left = grid.ColumnDefinitions[0];
                var right = grid.ColumnDefinitions[2];
                void Start()
                {
                    splitter.Focus();
                    splitter.RaiseEvent(new DragStartedEventArgs(0, 0) { RoutedEvent = Thumb.DragStartedEvent });
                }
                void Move(double delta)
                {
                    splitter.RaiseEvent(new DragDeltaEventArgs(delta, 0) { RoutedEvent = Thumb.DragDeltaEvent });
                    window.UpdateLayout(); Pump();
                }
                void End(bool cancel = false)
                {
                    splitter.RaiseEvent(new DragCompletedEventArgs(0, 0, cancel) { RoutedEvent = Thumb.DragCompletedEvent });
                    window.UpdateLayout(); Pump();
                }
                foreach (int direction in new[] { 1, -1 })
                {
                    double before = left.ActualWidth;
                    Start(); Move(7 * direction);
                    Assert(direction * (left.ActualWidth - before) > 4, "Panes move before the mouse is released");
                    // Reproduce the measured 1px change between pointer events.
                    host.Width -= 1; window.UpdateLayout(); Pump();
                    Move(30 * direction);
                    Assert(direction * (left.ActualWidth - before) > 25, "Live drag continues after the available width changes by 1px");
                    End();
                    Assert(left.Width.IsStar && right.Width.IsStar, "Release restores proportional pane sizing");
                }
                double ratio = left.ActualWidth / (left.ActualWidth + right.ActualWidth);
                host.Width += 100; window.UpdateLayout(); Pump();
                Assert(Math.Abs(left.ActualWidth / (left.ActualWidth + right.ActualWidth) - ratio) < 0.005,
                    "Window resizing retains the chosen split ratio");
                var originalLeft = left.Width; var originalRight = right.Width;
                Start(); Move(40); End(cancel: true);
                Assert(left.Width == originalLeft && right.Width == originalRight, "Canceled drag restores the original split ratio");
                Start(); Move(40);
                splitter.RaiseEvent(new System.Windows.Input.KeyEventArgs(System.Windows.Input.Keyboard.PrimaryDevice,
                    PresentationSource.FromVisual(window)!, 0, System.Windows.Input.Key.Escape) { RoutedEvent = System.Windows.Input.Keyboard.KeyDownEvent });
                End();
                Assert(left.Width == originalLeft && right.Width == originalRight, "Escape restores the original split ratio");
                right.MinWidth = 200;
                Start(); Move(10000); End();
                Assert(right.ActualWidth >= 199 && left.Width.IsStar && double.IsPositiveInfinity(left.MaxWidth),
                    "Right pane minimum is retained and temporary constraints are removed");
                Console.WriteLine($"Splitter resize: {placement}, width={width}");
            }
            finally { window.Close(); }
        }
    }

    private static void CheckSplitterHitArea(ExplorerPage page, Thumb thumb)
    {
        var line = (Border)thumb.Template.FindName("DividerLine", thumb);
        Assert(thumb.ActualWidth == 4 && line.Width == 1, "The thin divider retains the four-unit resize target");
        foreach (double x in new[] { 0.25, thumb.ActualWidth / 2, thumb.ActualWidth - 0.25 })
        {
            var point = thumb.TranslatePoint(new Point(x, thumb.ActualHeight / 2), page);
            Assert(HitsControl(page.InputHitTest(point) as DependencyObject, thumb),
                $"The divider responds across its full width (x={x})");
        }
    }
}

using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Runtime.ExceptionServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Interop;
using System.Windows.Markup;
using System.Windows.Media;
using System.Windows.Threading;
using System.Xml.Linq;
using FastExplorer;

internal static partial class Program
{
    [STAThread]
    private static void Main()
    {
        CheckStoreUpdate();
        CheckFolderFirstSorting();
        CheckBoundaryNavigation();
        var trace = new StringWriter();
        var listener = new TextWriterTraceListener(trace);
        PresentationTraceSources.DataBindingSource.Listeners.Add(listener);
        PresentationTraceSources.DataBindingSource.Switch.Level = SourceLevels.Warning;
        try
        {
            var document = XDocument.Load(Path.Combine(AppContext.BaseDirectory, "ExplorerPage.source.xaml"));
            XNamespace wpf = "http://schemas.microsoft.com/winfx/2006/xaml/presentation";
            var grids = document.Descendants(wpf + "DataGrid").ToArray();
            Assert(grids.Length == 2, "Both single-pane and split-pane grids must be tested.");
            foreach (var grid in grids)
            {
                CheckSelectionStyles(document, grid, wpf);
            }
            CheckHorizontalScrolling(grids);
            CheckSortingUpdates();
            listener.Flush();
            Assert(string.IsNullOrWhiteSpace(trace.ToString()), "Unexpected binding diagnostics: " + trace);
            Console.WriteLine("PASS: both selection styles, setting changes, column reordering, recycling, detach/reattach; no binding warnings.");
        }
        finally
        {
            PresentationTraceSources.DataBindingSource.Listeners.Remove(listener);
            listener.Dispose();
        }
    }

    private static void CheckHorizontalScrolling(XElement[] sourceGrids)
    {
        var app = new Application { ShutdownMode = ShutdownMode.OnExplicitShutdown };
        var offsetKey = (DependencyPropertyKey)typeof(DataGrid).GetField("CellsPanelHorizontalOffsetPropertyKey",
            System.Reflection.BindingFlags.Static | System.Reflection.BindingFlags.NonPublic)!.GetValue(null)!;
        foreach (var theme in new[] { "Light", "Dark" })
        {
            app.Resources.MergedDictionaries.Clear();
            app.Resources.MergedDictionaries.Add((ResourceDictionary)XamlReader.Parse("<ui:ThemesDictionary xmlns:ui=\"clr-namespace:Wpf.Ui.Markup;assembly=Wpf.Ui\" Theme=\"" + theme + "\" />"));
            app.Resources.MergedDictionaries.Add((ResourceDictionary)XamlReader.Parse("<ui:ControlsDictionary xmlns:ui=\"clr-namespace:Wpf.Ui.Markup;assembly=Wpf.Ui\" />"));
            foreach (var sourceGrid in sourceGrids)
            {
                Assert((string?)sourceGrid.Attribute("Template") == "{StaticResource FileDataGridTemplate}", "Both file grids must use the protected scroll template.");
                var grid = new DataGrid { AutoGenerateColumns = false, CanUserAddRows = false, RowHeaderWidth = 0,
                    EnableColumnVirtualization = bool.Parse((string?)sourceGrid.Attribute("EnableColumnVirtualization") ?? "False"),
                    EnableRowVirtualization = bool.Parse((string?)sourceGrid.Attribute("EnableRowVirtualization") ?? "True"),
                    HeadersVisibility = DataGridHeadersVisibility.Column, UseLayoutRounding = true,
                    ItemsSource = Enumerable.Range(0, 10).Select(i => new { Name = $"Item {i}" }).ToArray() };
                if (sourceGrid.Attribute("Template") != null)
                {
                    var resources = (ResourceDictionary)Application.LoadComponent(new Uri("/FastExplorer;component/Controls/FileDataGridTemplate.xaml", UriKind.Relative));
                    grid.Template = (ControlTemplate)resources["FileDataGridTemplate"];
                }
                grid.Columns.Add(new DataGridTextColumn { Binding = new System.Windows.Data.Binding("Name"), Width = 400 });
                grid.Columns.Add(new DataGridTextColumn { Binding = new System.Windows.Data.Binding("Name"), Width = 400 });
                using var host = new HwndSource(new HwndSourceParameters("Horizontal scroll regression")
                    { Width = 430, Height = 240, WindowStyle = unchecked((int)0x80000000) });
                host.RootVisual = grid;
                foreach (var scale in new[] { 1d, 1.25d, 1.35d, 1.5d, 1.75d, 2d })
                {
                    grid.LayoutTransform = new ScaleTransform(scale, scale);
                    grid.Measure(new Size(430, 240)); grid.Arrange(new Rect(0, 0, 430, 240)); grid.UpdateLayout(); Pump();
                    var viewer = Children<ScrollViewer>(grid).First();
                    Assert(viewer.ScrollableWidth > 0, "Horizontal scrolling must be available.");
                    foreach (var offset in new[] { 0d, 10.111111111111d, 80.277777777777d, viewer.ScrollableWidth, 20.166666666667d, 0d })
                    {
                        viewer.ScrollToHorizontalOffset(offset); Pump(); grid.UpdateLayout(); Pump();
                        Assert(Math.Abs(viewer.HorizontalOffset - offset) < 1, "Horizontal scroll did not reach the requested offset.");
                    }
                    var bar = (System.Windows.Controls.Primitives.ScrollBar)viewer.Template.FindName("PART_HorizontalScrollBar", viewer);
                    var track = (System.Windows.Controls.Primitives.Track)bar.Template.FindName("PART_Track", bar);
                    track.Thumb.RaiseEvent(new System.Windows.Controls.Primitives.DragStartedEventArgs(0, 0)
                        { RoutedEvent = System.Windows.Controls.Primitives.Thumb.DragStartedEvent });
                    track.Thumb.RaiseEvent(new System.Windows.Controls.Primitives.DragDeltaEventArgs(20, 0)
                        { RoutedEvent = System.Windows.Controls.Primitives.Thumb.DragDeltaEvent });
                    track.Thumb.RaiseEvent(new System.Windows.Controls.Primitives.DragCompletedEventArgs(20, 0, false)
                        { RoutedEvent = System.Windows.Controls.Primitives.Thumb.DragCompletedEvent });
                    Pump();
                    Assert(viewer.HorizontalOffset > 0, "Dragging the horizontal thumb must scroll the file list.");
                    track.Thumb.RaiseEvent(new System.Windows.Controls.Primitives.DragStartedEventArgs(0, 0)
                        { RoutedEvent = System.Windows.Controls.Primitives.Thumb.DragStartedEvent });
                    track.Thumb.RaiseEvent(new System.Windows.Controls.Primitives.DragDeltaEventArgs(-20, 0)
                        { RoutedEvent = System.Windows.Controls.Primitives.Thumb.DragDeltaEvent });
                    track.Thumb.RaiseEvent(new System.Windows.Controls.Primitives.DragCompletedEventArgs(-20, 0, false)
                        { RoutedEvent = System.Windows.Controls.Primitives.Thumb.DragCompletedEvent });
                    Pump();
                    Assert(viewer.HorizontalOffset < 1, "Dragging the thumb back must return to the left edge.");
                    // 添付ログと同じ負数を、WPFの実際の読み取り専用DPへ与えて幅バインディングを検証する。
                    var corner = Children<Button>(grid).Single(button => System.Windows.Data.BindingOperations.GetBinding(button, FrameworkElement.WidthProperty)?.Path?.Path == "CellsPanelHorizontalOffset");
                    foreach (var offset in new[] { 28d, -.11111111111111249, -.48148148148149517, 0d })
                    {
                        grid.SetValue(offsetKey, offset);
                        System.Windows.Data.BindingOperations.GetBindingExpression(corner, FrameworkElement.WidthProperty)!.UpdateTarget();
                        Assert((double)grid.GetValue(offsetKey.DependencyProperty) == offset, "Test did not set the header offset.");
                        Assert(corner.Width == Math.Max(0, offset), $"Header spacer width must clamp negative offsets and retain positive widths: offset={offset}, width={corner.Width}.");
                    }
                }
                host.RootVisual = null; Pump();
            }
        }
        Console.WriteLine("PASS: both grids, Light/Dark, six layout scales, horizontal thumb dragging, fractional scrolling and negative header offsets.");
    }

    private static void CheckStoreUpdate()
    {
        var exceptions = new List<string>();
        EventHandler<FirstChanceExceptionEventArgs> handler = (_, e) => exceptions.Add(e.Exception.ToString());
        AppDomain.CurrentDomain.FirstChanceException += handler;
        StoreAutoUpdater.UpdateCheckStatus status;
        try
        {
            status = StoreAutoUpdater.CheckForUpdatesAsync().GetAwaiter().GetResult();
        }
        finally
        {
            AppDomain.CurrentDomain.FirstChanceException -= handler;
        }
        Assert(status == StoreAutoUpdater.UpdateCheckStatus.SkippedUnpackaged, "Unpackaged process must skip Store updates.");
        Assert(exceptions.Count == 0, "Store package detection threw: " + string.Join("\n", exceptions));
        Console.WriteLine("PASS: unpackaged Store update check skips without first-chance exceptions.");
    }

    private static void CheckSelectionStyles(XDocument document, XElement sourceGrid, XNamespace wpf)
    {
        // Read the actual selection triggers and page-level proxy, rather than copying the bindings.
        var proxy = document.Descendants().Single(e => (string?)e.Attribute(XName.Get("Key", "http://schemas.microsoft.com/winfx/2006/xaml")) == "RowSelectionProxy");
        var rowTrigger = sourceGrid.Element(wpf + "DataGrid.RowStyle")!
            .Descendants(wpf + "MultiDataTrigger").Last();
        var cellTrigger = sourceGrid.Element(wpf + "DataGrid.CellStyle")!
            .Descendants(wpf + "MultiDataTrigger").Single();
        var densityProxy = sourceGrid.Element(wpf + "DataGrid.Resources")!.Elements().Single(e => (string?)e.Attribute(XName.Get("Key", "http://schemas.microsoft.com/winfx/2006/xaml")) == "CellDensityProxy");
        var resources = new XElement(wpf + "ResourceDictionary",
            new XAttribute(XNamespace.Xmlns + "x", "http://schemas.microsoft.com/winfx/2006/xaml"),
            new XAttribute(XNamespace.Xmlns + "helpers", "clr-namespace:FastExplorer.Helpers;assembly=FastExplorer"),
            new XElement(XName.Get("BindingProxy", "clr-namespace:FastExplorer.Helpers;assembly=FastExplorer"), proxy.Attributes()),
            new XElement(XName.Get("BindingProxy", "clr-namespace:FastExplorer.Helpers;assembly=FastExplorer"), densityProxy.Attributes()),
            new XElement(wpf + "Style", new XAttribute(XName.Get("Key", "http://schemas.microsoft.com/winfx/2006/xaml"), "Row"),
                new XAttribute("TargetType", "DataGridRow"),
                new XElement(wpf + "Setter", new XAttribute("Property", "Background"), new XAttribute("Value", "Transparent")),
                new XElement(wpf + "Style.Triggers", new XElement(rowTrigger))),
            new XElement(wpf + "Style", new XAttribute(XName.Get("Key", "http://schemas.microsoft.com/winfx/2006/xaml"), "Cell"),
                new XAttribute("TargetType", "DataGridCell"),
                new XElement(wpf + "Setter", new XAttribute("Property", "Background"), new XAttribute("Value", "Transparent")),
                sourceGrid.Element(wpf + "DataGrid.CellStyle")!.Descendants(wpf + "Setter").Where(e => (string?)e.Attribute("Property") is "FontSize" or "Padding").Select(e => new XElement(e)),
                new XElement(wpf + "Style.Triggers", new XElement(cellTrigger))));
        var model = new SelectionSettings();
        var density = new DensitySettings();
        var page = new UserControl { DataContext = new { ViewModel = model } };
        var grid = new DataGrid { DataContext = new { ViewModel = density } };
        grid.Resources = (ResourceDictionary)XamlReader.Parse(resources.ToString());
        // Page selection settings and per-tab density deliberately have distinct owners.
        ((FastExplorer.Helpers.BindingProxy)grid.Resources["RowSelectionProxy"]).Data = model;
        grid.Resources["FileDetailsSelectionBackgroundBrush"] = Brushes.Red;
        var rowStyle = (Style)grid.Resources["Row"];
        var cellStyle = (Style)grid.Resources["Cell"];
        page.Content = grid;

        // Detached containers occur during virtualization and tab/view changes.
        var detachedRow = new DataGridRow { Style = rowStyle };
        var detachedCell = new DataGridCell { Style = cellStyle };
        Pump();
        Assert(detachedCell.FontSize == density.ListViewFontSize && detachedCell.Padding == density.FileCellPadding, "Detached cells must retain density settings without an ancestor grid.");
        density.ListViewFontSize = 17;
        density.FileCellPadding = new Thickness(0, 5, 0, 5);
        density.NotifyDensityChanged();
        Pump();
        Assert(detachedCell.FontSize == 17 && detachedCell.Padding.Top == 5, "Detached cell density must follow setting changes.");

        grid.AutoGenerateColumns = false; grid.SelectionUnit = DataGridSelectionUnit.FullRow;
        grid.RowStyle = rowStyle; grid.CellStyle = cellStyle; grid.RowHeight = 25;
        grid.ItemsSource = Enumerable.Range(0, 200).Select(i => new { Name = $"Item {i}" }).ToArray();
        grid.Columns.Add(new DataGridTextColumn { Binding = new System.Windows.Data.Binding("Name"), Width = 120 });
        grid.Columns.Add(new DataGridTextColumn { Binding = new System.Windows.Data.Binding("Name"), Width = 120 });
        VirtualizingPanel.SetVirtualizationMode(grid, VirtualizationMode.Recycling);
        page.Content = grid;
        // A hidden native presentation source runs real WPF layout without opening a visible window.
        using var source = new HwndSource(new HwndSourceParameters("Runtime warnings regression")
        {
            Width = 400, Height = 200, WindowStyle = unchecked((int)0x80000000),
        });
        source.RootVisual = page;
        page.Measure(new Size(400, 200));
        page.Arrange(new Rect(0, 0, 400, 200));
        Pump();
        grid.SelectedItem = grid.Items[0];
        Pump();
        CheckColors(grid, firstColumnOnly: true);
        model.IsRowSelectionFirstColumnOnly = false;
        Pump();
        CheckColors(grid, firstColumnOnly: false);
        model.IsRowSelectionFirstColumnOnly = true;
        grid.Columns[1].DisplayIndex = 0;
        Pump();
        CheckColors(grid, firstColumnOnly: true);
        grid.SelectedItem = null;
        Pump();
        var unselected = (DataGridRow)grid.ItemContainerGenerator.ContainerFromIndex(0);
        Assert(!IsAccent(unselected.Background) && Children<DataGridCell>(unselected).All(c => !IsAccent(c.Background)), "Deselection must clear highlight.");
        grid.ScrollIntoView(grid.Items[199]);
        Pump();
        Assert(grid.ItemContainerGenerator.ContainerFromIndex(0) == null, "Scrolling must virtualize the original row.");
        grid.SelectedItem = grid.Items[199];
        Pump();
        CheckColors(grid, firstColumnOnly: true);
        grid.ItemsSource = Enumerable.Range(0, 40).Select(i => new { Name = $"New folder item {i}" }).ToArray();
        Pump();
        Assert(Children<DataGridCell>(grid).All(c => c.FontSize == 17 && c.Padding.Top == 5), "Folder navigation must retain cell density.");
        grid.SelectedItem = grid.Items[0];
        grid.ScrollIntoView(grid.SelectedItem); grid.UpdateLayout();
        Pump();
        page.Content = null;
        Pump();
        page.Content = grid;
        Pump();
        CheckColors(grid, firstColumnOnly: true);
        source.RootVisual = null;
        Pump();
        GC.KeepAlive(detachedRow);
        GC.KeepAlive(detachedCell);
    }

    private static void CheckColors(DataGrid grid, bool firstColumnOnly)
    {
        var row = (DataGridRow)grid.ItemContainerGenerator.ContainerFromItem(grid.SelectedItem);
        Assert(row != null, "Selected row must be realized.");
        Assert(IsAccent(row!.Background) == !firstColumnOnly, "Row highlight must follow selection mode.");
        var cells = Children<DataGridCell>(row).ToArray();
        Assert(cells.Length == 2, "Both cells must be realized.");
        foreach (var cell in cells)
        {
            Assert(cell.IsSelected, "FullRow selection must select each cell.");
            Assert(IsAccent(cell.Background) == (firstColumnOnly && cell.Column.DisplayIndex == 0), "Cell highlight must follow selection mode and display order.");
        }
    }

    private static bool IsAccent(Brush brush) => brush is SolidColorBrush solid && solid.Color == Colors.Red;

    private static IEnumerable<T> Children<T>(DependencyObject parent) where T : DependencyObject
    {
        for (var i = 0; i < VisualTreeHelper.GetChildrenCount(parent); i++)
        {
            var child = VisualTreeHelper.GetChild(parent, i);
            if (child is T match) yield return match;
            foreach (var descendant in Children<T>(child)) yield return descendant;
        }
    }

    private static void Pump() => Dispatcher.CurrentDispatcher.Invoke(() => { }, DispatcherPriority.ApplicationIdle);
    private static void Assert(bool condition, string message)
    {
        if (!condition) throw new InvalidOperationException(message);
    }
}

public sealed class SelectionSettings : INotifyPropertyChanged
{
    private bool _firstColumnOnly = true;
    public bool IsRowSelectionFirstColumnOnly
    {
        get => _firstColumnOnly;
        set
        {
            _firstColumnOnly = value;
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(IsRowSelectionFirstColumnOnly)));
        }
    }
    public event PropertyChangedEventHandler? PropertyChanged;
}

public sealed class DensitySettings : INotifyPropertyChanged
{
    public double ListViewFontSize { get; set; } = 14;
    public Thickness FileCellPadding { get; set; } = new(0, 2, 0, 2);
    public void NotifyDensityChanged()
    {
        PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(ListViewFontSize)));
        PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(FileCellPadding)));
    }
    public event PropertyChangedEventHandler? PropertyChanged;
}

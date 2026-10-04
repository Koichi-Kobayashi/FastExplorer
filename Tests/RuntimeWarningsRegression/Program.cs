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

internal static class Program
{
    [STAThread]
    private static void Main()
    {
        CheckStoreUpdate();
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
        var resources = new XElement(wpf + "ResourceDictionary",
            new XAttribute(XNamespace.Xmlns + "x", "http://schemas.microsoft.com/winfx/2006/xaml"),
            new XAttribute(XNamespace.Xmlns + "helpers", "clr-namespace:FastExplorer.Helpers;assembly=FastExplorer"),
            new XElement(XName.Get("BindingProxy", "clr-namespace:FastExplorer.Helpers;assembly=FastExplorer"), proxy.Attributes()),
            new XElement(wpf + "Style", new XAttribute(XName.Get("Key", "http://schemas.microsoft.com/winfx/2006/xaml"), "Row"),
                new XAttribute("TargetType", "DataGridRow"),
                new XElement(wpf + "Setter", new XAttribute("Property", "Background"), new XAttribute("Value", "Transparent")),
                new XElement(wpf + "Style.Triggers", new XElement(rowTrigger))),
            new XElement(wpf + "Style", new XAttribute(XName.Get("Key", "http://schemas.microsoft.com/winfx/2006/xaml"), "Cell"),
                new XAttribute("TargetType", "DataGridCell"),
                new XElement(wpf + "Setter", new XAttribute("Property", "Background"), new XAttribute("Value", "Transparent")),
                new XElement(wpf + "Style.Triggers", new XElement(cellTrigger))));
        var model = new SelectionSettings();
        var page = new UserControl { DataContext = new { ViewModel = model } };
        page.Resources = (ResourceDictionary)XamlReader.Parse(resources.ToString());
        page.Resources["AccentFillColorDefaultBrush"] = Brushes.Red;
        var rowStyle = (Style)page.Resources["Row"];
        var cellStyle = (Style)page.Resources["Cell"];

        // Detached containers occur during virtualization and tab/view changes.
        var detachedRow = new DataGridRow { Style = rowStyle };
        var detachedCell = new DataGridCell { Style = cellStyle };
        Pump();

        var grid = new DataGrid
        {
            AutoGenerateColumns = false, SelectionUnit = DataGridSelectionUnit.FullRow,
            RowStyle = rowStyle, CellStyle = cellStyle, RowHeight = 25,
            ItemsSource = Enumerable.Range(0, 200).Select(i => new { Name = $"Item {i}" }).ToArray(),
        };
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

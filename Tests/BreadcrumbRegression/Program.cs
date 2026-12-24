using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Input;
using System.Windows.Markup;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using System.Xml.Linq;
using FastExplorer.Controls;
using FastExplorer.Helpers.Converter;

internal static class Program
{
    private static int checks;
    private static Style buttonStyle = null!;
    private static string? snapshots;

    [STAThread]
    private static void Main(string[] args)
    {
        var app = new Application { ShutdownMode = ShutdownMode.OnExplicitShutdown };
        SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
        snapshots = args.FirstOrDefault();
        var repo = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "../../../../../"));
        var source = XDocument.Load(Path.Combine(repo, "FastExplorer/Views/Pages/ExplorerPage.xaml"));
        XNamespace x = "http://schemas.microsoft.com/winfx/2006/xaml";
        var resources = source.Descendants().Where(e => (string?)e.Attribute(x + "Key") is "BreadcrumbButtonTemplate" or "BreadcrumbButtonStyle");
        var dictionary = (ResourceDictionary)XamlReader.Parse("<ResourceDictionary xmlns=\"http://schemas.microsoft.com/winfx/2006/xaml/presentation\" xmlns:x=\"http://schemas.microsoft.com/winfx/2006/xaml\">" + string.Concat(resources.Select(e => e.ToString())) + "</ResourceDictionary>");
        buttonStyle = (Style)dictionary["BreadcrumbButtonStyle"];
        CheckSourceIntegration(source);
        foreach (var theme in new[] { "Light", "Dark" })
        {
            app.Resources.MergedDictionaries.Clear();
            app.Resources.MergedDictionaries.Add((ResourceDictionary)XamlReader.Parse("<ui:ThemesDictionary xmlns:ui=\"clr-namespace:Wpf.Ui.Markup;assembly=Wpf.Ui\" Theme=\"" + theme + "\" />"));
            app.Resources.MergedDictionaries.Add(dictionary);
            CheckWidths(theme);
            CheckCurrentFolderPriority();
            CheckSplitPanes();
            CheckDynamicItems();
            CheckSharedParents();
            CheckNavigationAndEditing();
        }
        Console.WriteLine($"PASS: {checks} WPF breadcrumb checks (Light/Dark, resize, overflow navigation, independent panes and full-path editing).");
    }
    private static void Assert(bool value, string message)
    {
        checks++;
        if (!value) throw new InvalidOperationException(message);
    }
    private static IReadOnlyList<BreadcrumbItem> Items(OverflowBreadcrumbBar bar, string name) =>
        (IReadOnlyList<BreadcrumbItem>)typeof(OverflowBreadcrumbBar).GetProperty(name, BindingFlags.Instance | BindingFlags.NonPublic)!.GetValue(bar)!;
    private static BreadcrumbItem[] ConvertPath(string path) => ((IEnumerable<BreadcrumbItem>)new PathToBreadcrumbItemsConverter()
        .Convert(path, typeof(object), null!, CultureInfo.InvariantCulture)).ToArray();
    private static OverflowBreadcrumbBar Bar(IEnumerable<BreadcrumbItem> items) => new()
    {
        ItemsSource = items, ItemButtonStyle = buttonStyle, VerticalAlignment = VerticalAlignment.Center
    };
    private static Border Host(UIElement content) => new() { Child = content, Background = (Brush)Application.Current.FindResource("SolidBackgroundFillColorBaseBrush") };
    private static void Layout(FrameworkElement host, double width)
    {
        host.Measure(new Size(width, 42)); host.Arrange(new Rect(0, 0, width, 42)); host.UpdateLayout();
        Pump();
        host.Measure(new Size(width, 42)); host.Arrange(new Rect(0, 0, width, 42)); host.UpdateLayout();
    }
    private static void Pump()
    {
        var frame = new DispatcherFrame();
        Dispatcher.CurrentDispatcher.BeginInvoke(DispatcherPriority.ApplicationIdle, new Action(() => frame.Continue = false));
        Dispatcher.PushFrame(frame);
    }
    private static void AssertCurrent(OverflowBreadcrumbBar bar)
    {
        var full = Items(bar, "FullItems");
        if (full.Count == 0) return;
        var current = bar.Children.OfType<Button>().Single(b => Equals(b.CommandParameter, full[^1].Path));
        Assert(current.Visibility == Visibility.Visible && Items(bar, "VisibleItems").Contains(full[^1]), "Current folder hidden.");
        var bounds = current.TransformToAncestor(bar).TransformBounds(new Rect(current.RenderSize));
        Assert(bounds.Left >= -0.1 && bounds.Right <= bar.ActualWidth + 0.1 && bounds.Width > 0, "Current folder extends beyond usable width.");
        Assert(((TextBlock)current.Content).Text == full[^1].Name, "Current folder label changed.");
        Assert(((TextBlock)current.Content).TextTrimming == TextTrimming.CharacterEllipsis, "Long current label is not trimmed.");
    }
    private static void CheckWidths(string theme)
    {
        var shallow = Bar(ConvertPath(@"D:\Test")); var shallowHost = Host(shallow);
        Layout(shallowHost, 600);
        Assert(Items(shallow, "VisibleItems").Count == 2 && Items(shallow, "OverflowItems").Count == 0, "Shallow path overflowed.");
        var full = ConvertPath(@"D:\Test\aaabb\Folder1\Folder2\Today");
        var bar = Bar(full); var host = Host(bar);
        Layout(host, 1200);
        Assert(Items(bar, "VisibleItems").SequenceEqual(full) && Items(bar, "OverflowItems").Count == 0, "Wide path not fully restored.");
        AssertCurrent(bar);
        if (snapshots != null) Save(host, theme + "-wide.png");
        bool sawMiddleOverflow = false, sawCurrentOnly = false;
        foreach (double width in new[] { 600d, 420, 320, 240, 180, 140, 110, 80, 40, 20, 1 })
        {
            Layout(host, width); AssertCurrent(bar);
            var visible = Items(bar, "VisibleItems"); var overflow = Items(bar, "OverflowItems");
            Assert(visible.Concat(overflow).Distinct().Count() == full.Length && !visible.Intersect(overflow).Any(), "Hierarchy lost or duplicated.");
            Assert(overflow.SequenceEqual(full.Where(item => !visible.Contains(item))), "Overflow menu hierarchy order changed.");
            if (overflow.Count > 0 && visible.Contains(full[0]) && visible.Contains(full[^2])) sawMiddleOverflow = true;
            if (visible.Count == 1) sawCurrentOnly = true;
            if (width == 240 && snapshots != null) Save(host, theme + "-narrow.png");
        }
        Assert(sawMiddleOverflow, "Middle levels were not collapsed before root and parent.");
        Assert(sawCurrentOnly, "Narrow layout did not prioritize the current folder.");
        Layout(host, 1200);
        Assert(Items(bar, "VisibleItems").SequenceEqual(full), "Expansion did not restore collapsed levels.");

        var longItems = ConvertPath(@"D:\Test\This is a very very very very long folder name\Today");
        bar.ItemsSource = longItems; Layout(host, 900);
        Assert(Items(bar, "OverflowItems").Count == 0, "Wide long-name path lost ancestors.");
        Assert(bar.Children.OfType<Button>().Where(b => b.CommandParameter != null).All(b => b.ActualWidth <= bar.MaxCurrentWidth), "Item maximum width exceeded.");
        Layout(host, 240); AssertCurrent(bar);
        if (snapshots != null) Save(host, theme + "-long-name.png");
        bar.ItemsSource = ConvertPath(@"D:\Test\" + new string('W', 150)); Layout(host, 110); AssertCurrent(bar);
        bar.ItemsSource = ConvertPath(@"\\server\share\Test\aaabb\Today"); Layout(host, 180); AssertCurrent(bar);
        bar.ItemsSource = ConvertPath("shell:RecycleBinFolder"); Layout(host, 80); AssertCurrent(bar);
        bar.ItemsSource = Array.Empty<BreadcrumbItem>(); Layout(host, 80);
        Assert(Items(bar, "VisibleItems").Count == 0 && Items(bar, "OverflowItems").Count == 0, "Empty path retained old breadcrumbs.");
    }
    private static void CheckCurrentFolderPriority()
    {
        var items = ConvertPath(@"D:\Intermediate hierarchy\Long parent folder\Current folder with a long name");
        var bar = Bar(items);
        var host = Host(bar);
        Layout(host, 1000);
        var current = bar.Children.OfType<Button>().Single(button => Equals(button.CommandParameter, items[^1].Path));
        var overflow = bar.Children.OfType<Button>().Single(button => button.CommandParameter == null);
        var separator = bar.Children.OfType<TextBlock>().First();
        double currentWidth = current.ActualWidth;
        double currentSlot = currentWidth + current.Margin.Left + current.Margin.Right;
        double overflowSlot = overflow.DesiredSize.Width + separator.DesiredSize.Width;
        Assert(((TextBlock)current.Content).FontWeight == FontWeights.SemiBold, "The current folder is visually distinct from ancestors.");

        Layout(host, Math.Ceiling(currentSlot + overflowSlot + 8));
        Assert(Math.Abs(current.ActualWidth - currentWidth) < 0.1, "Narrow layout gives the current folder its full width.");
        Assert(overflow.Visibility == Visibility.Visible && Items(bar, "OverflowItems").SequenceEqual(items[..^1]),
            "Ancestors move to the overflow menu before the current folder is trimmed.");

        Layout(host, Math.Ceiling(currentSlot + 1));
        Assert(Math.Abs(current.ActualWidth - currentWidth) < 0.1 && overflow.Visibility == Visibility.Hidden,
            "The current folder keeps its full width when it fits without the overflow button.");
        Assert(current.ContextMenu?.Items.Cast<MenuItem>().Select(item => item.CommandParameter).SequenceEqual(items[..^1].Select(item => item.Path)) == true,
            "All hidden ancestors remain available from the current folder's context menu.");
    }

    private static void CheckSplitPanes()
    {
        var left = Bar(ConvertPath(@"D:\Test\aaabb\Folder1\Folder2\Today"));
        var right = Bar(ConvertPath(@"C:\one\two\three\four\five\six\Current"));
        var grid = new Grid();
        grid.ColumnDefinitions.Add(new() { Width = new GridLength(1, GridUnitType.Star) });
        grid.ColumnDefinitions.Add(new() { Width = new GridLength(6) });
        grid.ColumnDefinitions.Add(new() { Width = new GridLength(1, GridUnitType.Star) });
        Grid.SetColumn(right, 2); grid.Children.Add(left); grid.Children.Add(right);
        var splitter = new GridSplitter { Width = 6, HorizontalAlignment = HorizontalAlignment.Stretch };
        Grid.SetColumn(splitter, 1); grid.Children.Add(splitter);
        var host = Host(grid); Layout(host, 640);
        AssertCurrent(left); AssertCurrent(right);
        grid.ColumnDefinitions[0].Width = new GridLength(180);
        Layout(host, 640); AssertCurrent(left); AssertCurrent(right);
        Assert(left.ActualWidth < right.ActualWidth && Items(left, "OverflowItems").Count > 0, "Splitter width did not reach the left breadcrumb.");
        Assert(!Items(left, "FullItems").Intersect(Items(right, "FullItems")).Any(), "Pane hierarchies share state.");
        grid.ColumnDefinitions[0].Width = new GridLength(1, GridUnitType.Star);
        grid.ColumnDefinitions[2].Width = new GridLength(0); right.Visibility = Visibility.Collapsed;
        Layout(host, 1200);
        Assert(Items(left, "OverflowItems").Count == 0, "Two-to-one pane expansion did not restore all ancestors.");
        right.Visibility = Visibility.Visible; grid.ColumnDefinitions[2].Width = new GridLength(1, GridUnitType.Star);
        Layout(host, 640); AssertCurrent(left); AssertCurrent(right);
        Assert(Items(left, "OverflowItems").Count > 0, "One-to-two pane contraction did not recompute.");
    }
    private static void CheckSharedParents()
    {
        var old = ConvertPath(@"D:\Test\src").ToList();
        var bar = Bar(old);
        var host = Host(bar);
        bar.RaiseEvent(new RoutedEventArgs(FrameworkElement.LoadedEvent));
        Layout(host, 400);
        var parent = (Button)bar.Children[2];
        var current = bar.Children[4];
        var next = ConvertPath(@"D:\Test\docs").ToList();
        bar.ItemsSource = next;
        old[1].Name = "obsolete";
        next[1].Name = "更新";
        Layout(host, 400);
        Assert(ReferenceEquals(parent, bar.Children[2]) && !ReferenceEquals(current, bar.Children[4]), "Keep only common parents.");
        Assert(((TextBlock)parent.Content).Text == "更新" && Equals(parent.CommandParameter, next[1].Path) &&
            System.Windows.Automation.AutomationProperties.GetName(parent) == "更新", "Rebind to the new source.");
        bar.ItemsSource = next.Take(2).ToArray();
        Layout(host, 110);
        Assert(!ReferenceEquals(parent, bar.Children[2]) && ((Button)bar.Children[2]).Command == null, "Current item must edit.");
        bar.RaiseEvent(new RoutedEventArgs(FrameworkElement.UnloadedEvent));
    }

    private static void CheckDynamicItems()
    {
        var collection = new ObservableCollection<BreadcrumbItem>(ConvertPath(@"D:\Test\aaabb\Today"));
        var bar = Bar(collection); var host = Host(bar);
        var firstButton = bar.Children[0];
        bar.RaiseEvent(new RoutedEventArgs(FrameworkElement.LoadedEvent)); Layout(host, 400);
        Assert(ReferenceEquals(firstButton, bar.Children[0]), "Loading an unchanged path must keep its existing breadcrumb buttons.");
        collection[1].Name = new string('W', 100); Layout(host, 320);
        Assert(Items(bar, "OverflowItems").Count > 0, "Changed label did not recompute overflow.");
        collection[1].Name = "Test"; Layout(host, 320);
        Assert(Items(bar, "OverflowItems").Count == 0, "Shortened label did not restore its breadcrumb.");
        collection.Add(new BreadcrumbItem { Name = "new-current", Path = @"D:\Test\aaabb\Today\new-current" }); Layout(host, 180);
        Assert(Items(bar, "FullItems").Count == collection.Count, "Collection update did not rebuild hierarchy."); AssertCurrent(bar);
        bar.RaiseEvent(new RoutedEventArgs(FrameworkElement.UnloadedEvent));
        collection.Clear();
        bar.RaiseEvent(new RoutedEventArgs(FrameworkElement.LoadedEvent)); Layout(host, 180);
        Assert(Items(bar, "FullItems").Count == 0, "Reload did not catch changes made while unloaded.");
        bar.RaiseEvent(new RoutedEventArgs(FrameworkElement.UnloadedEvent));
    }
    private static void CheckNavigationAndEditing()
    {
        var state = new AddressState { Path = @"D:\Test\aaabb\Folder1\Folder2\Today" };
        var command = new NavigateCommand(path => state.Path = path);
        var bar = new OverflowBreadcrumbBar { ItemButtonStyle = buttonStyle, NavigationCommand = command };
        bar.SetBinding(OverflowBreadcrumbBar.ItemsSourceProperty, new Binding(nameof(state.Path)) { Source = state, Converter = new PathToBreadcrumbItemsConverter() });
        var grid = new Grid(); grid.ColumnDefinitions.Add(new() { Width = new GridLength(1, GridUnitType.Star) }); grid.ColumnDefinitions.Add(new() { Width = GridLength.Auto });
        var scroll = new ScrollViewer { HorizontalScrollBarVisibility = ScrollBarVisibility.Disabled, VerticalScrollBarVisibility = ScrollBarVisibility.Disabled };
        var content = new Grid(); content.ColumnDefinitions.Add(new() { Width = GridLength.Auto }); content.ColumnDefinitions.Add(new() { Width = new GridLength(1, GridUnitType.Star) });
        content.Children.Add(new Button { Content = "⌂", Width = 38 }); Grid.SetColumn(bar, 1); content.Children.Add(bar); scroll.Content = content;
        grid.Children.Add(scroll); var edit = new Button { Content = "Edit", Width = 35 }; Grid.SetColumn(edit, 1); grid.Children.Add(edit);
        var text = new TextBox { Visibility = Visibility.Collapsed }; text.SetBinding(TextBox.TextProperty, new Binding(nameof(state.Path)) { Source = state, Mode = BindingMode.OneWay }); grid.Children.Add(text);
        var host = Host(grid); Layout(host, 320); AssertCurrent(bar);
        var hidden = Items(bar, "OverflowItems").ToArray(); Assert(hidden.Length > 0, "No overflow available to test navigation.");
        var overflow = bar.Children.OfType<Button>().Single(b => b.CommandParameter == null);
        overflow.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
        var menu = overflow.ContextMenu!;
        Assert(menu.Items.Cast<MenuItem>().Select(i => i.CommandParameter).SequenceEqual(hidden.Select(i => i.Path)), "Menu paths are not in hierarchy order.");
        Assert(menu.Items.Cast<MenuItem>().Select(i => ((TextBlock)i.Header).Text).SequenceEqual(hidden.Select(i => i.Name)), "Menu labels changed folder names.");
        var target = (MenuItem)menu.Items[^1];
        Assert(ReferenceEquals(target.CommandTarget, bar), "The popup targets the breadcrumb in its owning pane.");
        target.Command.Execute(target.CommandParameter); menu.IsOpen = false; Pump(); Layout(host, 320);
        Assert(state.Path == hidden[^1].Path && command.LastPath == hidden[^1].Path, "Overflow navigation passed the wrong full path.");
        Assert(Items(bar, "FullItems")[^1].Path == state.Path, "Path navigation did not regenerate breadcrumbs.");
        var root = bar.Children.OfType<Button>().First(b => b.Visibility == Visibility.Visible && b.CommandParameter != null);
        root.Command.Execute(root.CommandParameter); Pump(); Layout(host, 320);
        Assert(command.LastPath == (string)root.CommandParameter, "Normal breadcrumb navigation changed.");
        state.Path = @"D:\Test\aaabb\Folder1\Folder2\Today"; Pump(); scroll.Visibility = Visibility.Collapsed; text.Visibility = Visibility.Visible; Layout(host, 320);
        Assert(text.Text == state.Path, "Address edit mode lost the complete path.");
        text.Visibility = Visibility.Collapsed; scroll.Visibility = Visibility.Visible; Layout(host, 900);
        Assert(Items(bar, "OverflowItems").Count == 0, "Returning from editing did not recompute available width.");

        // 開いているメニューを残したまま、幅やパスの変更で古い移動先を使わない。
        Layout(host, 320);
        overflow.RaiseEvent(new RoutedEventArgs(Button.ClickEvent)); var oldMenu = overflow.ContextMenu!;
        Layout(host, 900);
        Assert(!oldMenu.IsOpen && overflow.ContextMenu == null, "Expanded layout retained a stale overflow menu.");
        Layout(host, 110); AssertCurrent(bar);
        var current = bar.Children.OfType<Button>().Single(b => Equals(b.CommandParameter, state.Path));
        int edits = 0;
        bar.EditPathRequested += (_, _) => edits++;
        string? lastNavigation = command.LastPath;
        current.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
        Assert(edits == 1 && command.LastPath == lastNavigation && current.Command == null,
            "Current breadcrumb requests editing without navigation");
        Assert(current.ContextMenu != null && current.ContextMenu.Items.Count == Items(bar, "OverflowItems").Count, "Tiny width lost access to hidden ancestors.");
        var fallback = current.ContextMenu!;
        Layout(host, 110);
        Assert(ReferenceEquals(fallback, current.ContextMenu), "Stable layout recreated the fallback menu.");
        Layout(host, 900);
        Assert(current.ContextMenu == null, "Expanded layout retained a fallback menu.");
    }
    private static void CheckSourceIntegration(XDocument source)
    {
        XNamespace x = "http://schemas.microsoft.com/winfx/2006/xaml";
        var bars = source.Descendants().Where(e => e.Name.LocalName == nameof(OverflowBreadcrumbBar)).ToArray();
        Assert(bars.Length == 2, "Normal and split templates do not both use overflow breadcrumbs.");
        Assert(bars.All(e => (string?)e.Attribute("NavigationCommand") == "{x:Static local:ExplorerPage.NavigateBreadcrumbCommand}"),
            "Both breadcrumb layouts use the page's focus-aware navigation command.");
        Assert(bars.All(e => e.Parent!.Name.LocalName == "Grid" && (string?)e.Attribute("Grid.Column") == "1"), "Breadcrumb receives unbounded horizontal StackPanel width.");
        Assert(source.Descendants().Count(e => (string?)e.Attribute(x + "Name") is "PathTextBox" or "PathTextBoxNormal") == 2, "Address editing elements changed.");
    }
    private static void Save(FrameworkElement host, string name)
    {
        Directory.CreateDirectory(snapshots!);
        var bitmap = new RenderTargetBitmap((int)Math.Ceiling(host.ActualWidth), 42, 96, 96, PixelFormats.Pbgra32); bitmap.Render(host);
        var encoder = new PngBitmapEncoder(); encoder.Frames.Add(BitmapFrame.Create(bitmap));
        using var stream = File.Create(Path.Combine(snapshots!, name)); encoder.Save(stream);
    }
    private sealed class AddressState : INotifyPropertyChanged
    {
        private string path = "";
        public string Path { get => path; set { path = value; PropertyChanged?.Invoke(this, new(nameof(Path))); } }
        public event PropertyChangedEventHandler? PropertyChanged;
    }
    private sealed class NavigateCommand(Action<string> navigate) : ICommand
    {
        public string? LastPath;
        public bool CanExecute(object? parameter) => parameter is string;
        public void Execute(object? parameter) { LastPath = (string)parameter!; navigate(LastPath); }
        public event EventHandler? CanExecuteChanged { add { } remove { } }
    }
}

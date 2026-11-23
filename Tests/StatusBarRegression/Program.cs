using System.Collections.ObjectModel;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Data;
using System.Windows.Markup;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using System.Xml.Linq;
using FastExplorer.Controls;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;

internal static class Program
{
    private static int checks;
    private static string root = null!;
    private static readonly List<ExplorerViewModel> models = new();
    [STAThread]
    private static void Main(string[] args)
    {
        root = Path.Combine(Path.GetTempPath(), "FastExplorer-status-" + Guid.NewGuid());
        Directory.CreateDirectory(root);
        var app = new Application { ShutdownMode = ShutdownMode.OnExplicitShutdown };
        SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
        try
        {
            CheckStates(); CheckBoundSelectionRemoval(); CheckIsolation(); CheckLazySizes(); CheckBulkRefresh(); CheckLanguages();
            var source = XDocument.Load(Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "../../../../../FastExplorer/Views/Pages/ExplorerPage.xaml")));
            XNamespace x = "http://schemas.microsoft.com/winfx/2006/xaml";
            Assert(source.Descendants().Count(e => (string?)e.Attribute("ContentTemplate") == "{StaticResource PaneStatusTemplate}") == 2, "Both pane modes must use the common status template.");
            var element = source.Descendants().Single(e => (string?)e.Attribute(x + "Key") == "PaneStatusTemplate");
            // The application XAML omits its own assembly name, which is required when loading the fragment here.
            var templateMarkup = element.ToString().Replace("\"clr-namespace:FastExplorer.Controls\"",
                "\"clr-namespace:FastExplorer.Controls;assembly=FastExplorer\"", StringComparison.Ordinal);
            var template = (DataTemplate)((ResourceDictionary)XamlReader.Parse("<ResourceDictionary xmlns=\"http://schemas.microsoft.com/winfx/2006/xaml/presentation\" xmlns:x=\"http://schemas.microsoft.com/winfx/2006/xaml\" xmlns:localization=\"clr-namespace:FastExplorer.Helpers;assembly=FastExplorer\">" + templateMarkup + "</ResourceDictionary>"))["PaneStatusTemplate"];
            foreach (var theme in new[] { "Light", "Dark" })
            {
                app.Resources.MergedDictionaries.Clear();
                app.Resources.MergedDictionaries.Add((ResourceDictionary)XamlReader.Parse("<ui:ThemesDictionary xmlns:ui=\"clr-namespace:Wpf.Ui.Markup;assembly=Wpf.Ui\" Theme=\"" + theme + "\" />"));
                app.Resources["StatusBarTextBrush"] = app.FindResource("TextFillColorPrimaryBrush");
                CheckLayout(template, theme, args.FirstOrDefault());
                CheckPathAbbreviation();
            }
            Console.WriteLine($"PASS: {checks} status checks (selection, sizes, panes/tabs, navigation reset, copy, 8 languages and WPF Light/Dark layouts).");
        }
        finally
        {
            foreach (var vm in models) typeof(ExplorerViewModel).GetMethod("CleanupTabResources", BindingFlags.Instance | BindingFlags.NonPublic)!.Invoke(vm, null);
            // rootはこのテストが作成した、Temp直下のGUID付き専用ディレクトリ。
            if (Path.GetDirectoryName(root) != Path.TrimEndingDirectorySeparator(Path.GetTempPath())) throw new InvalidOperationException("Unexpected test directory.");
            Directory.Delete(root, true);
        }
    }
    private static void Assert(bool value, string message) { checks++; if (!value) throw new InvalidOperationException(message); }
    private static ExplorerViewModel Model()
    {
        var settings = (WindowSettingsService)RuntimeHelpers.GetUninitializedObject(typeof(WindowSettingsService));
        typeof(WindowSettingsService).GetField("_settings", BindingFlags.Instance | BindingFlags.NonPublic)!.SetValue(settings, new WindowSettings());
        typeof(WindowSettingsService).GetField("_settingsFilePath", BindingFlags.Instance | BindingFlags.NonPublic)!.SetValue(settings, Path.Combine(root, "settings.json"));
        var vm = new ExplorerViewModel(new FileSystemService((_, _) => { }), windowSettingsService: settings);
        models.Add(vm); return vm;
    }
    private static FileSystemItem File(string name, long size) => new() { Name = name, FullPath = Path.Combine(root, name), Size = size };
    private static FileSystemItem Folder(string name) => new() { Name = name, FullPath = Path.Combine(root, name), IsDirectory = true };
    private static void Select(ExplorerViewModel vm, params FileSystemItem[] items)
    {
        vm.SelectedItem = items.FirstOrDefault();
        vm.SelectedItems = new ObservableCollection<FileSystemItem>(items);
    }
    private static void CheckStates()
    {
        var vm = Model(); Assert(vm.StatusBarText == "0個の項目", "Empty folder count.");
        var file = File("page015.png", 2160067); var folder = Folder("SubFolder"); var second = File("second.bin", 1024);
        vm.Items.Add(file); vm.Items.Add(folder); vm.Items.Add(second);
        Assert(vm.StatusBarText == "3個の項目" && vm.StatusSelectionText == "" && vm.StatusSizeText == "", "Unselected state contains empty separators or old information.");
        Select(vm, file);
        Assert(vm.StatusSelectedPath == file.FullPath && vm.StatusSelectionText == file.FullPath && vm.StatusSizeText == "2.06 MB", "Single file path/size.");
        string? copied = null;
        typeof(ExplorerViewModel).GetProperty("CopyStatusPathToClipboard", BindingFlags.Instance | BindingFlags.NonPublic)!.SetValue(vm, (Action<string>)(path => copied = path));
        Assert(vm.CopyStatusPathCommand.CanExecute(null), "Single selection cannot copy."); vm.CopyStatusPathCommand.Execute(null);
        Assert(copied == file.FullPath, "Copy must receive complete path.");
        var renamedPath = file.FullPath + ".renamed";
        using (var stream = System.IO.File.Create(renamedPath)) stream.SetLength(2160067);
        file.FullPath = renamedPath; Assert(vm.StatusSelectedPath == file.FullPath, "Rename did not update path.");
        Wait(() => vm.StatusSizeText == "2.06 MB");
        file.Size = 4096; Assert(vm.StatusSizeText == "4.00 KB", "Size metadata update did not reach status.");
        Select(vm, folder); Assert(vm.StatusSelectedPath == folder.FullPath && vm.StatusSizeText == "", "Folder must not display size.");
        Select(vm, file, second);
        Assert(vm.StatusSelectionText == "2個の項目を選択" && vm.StatusSelectedPath == "" && !vm.CopyStatusPathCommand.CanExecute(null) && vm.StatusSizeText == "合計 5.00 KB", "Multiple files must show count and total.");
        Select(vm, file, folder, second);
        Assert(vm.StatusSelectionText == "3個の項目を選択" && vm.StatusSizeText == "合計 5.00 KB", "Mixed selection must exclude folder size.");
        var another = Folder("another"); vm.Items.Add(another); Select(vm, folder, another);
        Assert(vm.StatusSizeText == "", "Folders-only selection must not scan descendants.");
        Select(vm, file); vm.Items.Remove(file);
        Assert(vm.StatusSelectionText == "" && vm.StatusSizeText == "" && vm.SelectedItem == null, "Deleted selection remained in status.");
        Select(vm, second); vm.Items.Clear();
        Assert(vm.StatusBarText == "0個の項目" && vm.StatusSelectedPath == "" && vm.SelectedItems.Count == 0, "Navigation/list reset retained selection.");
        vm.Items.Add(file); Select(vm, file); vm.Items = new ObservableCollection<FileSystemItem> { second };
        Assert(vm.StatusBarText == "1個の項目" && vm.StatusSelectedPath == "", "Replacing list retained old selection.");
        Select(vm, second); vm.Items.Move(0, 0); Assert(vm.StatusSelectedPath == second.FullPath, "Sorting cleared selection.");
        Select(vm); Assert(vm.StatusSizeText == "" && vm.StatusSelectedPath == "", "Deselection retained old status.");
        vm.Items.Add(file); Select(vm, file, second); vm.SelectedItems.Remove(file); vm.SelectedItem = second;
        Assert(vm.StatusSelectedPath == second.FullPath, "Ctrl-click change did not update single selection.");
    }
    private static void CheckIsolation()
    {
        var left = Model(); var right = Model(); var hiddenTab = Model();
        var a = File("left.txt", 1024); var b = File("right.txt", 2048); var c = Folder("hidden");
        left.Items.Add(a); right.Items.Add(b); hiddenTab.Items.Add(c);
        Select(left, a); Select(right, b); Select(hiddenTab, c);
        var rightStatus = (right.StatusBarText, right.StatusSelectedPath, right.StatusSizeText);
        Select(left);
        Assert(rightStatus == (right.StatusBarText, right.StatusSelectedPath, right.StatusSizeText), "Left pane changed right status.");
        Assert(hiddenTab.StatusSelectedPath == c.FullPath && hiddenTab.StatusSizeText == "", "Hidden tab selection mixed with active pane.");
        Select(left, a);
        var presenter = new ContentPresenter { Content = left }; presenter.Content = hiddenTab; presenter.Content = right;
        Assert(((ExplorerViewModel)presenter.Content).StatusSelectedPath == b.FullPath, "Tab switching selected wrong status owner.");
    }
    private static void CheckBoundSelectionRemoval()
    {
        foreach (var mode in new[] { "DataGrid", "ListView" })
        foreach (var change in new[] { "remove-primary", "replace-primary", "remove-secondary" })
        {
            var vm = Model(); var files = Enumerable.Range(0, 3).Select(i => File("selection-" + i, 1024)).ToArray();
            foreach (var file in files) vm.Items.Add(file);
            Selector list = mode == "DataGrid" ? new DataGrid { SelectionMode = DataGridSelectionMode.Extended }
                : new ListView { SelectionMode = SelectionMode.Extended };
            list.ItemsSource = vm.FilteredItemsView;
            list.SetBinding(Selector.SelectedItemProperty, new Binding(nameof(vm.SelectedItem))
            { Source = vm, Mode = BindingMode.TwoWay, UpdateSourceTrigger = UpdateSourceTrigger.PropertyChanged });
            System.Collections.IList Selected() => list is DataGrid grid ? grid.SelectedItems : ((ListView)list).SelectedItems;
            // ExplorerPageの実際のSelectionChangedと同じ、一括同期を使う。
            list.SelectionChanged += (_, _) => vm.SelectedItems = new ObservableCollection<FileSystemItem>(Selected().Cast<FileSystemItem>());
            list.Measure(new Size(600, 300)); list.Arrange(new Rect(0, 0, 600, 300)); list.UpdateLayout();
            foreach (var file in files) Selected().Add(file);
            Assert(Selected().Count == 3 && ReferenceEquals(vm.SelectedItem, files[0]), "Initial bound multiselection.");
            int removedIndex = change == "remove-secondary" ? 1 : 0;
            if (change == "replace-primary") vm.Items[0] = File("replacement", 2048);
            else vm.Items.Remove(files[removedIndex]);
            Pump();
            var remaining = files.Where((_, i) => i != removedIndex).ToArray();
            Assert(Selected().Cast<FileSystemItem>().ToHashSet().SetEquals(remaining), mode + ": " + change + " cleared surviving selection.");
            Assert(vm.SelectedItems.ToHashSet().SetEquals(remaining) && vm.SelectedItem != null && remaining.Contains(vm.SelectedItem), "Bound VM selection retained a removed primary.");
            Assert(vm.StatusSelectionText == "2個の項目を選択" && vm.StatusSizeText == "合計 2.00 KB", "Surviving selection status is incorrect.");
            vm.Items.Remove(remaining[0]); Pump();
            Assert(Selected().Count == 1 && vm.StatusSelectedPath == remaining[1].FullPath, "Two-to-one removal lost the remaining path.");
            vm.Items.Clear(); Pump();
            Assert(Selected().Count == 0 && vm.SelectedItems.Count == 0 && vm.SelectedItem == null && vm.StatusSelectedPath == "", "Navigation reset did not clear bound selection.");
            list.ItemsSource = null; BindingOperations.ClearAllBindings(list);
        }
        var unbound = Model(); var a = File("unbound-a", 1024); var b = File("unbound-b", 1024);
        unbound.Items.Add(a); unbound.Items.Add(b); Select(unbound, a, b);
        unbound.Items.Remove(a); Pump();
        Assert(ReferenceEquals(unbound.SelectedItem, b) && unbound.StatusSelectedPath == b.FullPath, "Unbound VM kept a removed primary.");
    }
    private static void CheckLazySizes()
    {
        var path = Path.Combine(root, "lazy.bin"); System.IO.File.WriteAllBytes(path, new byte[2048]);
        var lazy = new FileSystemItem { Name = "lazy.bin", FullPath = path };
        var vm = Model(); vm.Items.Add(lazy); Select(vm, lazy);
        Wait(() => vm.StatusSizeText == "2.00 KB");
        Assert(vm.StatusSelectedPath == path, "Lazy size completion changed path.");
        var next = new FileSystemItem { Name = "uncached.bin", FullPath = path }; vm.Items.Add(next);
        Select(vm, next); Select(vm); Pump();
        Assert(vm.StatusSizeText == "", "Old async size completion restored deselected information.");
    }
    private static void CheckLanguages()
    {
        var vm = Model(); var a = File("a", 1024); var b = File("b", 1024); vm.Items.Add(a); vm.Items.Add(b); Select(vm, a, b);
        foreach (var language in new[] { "ja-JP", "en-US", "de-DE", "es-ES", "fr-FR", "ko-KR", "zh-Hans", "hi-IN" })
        {
            LocalizationHelper.CurrentLanguageCode = language;
            Assert(vm.StatusSelectionText == string.Format(LocalizationHelper.GetString("StatusSelectedCount"), 2), "Selection count not localized: " + language);
            Assert(vm.StatusSizeText == string.Format(LocalizationHelper.GetString("StatusTotalSize"), "2.00 KB"), "Total not localized: " + language);
            Assert(LocalizationHelper.GetString("CopyFullPath") != "CopyFullPath", "Missing copy translation: " + language);
        }
        LocalizationHelper.CurrentLanguageCode = "ja-JP";
    }
    private static void CheckBulkRefresh()
    {
        var vm = Model();
        var files = Enumerable.Range(0, 100).Select(i => File("bulk-" + i, 1024)).ToArray();
        foreach (var file in files) vm.Items.Add(file);
        Select(vm, files);
        int updates = 0; vm.PropertyChanged += (_, e) => { if (e.PropertyName == nameof(vm.StatusSizeText)) updates++; };
        var bulk = typeof(ExplorerViewModel).GetField("_isBulkUpdatingItems", BindingFlags.Instance | BindingFlags.NonPublic)!;
        bulk.SetValue(vm, true);
        foreach (var file in files) file.Size = 2048;
        bulk.SetValue(vm, false);
        Assert(updates == 0, "Bulk metadata changes repeatedly recalculated totals.");
        Pump();
        Assert(updates == 1 && vm.StatusSizeText == "合計 200 KB", "Bulk refresh did not update the total once.");
    }
    private static void CheckLayout(DataTemplate template, string theme, string? snapshots)
    {
        var vm = Model();
        string? copied = null;
        typeof(ExplorerViewModel).GetProperty("CopyStatusPathToClipboard", BindingFlags.Instance | BindingFlags.NonPublic)!.SetValue(vm, (Action<string>)(path => copied = path));
        for (int i = 0; i < 122; i++) vm.Items.Add(File(i + ".bin", 1024));
        var longFile = vm.Items[0]; longFile.FullPath = @"C:\Users\kobayashi\Pictures\" + new string('W', 160) + @"\page015.png";
        var presenter = new ContentPresenter { Content = vm, ContentTemplate = template };
        var host = new Border { Child = presenter, Background = (Brush)Application.Current.FindResource("SolidBackgroundFillColorBaseBrush") };
        foreach (var state in new[] { "none", "file", "folder", "multiple" })
        {
            if (state == "none") Select(vm);
            if (state == "file") Select(vm, longFile);
            if (state == "folder") { var folder = Folder("folder"); vm.Items.Add(folder); Select(vm, folder); }
            if (state == "multiple") Select(vm, vm.Items[0], vm.Items[1], vm.Items[2]);
            foreach (double width in new[] { 800d, 320, 220 })
            {
                host.Measure(new Size(width, 32)); host.Arrange(new Rect(0, 0, width, 32)); host.UpdateLayout(); Pump();
                var count = Find<TextBlock>(presenter, "StatusItemCount"); var selection = Find<PathEllipsisTextBlock>(presenter, "StatusSelection"); var size = Find<TextBlock>(presenter, "StatusSize");
                Assert(count.Text == vm.StatusBarText && selection.SourceText == vm.StatusSelectionText && size.Text == vm.StatusSizeText, "Status bindings changed owner.");
                if (!vm.CanCopyStatusPath) Assert(selection.Text == vm.StatusSelectionText, "Selection summaries retain their original wording.");
                Assert(selection.TextTrimming == TextTrimming.CharacterEllipsis && Equals(selection.ToolTip, vm.StatusSelectedPath), "Trimmed path lost complete tooltip.");
                Assert(System.Windows.Automation.AutomationProperties.GetName(selection) == vm.StatusSelectionText,
                    "The status text retains its full accessible name.");
                Assert(count.ActualWidth >= count.DesiredSize.Width - .1 && size.ActualWidth >= size.DesiredSize.Width - .1, "Path squeezed count/size.");
                Assert(count.FontWeight == FontWeights.SemiBold && count.Opacity == 1 && size.Opacity == 1, "Item counts retain emphasis and sizes retain their text contrast.");
                Assert(selection.Opacity == (state is "file" or "folder" ? .85 : 1) && Equals(selection.Foreground, count.Foreground),
                    "Only individual paths are deemphasized, using the theme's status bar text color.");
                if (state == "none") Assert(selection.Visibility == Visibility.Collapsed && size.Visibility == Visibility.Collapsed, "Empty selection left visible fragments.");
                if (state == "file")
                {
                    Assert(selection.Text.EndsWith(width >= 320 ? "page015.png" : ".png", StringComparison.Ordinal) && selection.Text != longFile.FullPath,
                        "A narrow status bar keeps the filename, or its tail if the filename itself cannot fit.");
                    if (width >= 320) Assert(selection.Text.Contains('…'), "Omitted folders are signaled by an ellipsis.");
                    var menu = selection.ContextMenu!; menu.PlacementTarget = selection;
                    var menuItem = (MenuItem)menu.Items[0]; menu.IsOpen = true; Pump();
                    Assert(ReferenceEquals(menuItem.Command, vm.CopyStatusPathCommand), "Detached context menu used another pane's command.");
                    menuItem.Command.Execute(null); Assert(copied == longFile.FullPath, "Menu copied the trimmed display instead of the full path.");
                    menu.IsOpen = false;
                }
                if (snapshots != null && width == 320)
                {
                    Directory.CreateDirectory(snapshots);
                    var bitmap = new RenderTargetBitmap((int)width, 32, 96, 96, PixelFormats.Pbgra32); bitmap.Render(host);
                    var encoder = new PngBitmapEncoder(); encoder.Frames.Add(BitmapFrame.Create(bitmap));
                    using var stream = System.IO.File.Create(Path.Combine(snapshots, theme + "-" + state + ".png")); encoder.Save(stream);
                }
            }
        }
        var right = Model(); var rightFile = File("right-layout.txt", 2048); right.Items.Add(rightFile); Select(right, rightFile);
        var leftPresenter = new ContentPresenter { Content = vm, ContentTemplate = template };
        var rightPresenter = new ContentPresenter { Content = right, ContentTemplate = template };
        var grid = new Grid(); grid.ColumnDefinitions.Add(new() { Width = new GridLength(1, GridUnitType.Star) }); grid.ColumnDefinitions.Add(new() { Width = new GridLength(1, GridUnitType.Star) });
        Grid.SetColumn(rightPresenter, 1); grid.Children.Add(leftPresenter); grid.Children.Add(rightPresenter);
        var dual = new Border { Child = grid }; dual.Measure(new Size(640, 32)); dual.Arrange(new Rect(0, 0, 640, 32)); dual.UpdateLayout(); Pump();
        Select(vm); Pump();
        var rightStatus = Find<PathEllipsisTextBlock>(rightPresenter, "StatusSelection");
        Assert(rightStatus.SourceText == rightFile.FullPath && rightStatus.Text.EndsWith(rightFile.Name, StringComparison.Ordinal) &&
            Find<TextBlock>(leftPresenter, "StatusSelection").Text == "", "Two panes keep independent status text.");
        leftPresenter.Content = right; dual.UpdateLayout(); Pump();
        var leftStatus = Find<PathEllipsisTextBlock>(leftPresenter, "StatusSelection");
        Assert(leftStatus.SourceText == rightFile.FullPath && leftStatus.Text.EndsWith(rightFile.Name, StringComparison.Ordinal),
            "Tab switches display the selected tab's abbreviated path.");
    }

    private static void CheckPathAbbreviation()
    {
        var name = "報告書.txt";
        var path = @"\\server\share\" + new string('W', 40) + "\\" + name;
        var text = new PathEllipsisTextBlock { IsPath = true, SourceText = path, TextTrimming = TextTrimming.CharacterEllipsis };
        void Layout(double width)
        {
            text.Measure(new Size(width, 30));
            text.Arrange(new Rect(0, 0, width, 30));
            text.UpdateLayout();
            Pump();
        }
        Layout(260);
        Assert(text.Text == @"\\server\share\…\" + name, "UNC abbreviation keeps the share root and the full filename.");
        Layout(1200);
        Assert(text.Text == path, "Widening the status area restores the full path.");
        var longName = string.Concat(Enumerable.Repeat("e\u0301", 30)) + ".png";
        text.SourceText = @"C:\folder\" + longName;
        Layout(75);
        Assert(text.Text.StartsWith('…') && text.Text.EndsWith(".png", StringComparison.Ordinal) &&
            StringInfo.ParseCombiningCharacters(longName).Any(start => longName[start..] == text.Text[1..]),
            "When the filename itself is too wide, its suffix fits without splitting a text element.");
    }

    private static T Find<T>(DependencyObject parent, string name) where T : FrameworkElement
    {
        for (int i = 0; i < VisualTreeHelper.GetChildrenCount(parent); i++)
        {
            var child = VisualTreeHelper.GetChild(parent, i);
            if (child is T element && element.Name == name) return element;
            try { return Find<T>(child, name); } catch (KeyNotFoundException) { }
        }
        throw new KeyNotFoundException(name);
    }
    private static void Pump()
    {
        var frame = new DispatcherFrame(); Dispatcher.CurrentDispatcher.BeginInvoke(DispatcherPriority.ApplicationIdle, new Action(() => frame.Continue = false)); Dispatcher.PushFrame(frame);
    }
    private static void Wait(Func<bool> completed)
    {
        var watch = Stopwatch.StartNew(); while (!completed() && watch.ElapsedMilliseconds < 5000) { Pump(); Thread.Yield(); }
        Assert(completed(), "Async size calculation did not finish.");
    }
}

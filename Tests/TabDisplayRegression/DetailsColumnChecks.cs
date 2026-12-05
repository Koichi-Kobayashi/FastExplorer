using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Text.Json;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;

internal static partial class Program
{
    private static void SettleColumns(Func<bool> ready, string message)
    {
        var watch = Stopwatch.StartNew();
        while (!ready() && watch.Elapsed < TimeSpan.FromSeconds(10)) { Pump(); Thread.Sleep(10); }
        Assert(ready(), message);
    }
    private static ContextMenu? DetailsMenu(DataGrid grid) => (ContextMenu?)typeof(DetailsColumnBehavior)
        .GetMethod("CurrentMenu", BindingFlags.NonPublic | BindingFlags.Static)!.Invoke(null, new object[] { grid });
    private static MenuItem DetailsItem(ContextMenu menu, string id) => menu.Items.OfType<MenuItem>().Single(item => item.Uid == id);
    private static void ClickDetails(ContextMenu menu, string id) => Invoke(DetailsItem(menu, id), "OnClick");
    private static void CheckDetailsColumnPersistence(string root)
    {
        var path = Path.Combine(root, "columns.json");
        var service = FakeService(path);
        service.GetSettings().Width = 987;
        var xaml = System.Xml.Linq.XDocument.Load(Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "../../../../../FastExplorer/Views/Pages/ExplorerPage.xaml")));
        var initial = xaml.Descendants().First(element => element.Name.LocalName == "DataGrid.Columns").Elements().ToArray();
        Assert(initial.Length == DetailsColumnSetting.Defaults().Count && initial.Select(element => (string?)element.Attribute("SortMemberPath"))
            .SequenceEqual(DetailsColumnSetting.Defaults().Select(column => column.Id)), "Default IDs/order match the existing Single XAML columns");
        foreach (var element in initial)
            Assert(DetailsColumnSetting.Defaults().Single(column => column.Id == (string?)element.Attribute("SortMemberPath")).Width
                == double.Parse((string)element.Attribute("Width")!, System.Globalization.CultureInfo.InvariantCulture), "Default width matches the existing XAML definition");
        Assert(service.GetDetailsColumns().SequenceEqual(DetailsColumnSetting.Defaults()), "Legacy settings without columns use current defaults");
        var malformed = DetailsColumnSetting.Normalize(new[]
        {
            new DetailsColumnSetting { Id = "Name", IsVisible = false, Width = double.NaN, DisplayIndex = 999 },
            new DetailsColumnSetting { Id = "Size", Width = -1, DisplayIndex = 0 },
            new DetailsColumnSetting { Id = "Size", Width = 333, DisplayIndex = 0 },
            new DetailsColumnSetting { Id = "unknown", Width = 55, DisplayIndex = 2 }
        });
        Assert(malformed.Count == DetailsColumnSetting.Defaults().Count && malformed[0].Id == "Name" && malformed[0].IsVisible && malformed[0].Width == 350, "Invalid, duplicate and unknown columns are normalized and name is mandatory");
        Assert(malformed.Select(column => column.DisplayIndex).SequenceEqual(Enumerable.Range(0, DetailsColumnSetting.Defaults().Count)), "Normalized indices are unique");
        var changes = 0; service.DetailsColumnsChanged += (_, _) => changes++;
        var saved = service.GetDetailsColumns().Select(column => column.Id == "Size" ? column with { IsVisible = false, Width = 177 } : column).ToList();
        service.SetDetailsColumns(saved); service.SetDetailsColumns(saved);
        Assert(changes == 1, "Shared settings do not recursively notify identical changes");
        var restored = FakeService(path); Invoke(restored, "LoadSettings");
        var loaded = restored.GetSettings();
        Assert(loaded.Width == 987 && DetailsColumnSetting.Normalize(loaded.DetailsColumns).SequenceEqual(saved), "Column settings round-trip without erasing other settings");
        var legacy = JsonSerializer.Deserialize<WindowSettings>("{\"Width\":777}")!;
        Assert(legacy.Width == 777 && DetailsColumnSetting.Normalize(legacy.DetailsColumns).SequenceEqual(DetailsColumnSetting.Defaults()), "Old JSON remains compatible");
        foreach (var language in new[] { "ja-JP", "en-US", "de-DE", "es-ES", "fr-FR", "hi-IN", "ko-KR", "zh-Hans" })
        {
            LocalizationHelper.CurrentLanguageCode = language;
            foreach (var key in new[] { "FitDetailsColumn", "FitAllDetailsColumns", "ResetDetailsColumns", "FullPath" })
                Assert(LocalizationHelper.GetString(key) != key, "Translated column menu " + language + "/" + key);
        }
        LocalizationHelper.CurrentLanguageCode = "ja-JP";
    }

    private static void CheckDetailsColumns(string root, string theme)
    {
        var service = (WindowSettingsService)FastExplorer.App.Services.GetService(typeof(WindowSettingsService))!;
        service.SetDetailsColumns(DetailsColumnSetting.Defaults());
        var folder = Directory.CreateDirectory(Path.Combine(root, "header-menu-" + theme)).FullName;
        for (int index = 0; index < 1000; index++) File.WriteAllText(Path.Combine(folder, $"A file {index}.txt"), "");
        var vm = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
        var first = Tab("First", service); var hidden = Tab("Hidden", service);
        foreach (var tab in new[] { first, hidden })
        {
            tab.CurrentPath = ""; tab.ViewModel.CurrentPath = "";
            tab.ViewModel.IsHomePage = false; tab.ViewModel.ViewMode = ViewMode.Details;
        }
        vm.Tabs.Add(first); vm.Tabs.Add(hidden); vm.SelectedTab = first;
        var page = new ExplorerPage(vm); SetField(page, "_cachedWindowSettingsService", service);
        var window = new Window { Content = page, Width = 1200, Height = 600, Left = -10000, Top = -10000, ShowActivated = false, ShowInTaskbar = false };
        try
        {
            window.Show(); Pump();
            foreach (var split in new[] { false, true })
            {
                if (vm.IsSplitPaneEnabled != split) vm.ToggleSplitPaneCommand.Execute(null);
                foreach (var mode in new[] { TabDisplayMode.Top, TabDisplayMode.Side })
                {
                    vm.ChangeTabDisplayModeCommand.Execute(mode); Pump();
                    foreach (var tab in new[] { vm.SelectedTab, vm.SelectedLeftPaneTab, vm.SelectedRightPaneTab }.OfType<ExplorerTab>())
                    { tab.ViewModel.IsHomePage = false; tab.ViewModel.ViewMode = ViewMode.Details; }
                    Pump(); window.UpdateLayout();
                    var grids = Descendants<DataGrid>(page).Where(grid => grid.IsVisible && grid.DataContext is ExplorerTab).ToArray();
                    Assert(grids.Length == (split ? 2 : 1), "Column settings cover visible panes " + theme + "/" + mode + "/" + split);
                    var grid = grids[0];
                    DataGridColumn Column(DataGrid target, string id) => target.Columns.Single(column => column.SortMemberPath == id);
                    var model = ((ExplorerTab)grid.DataContext).ViewModel;
                    // ペイン切り替え時のフォルダー復元を待ち、表示中の一覧に実在する行を選ぶ。
                    Await(model.TryNavigateToPathAsync(folder));
                    model.SortByColumn("Name");
                    Await(model.PendingSort);
                    // ソート完了後に Dispatcher に積まれた選択の復元も済ませてから、新しく行を選ぶ。
                    Pump();
                    SettleColumns(() => grid.Items.OfType<FileSystemItem>().Any(),
                        $"The selected pane has loaded files before the header menu test ({theme}, {mode}, {split}).");
                    model.SelectedItem = grid.Items.OfType<FileSystemItem>().First();
                    Pump();
                    SettleColumns(() => grid.SelectedItem != null && ReferenceEquals(model.SelectedItem, grid.SelectedItem),
                        $"The selected file reaches the displayed list ({theme}, {mode}, {split}).");
                    var sort = (GetField(model, "_sortColumn"), GetField(model, "_sortAscending"));
                    var itemOrder = model.FilteredItemsView!.Cast<FileSystemItem>().ToArray();
                    var name = Column(grid, "Name"); var size = Column(grid, "Size");
                    Assert(name.Visibility == Visibility.Visible && name.DisplayIndex == 0 && !name.CanUserReorder, "Name is visible, first, and cannot be dragged");
                    ContextMenu Open(string id)
                    {
                        var header = Descendants<DataGridColumnHeader>(grid).First(header => header.Column == Column(grid, id));
                        var item = grid.SelectedItem;
                        Assert(item != null && ReferenceEquals(model.SelectedItem, item),
                            $"A file is still selected before opening the {id} menu ({theme}, {mode}, {split}).");
                        var e = new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Right) { RoutedEvent = Mouse.MouseUpEvent };
                        header.RaiseEvent(e);
                        Pump();
                        Assert(e.Handled && DetailsMenu(grid)?.IsOpen == true,
                            $"The {id} header opens its own menu ({theme}, {mode}, {split}).");
                        Assert(ReferenceEquals(model.SelectedItem, item) && ReferenceEquals(grid.SelectedItem, item),
                            $"The {id} header menu preserves file selection ({theme}, {mode}, {split}).");
                        return DetailsMenu(grid)!;
                    }
                    var menu = Open("Size");
                    if (!split && mode == TabDisplayMode.Top)
                    {
                        // Wait for WPF-UI's slide-in animation; capture the body
                        // rather than the shadow decorator's smaller layout bounds.
                        Thread.Sleep(200); Pump();
                        var body = (FrameworkElement)menu.Template.FindName("Border", menu);
                        var bitmap = new System.Windows.Media.Imaging.RenderTargetBitmap((int)Math.Ceiling(body.ActualWidth), (int)Math.Ceiling(body.ActualHeight), 96, 96, System.Windows.Media.PixelFormats.Pbgra32);
                        bitmap.Render(body);
                        var encoder = new System.Windows.Media.Imaging.PngBitmapEncoder();
                        encoder.Frames.Add(System.Windows.Media.Imaging.BitmapFrame.Create(bitmap));
                        using var stream = File.Create(Path.Combine(Directory.GetCurrentDirectory(), ".test-results", "detail-column-menu-" + theme + ".png"));
                        encoder.Save(stream);
                    }
                    Assert(menu.Items.OfType<MenuItem>().Count(item => item.IsCheckable) == DetailsColumnSetting.Defaults().Count, "All detail columns are enumerated");
                    Assert(DetailsItem(menu, "DetailsColumn.Name").IsChecked && !DetailsItem(menu, "DetailsColumn.Name").IsEnabled, "Name menu entry is checked and disabled");
                    Assert(!DetailsItem(menu, "DetailsColumn.FullPath").IsChecked && !DetailsItem(menu, "DetailsColumn.FullPath").IsEnabled, "Context-only full path stays unavailable in normal folders");
                    var toggle = DetailsItem(menu, "DetailsColumn.Size");
                    ClickDetails(menu, toggle.Uid);
                    // Reproduce a layout refresh between WPF's check toggle and
                    // its deferred Click event. The requested change must survive.
                    toggle.IsChecked = true;
                    Pump();
                    Assert(grids.All(target => Column(target, "Size").Visibility == Visibility.Collapsed), "Visibility is shared immediately");
                    Assert(!menu.IsOpen, "Column toggle closes the menu");
                    menu = Open("Name"); toggle = DetailsItem(menu, "DetailsColumn.Size"); ClickDetails(menu, toggle.Uid); Pump();
                    Assert(grids.All(target => Column(target, "Size").Visibility == Visibility.Visible), "Redisplay restores every pane");
                    Assert(!menu.IsOpen, "Redisplay closes the menu");
                    menu.IsOpen = false;
                    var otherWidths = grids.Skip(1).Select(target => ColumnWidth(target, "Size")).ToArray();
                    DragColumn(grid, "Size", 173);
                    Assert(ColumnWidth(grid, "Size") == 173, "Dragged width is kept locally");
                    Assert(grids.Skip(1).Select(target => ColumnWidth(target, "Size")).SequenceEqual(otherWidths), "Dragged width leaves other panes unchanged");
                    var modified = Column(grid, "LastModified"); modified.DisplayIndex = 1;
                    SettleColumns(() => service.GetDetailsColumns().Single(column => column.Id == "LastModified").DisplayIndex == 1, "Dragged order is saved");
                    Assert(grids.All(target => Column(target, "LastModified").DisplayIndex == 1), "Order synchronizes");
                    name.DisplayIndex = 3;
                    SettleColumns(() => name.DisplayIndex == 0, "Other columns cannot displace name");
                    menu = Open("Size");
                    toggle = DetailsItem(menu, "DetailsColumn.Size"); ClickDetails(menu, toggle.Uid); Pump();
                    Assert(size.Width.Value == 173 && service.GetDetailsColumns().Single(column => column.Id == "Size").Width == 100, "Hidden local width is retained without changing legacy defaults");
                    menu = Open("Name"); toggle = DetailsItem(menu, "DetailsColumn.Size"); ClickDetails(menu, toggle.Uid); Pump();
                    Assert(size.Width.Value == 173 && modified.DisplayIndex == 1, "Redisplay retains width/order");
                    menu = Open("Size"); ClickDetails(menu, "FitDetailsColumn"); Pump();
                    Assert(!menu.IsOpen, "Single-column fit closes the menu");
                    Assert(size.Width.IsAbsolute && size.Width.Value != 173 && service.GetDetailsColumns().Single(column => column.Id == "Size").Width == 100, "Fit uses the captured header column and preserves legacy width");
                    Assert(size.Width.Value >= size.MinWidth && size.Width.Value <= size.MaxWidth, "Auto-fit respects column constraints");
                    Assert(name.Width.Value == 350, "Single-column fit does not infer its target from the sort column");
                    menu = Open("Name");
                    var entry = DetailsItem(menu, "DetailsColumn.TagsText"); ClickDetails(menu, entry.Uid); Pump();
                    var hiddenWidth = Column(grid, "TagsText").Width.Value;
                    menu = Open("Name"); ClickDetails(menu, "FitAllDetailsColumns"); Pump();
                    Assert(!menu.IsOpen, "Fit-all closes the menu");
                    Assert(Column(grid, "TagsText").Width.Value == hiddenWidth, "Fit-all skips hidden columns");
                    Assert(name.Width.IsAbsolute, "Fit-all freezes the local measured width");
                    Assert(Descendants<DataGridRow>(grid).Count() < 1000, "Auto-fit preserves row virtualization");
                    menu = Open("Name"); ClickDetails(menu, "ResetDetailsColumns"); Pump();
                    Assert(!menu.IsOpen, "Reset closes the menu");
                    Assert(service.GetDetailsColumns().SequenceEqual(DetailsColumnSetting.Defaults()), "Reset persists defaults");
                    Assert(grid.Columns.All(column => column.Width.Value == DetailsColumnSetting.Defaults().Single(saved => saved.Id == column.SortMemberPath).Width), "Reset restores current view widths");
                    Assert(Equals(GetField(model, "_sortColumn"), sort.Item1) && Equals(GetField(model, "_sortAscending"), sort.Item2), "Column changes preserve tab sorting");
                    Assert(model.FilteredItemsView!.Cast<FileSystemItem>().SequenceEqual(itemOrder), "Column changes preserve the file/folder order");
                    service.SetDetailsColumns(service.GetDetailsColumns().Select(column => column with { IsVisible = column.Id == "Name" })); Pump();
                    Assert(grid.Columns.Count(column => column.Visibility == Visibility.Visible) == 1, "Name remains when all optional columns are hidden");
                    service.SetDetailsColumns(DetailsColumnSetting.Defaults()); Pump();
                    model.IsTagView = true; Pump();
                    Assert(Column(grid, "FullPath").Visibility == Visibility.Visible, "Existing tag context visibility survives");
                    model.IsTagView = false; model.IsRecycleBinView = true; Pump();
                    Assert(Column(grid, "FullPath").Visibility == Visibility.Collapsed && Column(grid, "OriginalPath").Visibility == Visibility.Visible
                        && Column(grid, "DeletedDate").Visibility == Visibility.Visible && Column(grid, "TagsText").Visibility == Visibility.Collapsed, "Existing recycle-bin context survives");
                    model.IsRecycleBinView = false; Pump();
                    service.SetGridLines(true, true); service.SetDisplayDensity(DisplayDensity.Compact); Pump();
                    Assert(grid.GridLinesVisibility == DataGridGridLinesVisibility.All && model.DisplayDensity == DisplayDensity.Compact, "Grid lines/density coexist with columns");
                }
            }
            vm.ToggleSplitPaneCommand.Execute(null); Pump();
            service.SetDetailsColumns(service.GetDetailsColumns().Select(column => column.Id == "Size" ? column with { IsVisible = false, Width = 185 } : column));
            vm.SelectedTab = hidden; hidden.ViewModel.IsHomePage = false; hidden.ViewModel.ViewMode = ViewMode.Details; Pump();
            var hiddenGrid = Descendants<DataGrid>(page).First(grid => grid.IsVisible && ReferenceEquals(grid.DataContext, hidden));
            Assert(hiddenGrid.Columns.Single(column => column.SortMemberPath == "Size").Visibility == Visibility.Collapsed
                && hiddenGrid.Columns.Single(column => column.SortMemberPath == "Size").Width.Value > 0, "Previously hidden tab receives shared visibility while retaining its local width");
        }
        finally { window.Close(); service.SetDetailsColumns(DetailsColumnSetting.Defaults()); }
    }
}


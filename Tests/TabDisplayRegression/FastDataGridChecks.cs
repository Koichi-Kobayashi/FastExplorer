using System.Diagnostics;
using System.IO;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;

internal static partial class Program
{
    private static void CheckFastDataGridDetails(Application app, WindowSettingsService service, string root)
    {
        const int files = 5_000;
        var folder = Directory.CreateDirectory(Path.Combine(root, "detail-grid")).FullName;
        Directory.CreateDirectory(Path.Combine(folder, "subfolder"));
        for (var i = 0; i < files; i++)
            File.WriteAllText(Path.Combine(folder, $"item{i}.txt"), "fixture");

        CheckLayout(app, service, "Light");
        ConfigurePageResources(app);
        var vm = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
        var tab = Tab("Detail trial", service);
        vm.Tabs.Add(tab);
        vm.SelectedTab = tab;
        tab.ViewModel.ViewMode = ViewMode.Details;
        var page = new ExplorerPage(vm);
        SetField(page, "_cachedWindowSettingsService", service);
        var window = new Window { Content = page, Width = 1000, Height = 620, ShowActivated = false, ShowInTaskbar = false };
        var experimental = Environment.GetEnvironmentVariable("FASTEXPLORER_FASTDATAGRID") == "1";
        try
        {
            window.Show();
            Pump();
            var start = Stopwatch.GetTimestamp();
            Await(tab.ViewModel.TryNavigateToPathAsync(folder));
            window.UpdateLayout();
            Pump();
            var navigationMs = Stopwatch.GetElapsedTime(start).TotalMilliseconds;
            var model = tab.ViewModel;
            var view = (System.Windows.Data.ListCollectionView)model.FilteredItemsView!;
            Assert(view.Count == files + 1, "The view contains all real fixture files and the subfolder.");
            var standard = StandardVisual();
            var alternate = FastGridVisual();
            Assert((alternate is not null) == experimental, $"Trial detail surface active: {experimental}");
            Assert((standard?.IsVisible == true) == !experimental, "Only the chosen details surface is visible.");
            if (alternate is not null)
            {
                Assert(standard?.ItemsSource is null, "An existing fallback does not observe collection updates while the trial is active.");
                var source = (IReadOnlyList<FileSystemItem>)alternate.GetType().GetProperty("ItemsSource")!.GetValue(alternate)!;
                Assert(source.Count == view.Count && ReferenceEquals(source[9], view.GetItemAt(9)), "Trial reuses the filtered and sorted indexed view.");
                var names = source.Select(item => item.Name).ToList();
                Assert(names.IndexOf("item2.txt") < names.IndexOf("item10.txt"), "The source keeps the existing natural sort.");
            }

            FrameworkElement active = alternate ?? standard!;
            var viewer = Descendants<ScrollViewer>(active).First();
            var scrollMs = new List<double>();
            var selectionMs = new List<double>();
            for (var i = 1; i <= 30; i++)
            {
                start = Stopwatch.GetTimestamp();
                viewer.ScrollToVerticalOffset(i * 31);
                window.UpdateLayout();
                Pump();
                scrollMs.Add(Stopwatch.GetElapsedTime(start).TotalMilliseconds);
                start = Stopwatch.GetTimestamp();
                if (alternate is null) standard!.SelectedIndex = i + 35;
                else alternate.GetType().GetProperty("SelectedIndex")!.SetValue(alternate, i + 35);
                window.UpdateLayout();
                Pump();
                selectionMs.Add(Stopwatch.GetElapsedTime(start).TotalMilliseconds);
                Assert(ReferenceEquals(model.SelectedItem, view.GetItemAt(i + 35)) && model.SelectedItems.Count == 1,
                    "Selection reaches the tab ViewModel and status bar.");
            }
            Assert(viewer.VerticalOffset > 0, "The chosen detail surface actually scrolled.");
            if (alternate is not null)
            {
                var previousWidth = window.Width;
                try
                {
                    window.Width = 650;
                    window.UpdateLayout();
                    Pump();
                    CheckFastGridScrollbar(viewer, alternate, model);
                }
                finally
                {
                    window.Width = previousWidth;
                    window.UpdateLayout();
                    Pump();
                }
            }
            Console.WriteLine($"DETAIL mode={(experimental ? "trial" : "standard")}, rows={view.Count}, " +
                $"navigation+layout+idle={navigationMs:F2} ms, scroll median={Median(scrollMs):F2} ms, selection median={Median(selectionMs):F2} ms");

            model.ShowFoldersOnly = true;
            Pump();
            Assert(view.Count == 1, "The existing folder-only filter still applies.");
            if (alternate is not null)
                Assert((int)alternate.GetType().GetProperty("RowCount")!.GetValue(alternate)! == 1,
                    "Filter reset reaches the indexed adapter without replacing the trial control.");
            model.ShowFoldersOnly = false;
            Pump();
            Assert(view.Count == files + 1, "The full view is restored after clearing the filter.");

            if (experimental)
            {
                CheckFastGridContextMenus(page, window, tab, FastGridVisual()!, view);
                CheckFastGridGridLinePixels(window, FastGridVisual()!, service);
                CheckDetailsTheme(app, service, standard, FastGridVisual()!, vm);
                CheckFastGridColumns(window, FastGridVisual()!, tab, view, service);
                CheckFastGridInteractions(page, window, tab, folder, FastGridVisual()!, view);
                CheckFastGridFileDragDrop(page, tab, FastGridVisual()!, folder);
                model.SetGroupBy("Name");
                Pump();
#if FASTDATAGRID_DETAILS
                Assert(FastGridVisual() is FastDataGrid.FastDataGrid
                    { ItemsSource: FastDataGrid.IFastDataGridGroupedItems { GroupHeaders.Count: > 0 } } &&
                    StandardVisual()?.IsVisible != true, "Grouping stays on the trial grid.");
#endif
                model.SetGroupBy("None");
                Pump();
                Assert(FastGridVisual() is not null, "Removing grouping reactivates the trial.");
                Await(model.TryNavigateToPathAsync(Path.Combine(folder, "subfolder")));
                Pump();
                Assert(FastGridVisual() is { } next && Descendants<ScrollViewer>(next).First().VerticalOffset == 0,
                    "Navigation to another folder starts at the top of the trial list.");
                CheckFastGridDownloadsTabSwitch(page, vm, tab, service, root);
                CheckFastGridSplitPanes(page, window, vm, tab, service, root);
#if FASTDATAGRID_DETAILS
                CheckFastGridInitialFocus(service, root);
#endif
#if FASTDATAGRID_DETAILS
                CheckFastGridVirtualViews(page, vm, tab, service, folder);
#endif
            }
            else
            {
                CheckDetailsTheme(app, service, standard, null, vm);
            }
        }
        finally
        {
            window.Close();
            tab.ViewModel.CleanupTabResources();
        }
        if (experimental)
        {
            CheckFastGridCloudStatus(service, root);
            CheckFastGridShellIcons(service, root);
        }

        DataGrid? StandardVisual() => Descendants<DataGrid>(page).SingleOrDefault(grid => grid.Name == "FileDataGrid");
        FrameworkElement? FastGridVisual() => Descendants<FrameworkElement>(page)
            .SingleOrDefault(element => AutomationProperties.GetAutomationId(element) == "FastDataGridTrial");
        static double Median(List<double> times) => times.Order().ElementAt(times.Count / 2);
    }

    private static void CheckFastGridScrollbar(ScrollViewer viewer, FrameworkElement grid, ExplorerViewModel model)
    {
        var bar = (ScrollBar)viewer.Template.FindName("PART_HorizontalScrollBar", viewer);
        Assert(bar.IsVisible && bar.Maximum > 0, "The detail grid has a visible horizontal scrollbar.");
        var thumb = Descendants<Thumb>(bar).Single();
        var point = thumb.TranslatePoint(new Point(thumb.ActualWidth / 2, thumb.ActualHeight / 2), grid);
        Assert(HitsControl(grid.InputHitTest(point) as DependencyObject, thumb),
            "The horizontal scrollbar thumb receives mouse input.");
        Assert(!(bool)grid.GetType().GetMethod("IsBodyPoint")!.Invoke(grid, [point])!,
            "The horizontal scrollbar is outside the file selection area.");

        var selected = model.SelectedItems.ToArray();
        thumb.RaiseEvent(new DragStartedEventArgs(0, 0) { RoutedEvent = Thumb.DragStartedEvent });
        thumb.RaiseEvent(new DragDeltaEventArgs(30, 0) { RoutedEvent = Thumb.DragDeltaEvent });
        thumb.RaiseEvent(new DragCompletedEventArgs(30, 0, false) { RoutedEvent = Thumb.DragCompletedEvent });
        Pump();
        Assert(viewer.HorizontalOffset > 0 && model.SelectedItems.SequenceEqual(selected),
            "Dragging the horizontal scrollbar scrolls without changing the selected files.");
        viewer.ScrollToHorizontalOffset(0);
        Pump();
    }

#if FASTDATAGRID_DETAILS
    private static void CheckFastGridVirtualViews(ExplorerPage page, ExplorerPageViewModel owner,
        ExplorerTab normal, WindowSettingsService service, string folder)
    {
        var tab = Tab("Virtual views", service);
        var model = tab.ViewModel;
        model.ViewMode = ViewMode.Details;
        owner.Tabs.Add(tab);
        owner.SelectedTab = tab;
        try
        {
            Await(model.TryNavigateToPathAsync(folder));
            Pump();
            var normalGrid = Trial();
            model.IsRecycleBinView = true;
            Pump();
            var recycle = Trial();
            Assert(!ReferenceEquals(normalGrid, recycle) &&
                recycle.Columns.Any(column => column.AutomationId == "original") &&
                recycle.Columns.Any(column => column.AutomationId == "deleted"),
                "Recycle Bin uses its own location and deletion columns.");
            int confirmationRequests = 0;
            model.ConfirmRecycleBinDeletionOverride = _ =>
            {
                confirmationRequests++;
                return Task.FromResult(false);
            };
            recycle.SelectedIndex = 0;
            Keyboard.Focus(recycle);
            Pump();
            var delete = new KeyEventArgs(Keyboard.PrimaryDevice, PresentationSource.FromVisual(recycle)!, 0, Key.Delete)
                { RoutedEvent = Keyboard.PreviewKeyDownEvent };
            recycle.RaiseEvent(delete);
            Pump();
            Assert(delete.Handled && confirmationRequests == 1 && recycle.SelectedIndex == 0,
                "Delete uses Recycle Bin confirmation and cancel keeps the selected entry.");
            model.IsRecycleBinView = false;
            model.IsTagView = true;
            Pump();
            var tags = Trial();
            Assert(tags.Columns.Any(column => column.AutomationId == "path") &&
                tags.Columns.All(column => column.AutomationId != "deleted"),
                "Tag results show the full path and use their own column set.");
            model.IsTagView = false;

            var server = new FileSystemItem { Name = "MockServer", FullPath = @"\\MockServer",
                IsDirectory = true, Kind = FileSystemItemKind.NetworkComputer };
            var share = new FileSystemItem { Name = "Share", FullPath = @"\\MockServer\Share",
                IsDirectory = true, Kind = FileSystemItemKind.NetworkShare };
            model.NetworkItemsLoader = (path, _) => Task.FromResult<IReadOnlyList<FileSystemItem>>(
                NetworkBrowserService.IsRoot(path) ? [server] : [share]);
            model.ViewMode = ViewMode.Content;
            Await(model.NavigateToDirectoryAsync(NetworkBrowserService.RootPath));
            Pump();
            var network = Trial();
            Assert(network.RowCount == 1 && network.Columns.Count == 1 &&
                network.ItemsSource is FastDataGrid.IFastDataGridGroupedItems { GroupHeaders.Count: 1 },
                "Network root uses the category headings and a single name column.");
            Assert(!Descendants<ListView>(page).Any(list => list.IsVisible && ReferenceEquals(list.DataContext, tab)),
                "The trial network grid is the only visible listing.");
            model.ViewMode = ViewMode.Details;
            Await(model.NavigateToItemCommand.ExecuteAsync(server));
            Pump();
            Assert(Trial() is { RowCount: 1 } shares && shares.ItemsSource is IReadOnlyList<FileSystemItem> items && ReferenceEquals(items[0], share),
                "Opening a network computer displays its shares in the trial.");
        }
        finally
        {
            owner.SelectedTab = normal;
            owner.Tabs.Remove(tab);
            Pump();
        }

        FastDataGrid.FastDataGrid Trial() => Descendants<FastDataGrid.FastDataGrid>(page)
            .Single(grid => grid.IsVisible && ReferenceEquals(grid.DataContext, tab));
    }

#endif

    private static void CheckFastGridDownloadsTabSwitch(ExplorerPage page, ExplorerPageViewModel vm,
        ExplorerTab normal, WindowSettingsService service, string root)
    {
        var directory = Directory.CreateDirectory(Path.Combine(root, "downloads-switch-fixture")).FullName;
        File.WriteAllText(Path.Combine(directory, "download.txt"), "fixture");
        var downloads = Tab("Grouped downloads", service);
        downloads.ViewModel.ViewMode = ViewMode.Details;
        Await(downloads.ViewModel.TryNavigateToPathAsync(directory));
        // 一時フォルダーで実際のダウンロード表示と同じ日付グループを使う。
        downloads.ViewModel.IsDownloadsView = true;
        var downloadsView = (System.Windows.Data.ListCollectionView)downloads.ViewModel.FilteredItemsView!;
        Assert(downloads.ViewModel.IsGroupingEnabled && downloadsView.GroupDescriptions.Count == 1,
            "The downloads fixture uses the Downloads date grouping.");

        var previousMode = vm.TabDisplayMode;
        vm.Tabs.Add(downloads);
        vm.ChangeTabDisplayModeCommand.Execute(TabDisplayMode.Side);
        Pump();
        var strip = Descendants<FastExplorer.Controls.SideTabStrip>(page).Single(strip => strip.IsVisible);
        var list = (ListBox)strip.FindName("TabList");
        var logicalTreeErrors = 0;
        EventHandler<System.Runtime.ExceptionServices.FirstChanceExceptionEventArgs> watch = (_, args) =>
        {
            if (args.Exception is InvalidOperationException &&
                args.Exception.StackTrace?.Contains("FrameworkElement.RemoveLogicalChild", StringComparison.Ordinal) == true)
                logicalTreeErrors++;
        };
        AppDomain.CurrentDomain.FirstChanceException += watch;
        try
        {
            Assert(FastGridVisible(), "The normal tab starts on the trial grid.");
            Select(downloads);
            Pump();
            Assert(logicalTreeErrors == 0, "Switching side tabs must not remove the trial grid during WPF's inherited-data walk.");
#if FASTDATAGRID_DETAILS
            var grid = Descendants<FastDataGrid.FastDataGrid>(page).Single(grid => grid.IsVisible);
            Assert(ReferenceEquals(vm.SelectedTab, downloads) && grid.ItemsSource is FastDataGrid.IFastDataGridGroupedItems,
                "Grouped Downloads is displayed by the trial.");
            var groups = (FastDataGrid.IFastDataGridGroupedItems)grid.ItemsSource!;
            Assert(groups.GroupHeaders is [{ FirstRow: 0, IsExpanded: true, SelectionLabel: "(1)" }] && grid.RowCount == 1,
                "Downloads starts expanded with its date heading.");
            grid.SetGroupExpanded(0, false);
            Assert(grid.RowCount == 0 && groups.GroupHeaders is [{ IsExpanded: false }], "Collapse retains the date heading.");
            grid.SetGroupExpanded(0, true);
            Assert(grid.RowCount == 1 && groups.GroupHeaders is [{ IsExpanded: true }], "Expand restores the download.");
#endif

            Select(normal);
            Pump();
            Assert(ReferenceEquals(vm.SelectedTab, normal) && FastGridVisible(), "Returning to the normal tab restores the trial.");
            Select(downloads);
            Select(normal);
            Pump();
            Assert(logicalTreeErrors == 0 && ReferenceEquals(vm.SelectedTab, normal) && FastGridVisible(),
                "Two switches before dispatch settle on the latest tab.");
        }
        finally
        {
            AppDomain.CurrentDomain.FirstChanceException -= watch;
            vm.SelectedTab = normal;
            vm.Tabs.Remove(downloads);
            vm.ChangeTabDisplayModeCommand.Execute(previousMode);
            Pump();
        }

        void Select(ExplorerTab tab) => list.SetCurrentValue(System.Windows.Controls.Primitives.Selector.SelectedItemProperty, tab);
        bool FastGridVisible() => Descendants<FrameworkElement>(page).Any(element => element.IsVisible &&
            AutomationProperties.GetAutomationId(element) == "FastDataGridTrial");
    }
}

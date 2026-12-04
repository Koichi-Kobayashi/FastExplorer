using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;

internal static partial class Program
{
    private static void CheckCloudStatusColumns(string root, string theme, bool includeSplit = true)
    {
        var service = (WindowSettingsService)FastExplorer.App.Services.GetService(typeof(WindowSettingsService))!;
        service.SetDetailsColumns(DetailsColumnSetting.Defaults());
        var vm = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service);
        var cloud = Tab("Cloud", service); var normal = Tab("Ordinary", service);
        var cloudPath = Directory.CreateDirectory(Path.Combine(root, "CloudFixture", theme)).FullName;
        var normalPath = Directory.CreateDirectory(Path.Combine(root, "OrdinaryFixture", theme)).FullName;
        Directory.CreateDirectory(Path.Combine(cloudPath, "Documents"));
        // 空の一覧では標準グリッドが一部のヘッダーを実体化しないため、実ファイルを読み込む。
        foreach (var (tab, folder) in new[] { (cloud, cloudPath), (normal, normalPath) })
        {
            var file = Path.Combine(folder, "fixture.txt");
            File.WriteAllText(file, "fixture");
            var session = new CloudStatusSession(() => Task.FromResult<IReadOnlyList<(string, string)>>([("Personal", cloudPath)]),
                new CloudStatusCache(path => CloudStatusResult.FromShell(path, 0, 19, (uint)CloudItemState.OnlineOnly)));
            SetField(tab.ViewModel, "_cloudStatus", session);
            tab.CurrentPath = tab.ViewModel.CurrentPath = folder;
            tab.ViewModel.IsHomePage = false;
            tab.ViewModel.ViewMode = ViewMode.Details;
            tab.ViewModel.Items.Add(new FileSystemItem { Name = Path.GetFileName(file), FullPath = file });
        }
        vm.Tabs.Add(cloud); vm.Tabs.Add(normal); vm.SelectedTab = cloud;
        var page = new ExplorerPage(vm); SetField(page, "_cachedWindowSettingsService", service);
        var window = new Window { Content = page, Width = 1200, Height = 600, Left = -10000, Top = -10000, ShowActivated = false, ShowInTaskbar = false };
        try
        {
            window.Show(); Pump();
            foreach (var mode in new[] { TabDisplayMode.Top, TabDisplayMode.Side })
            {
                vm.ChangeTabDisplayModeCommand.Execute(mode);
                foreach (var selected in new[] { normal, cloud })
                {
                    vm.SelectedTab = selected; Pump();
                    var grid = Descendants<DataGrid>(page).Single(g => g.IsVisible && ReferenceEquals(g.DataContext, selected));
                    var column = grid.Columns.Single(c => c.SortMemberPath == "CloudStatus");
                    Assert(column.Visibility == (ReferenceEquals(selected, cloud) ? Visibility.Visible : Visibility.Collapsed), "Single cloud eligibility " + mode + "/" + theme);
                    Assert(!column.CanUserSort && column.MinWidth == 40 && column.DisplayIndex == 1, "Cloud status column sizing, order and disabled sorting");
                }
            }
            if (!includeSplit) return;
            vm.Tabs.Remove(normal); vm.RightPaneTabs.Add(normal); vm.SelectedRightPaneTab = normal;
            vm.ToggleSplitPaneCommand.Execute(null); Pump();
            foreach (var mode in new[] { TabDisplayMode.Top, TabDisplayMode.Side })
            {
                vm.ChangeTabDisplayModeCommand.Execute(mode); Pump();
                var grids = Descendants<DataGrid>(page).Where(g => g.IsVisible && g.DataContext is ExplorerTab).ToArray();
                Assert(grids.Length == 2, "Both split detail grids exist " + mode);
                foreach (var grid in grids)
                {
                    var tab = (ExplorerTab)grid.DataContext;
                    Assert(grid.Columns.Single(c => c.SortMemberPath == "CloudStatus").Visibility ==
                        (ReferenceEquals(tab, cloud) ? Visibility.Visible : Visibility.Collapsed), "Split independently binds current tab " + mode + "/" + theme);
                }
                var cloudGrid = grids.Single(g => ReferenceEquals(g.DataContext, cloud));
                var cloudFolder = cloud.ViewModel.CurrentPath;
                var status = cloudGrid.Columns.Single(column => column.SortMemberPath == "CloudStatus");
                if (!Descendants<DataGridColumnHeader>(cloudGrid).Any(header => header.Column == status))
                {
                    // 列仮想化中は対象セルを表示してからヘッダーを操作する。
                    cloudGrid.ScrollIntoView(cloudGrid.Items[0], status);
                    SettleColumns(() => Descendants<DataGridColumnHeader>(cloudGrid).Any(header => header.Column == status),
                        "The split OneDrive header is realized before resizing.");
                }
                DragColumn(cloudGrid, "CloudStatus", 87);
                Assert(ColumnWidth(grids.Single(g => ReferenceEquals(g.DataContext, normal)), "CloudStatus") == 56, "Cloud width edit does not affect the ordinary pane");
                service.SetDetailsColumns(service.GetDetailsColumns().Select(c => c.Id == "CloudStatus" ? c with { IsVisible = false, Width = 87 } : c)); Pump();
                Assert(grids.All(g => g.Columns.Single(c => c.SortMemberPath == "CloudStatus").Visibility == Visibility.Collapsed), "User hide overrides OneDrive context");
                service.SetDetailsColumns(DetailsColumnSetting.Defaults()); Pump();
                cloud.ViewModel.CurrentPath = cloudPath + "Backup"; Pump();
                Assert(grids.All(g => g.Columns.Single(c => c.SortMemberPath == "CloudStatus").Visibility == Visibility.Collapsed), "Similar path is not OneDrive");
                cloud.ViewModel.CurrentPath = Path.Combine(cloudPath, "Documents"); Pump();
                Assert(grids.Single(g => ReferenceEquals(g.DataContext, cloud)).Columns.Single(c => c.SortMemberPath == "CloudStatus").Visibility == Visibility.Visible, "Child path restores eligibility");
                cloud.ViewModel.CurrentPath = cloudFolder;
                SettleColumns(() => ColumnWidth(cloudGrid, "CloudStatus") == 87, "Returning restores the saved cloud width after hiding it");
            }
        }
        finally { window.Close(); cloud.ViewModel.CleanupTabResources(); normal.ViewModel.CleanupTabResources(); service.SetDetailsColumns(DetailsColumnSetting.Defaults()); }
    }
}

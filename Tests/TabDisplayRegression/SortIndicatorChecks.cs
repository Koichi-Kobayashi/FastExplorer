using System.ComponentModel;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using FluentIcons.Wpf;
using FluentIcons.Common;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;

internal static partial class Program
{
    private static void CheckSortIndicators(string root, WindowSettingsService service, string theme)
    {
        foreach (bool split in new[] { false, true })
        foreach (var placement in new[] { TabDisplayMode.Top, TabDisplayMode.Side })
        {
            var vm = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: service) { TabDisplayMode = placement };
            var first = Tab("sort", service); vm.Tabs.Add(first); vm.SelectedTab = first;
            if (split) vm.ToggleSplitPaneCommand.Execute(null);
            var tabs = split ? new[] { vm.SelectedLeftPaneTab!, vm.SelectedRightPaneTab! } : [first];
            foreach (var tab in tabs)
            {
                tab.ViewModel.IsHomePage = false; tab.ViewModel.ViewMode = ViewMode.Details;
                tab.ViewModel.Items.Clear();
                for (int i = 0; i < 12; i++) tab.ViewModel.Items.Add(new FileSystemItem {
                    Name = $"file-{i}", FullPath = $"C:\\sort\\{i:00}", Size = 12 - i,
                    Extension = i % 2 == 0 ? ".txt" : ".csv", IsDirectory = i < 2,
                    LastModified = new DateTime(2026, 1, 1).AddDays(i),
                    DeletedDate = new DateTime(2026, 2, 1).AddDays(i),
                    OriginalPath = $"C:\\original\\{12 - i:00}", TagsText = $"tag-{12 - i:00}"
                });
            }
            var page = new ExplorerPage(vm); SetField(page, "_cachedWindowSettingsService", service);
            var window = new Window { Content = page, Width = 1200, Height = 600, Left = -10000, Top = -10000, ShowActivated = false, ShowInTaskbar = false };
            try
            {
                window.Show(); Pump();
                var grids = Descendants<DataGrid>(page).Where(g => g.IsVisible && tabs.Contains(g.DataContext as ExplorerTab)).ToArray();
                Assert(grids.Length == tabs.Length, $"Sort indicators: {theme}/{split}/{placement} has all panes");
                void Check(DataGrid grid)
                {
                    var model = ((ExplorerTab)grid.DataContext).ViewModel;
                    foreach (var column in grid.Columns)
                    {
                        ListSortDirection? expected = column.CanUserSort && column.SortMemberPath == model.SortColumn
                            ? (model.SortAscending ? ListSortDirection.Ascending : ListSortDirection.Descending) : null;
                        Assert(column.SortDirection == expected, "Column tracks actual comparison settings: " + column.SortMemberPath);
                    }
                    grid.UpdateLayout(); Pump();
                    foreach (var header in Descendants<DataGridColumnHeader>(grid).Where(h => h.Column != null && h.IsVisible))
                    {
                        header.ApplyTemplate();
                        var icon = header.Template.FindName("SortIcon", header) as FluentIcon;
                        Assert(icon != null, $"Real header uses FluentIcon: {header.Column.SortMemberPath}, loaded={header.IsLoaded}, local={header.ReadLocalValue(Control.TemplateProperty)}");
                        Assert(icon!.Visibility == (header.Column.SortDirection.HasValue ? Visibility.Visible : Visibility.Collapsed), "Only sorted headers show an icon");
                        if (icon.Visibility == Visibility.Visible)
                        {
                            Assert(icon.Icon == (header.Column.SortDirection == ListSortDirection.Ascending ? Icon.CaretUp : Icon.CaretDown),
                                "FluentIcon points in the actual sort direction");
                            Assert(icon.IconVariant == IconVariant.Filled, "Use the filled Fluent caret");
                        }
                    }
                }
                foreach (var grid in grids) Check(grid);
                foreach (var grid in grids)
                {
                    var model = ((ExplorerTab)grid.DataContext).ViewModel;
                    var selected = model.Items[5]; model.SelectedItem = selected;
                    foreach (var column in grid.Columns.Where(c => c.CanUserSort))
                    {
                        // Start with another column so the first click is ascending.
                        model.SortByColumn(column.SortMemberPath == "Name" ? "Size" : "Name");
                        foreach (bool ascending in new[] { true, false })
                        {
                            var args = new DataGridSortingEventArgs(column);
                            Invoke(page, "FileDataGrid_Sorting", grid, args);
                            Await(model.PendingSort); Pump();
                            Assert(args.Handled && model.SortAscending == ascending, "Header keeps the existing toggle rule");
                            Assert(model.SelectedItem == selected, "Sorting retains the selected item");
                            if (model.SortColumn == "Name")
                            {
                                var folders = ascending ? new[] { 0, 1 } : new[] { 1, 0 };
                                var files = ascending ? Enumerable.Range(2, 10) : Enumerable.Range(2, 10).Reverse();
                                Assert(model.Items.Select(item => item.Name).SequenceEqual(folders.Concat(files).Select(i => $"file-{i}")),
                                    "Header clicks use natural name order in each pane, retaining folder priority");
                            }
                            var comparison = (Comparison<FileSystemItem>)typeof(ExplorerViewModel).GetMethod("CreateItemComparison",
                                System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance)!.Invoke(model, null)!;
                            Assert(model.Items.Zip(model.Items.Skip(1), (a, b) => comparison(a, b) <= 0).All(v => v),
                                "Actual order agrees with the indicated column and direction");
                            Check(grid);
                            foreach (var other in grids.Where(g => g != grid)) Check(other);
                        }
                    }
                    model.SortByColumn("Descending"); Await(model.PendingSort); Check(grid);
                    model.SortByColumn("Ascending"); Await(model.PendingSort); Check(grid);
                    var size = grid.Columns.Single(c => c.SortMemberPath == "Size");
                    model.SortByColumn("Size"); Await(model.PendingSort);
                    size.Width = size.MinWidth; size.DisplayIndex = 2; grid.UpdateLayout(); Check(grid);
                    // Reusing the visual for another tab must not retain the previous indicator.
                    var original = grid.DataContext;
                    var replacement = Tab("replacement", service);
                    replacement.ViewModel.SortByColumn("LastModified");
                    replacement.ViewModel.SortByColumn("Descending");
                    grid.DataContext = replacement; Pump(); Check(grid);
                    grid.DataContext = original; Pump(); Check(grid);
                    replacement.ViewModel.SortByColumn("Name"); Check(grid);
                    var folder = System.IO.Path.Combine(root, "sort-indicator-fixture");
                    System.IO.Directory.CreateDirectory(folder);
                    var file = System.IO.Path.Combine(folder, "before.txt");
                    System.IO.File.WriteAllText(file, "sort fixture");
                    Await(model.TryNavigateToPathAsync(folder)); Pump(); Check(grid);
                    model.SearchText = "before"; Pump(); Check(grid);
                    model.SearchText = ""; Pump(); Check(grid);
                    System.IO.File.Move(file, System.IO.Path.Combine(folder, "after.txt"), true);
                    Await(model.Refresh()); Pump(); Check(grid);
                    System.IO.File.Delete(System.IO.Path.Combine(folder, "after.txt"));
                    Await(model.Refresh()); Pump(); Check(grid);
                }
                window.Content = null; Pump(); window.Content = page; Pump();
                foreach (var grid in Descendants<DataGrid>(page).Where(g => g.IsVisible && g.DataContext is ExplorerTab)) Check(grid);
                Console.WriteLine($"PASS sort indicators {theme}/{(split ? "Split" : "Single")}/{placement}");
            }
            finally { window.Close(); Pump(); }
        }
    }
}

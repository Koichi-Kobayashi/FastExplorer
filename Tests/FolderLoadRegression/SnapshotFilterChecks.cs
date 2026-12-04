using System.Collections.Specialized;
using System.ComponentModel;
using System.IO;
using System.Windows.Controls;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;

internal static partial class Program
{
    private static void CheckSnapshotFilters(Action<string, Action> audit, WindowSettingsService settings)
    {
        var destination = Path.Combine(Root, "filter-snapshot");
        var latest = Path.Combine(Root, "filter-latest");
        Directory.CreateDirectory(destination); Directory.CreateDirectory(latest);
        File.WriteAllText(Path.Combine(latest, "latest.txt"), "latest");
        for (int i = 0; i < 1001; i++)
        {
            string path = Path.Combine(destination, $"item-{i:0000}");
            if (i % 5 == 0) Directory.CreateDirectory(path);
            else File.WriteAllText(path, "data");
        }
        File.SetAttributes(Path.Combine(destination, "item-0001"), FileAttributes.Hidden);
        void Cleanup(ExplorerViewModel vm) => typeof(ExplorerViewModel).GetMethod("CleanupTabResources", Private)!.Invoke(vm, null);
        foreach (string filter in new[] { "search", "hidden", "files", "folders", "sorted-search" })
            audit("snapshot notification applies deferred " + filter + " before select-all", () =>
            {
                var vm = new NavigationSnapshotProbe(settings) { IsHomePage = false, ShowHiddenFiles = false };
                var grid = new DataGrid { ItemsSource = vm.FilteredItemsView, CanUserAddRows = false,
                    SelectionMode = DataGridSelectionMode.Extended, SelectionUnit = DataGridSelectionUnit.FullRow };
                grid.Measure(new System.Windows.Size(600, 300)); grid.Arrange(new System.Windows.Rect(0, 0, 600, 300)); grid.UpdateLayout();
                bool changed = false;
                if (filter == "sorted-search") vm.FilteredItemsView!.SortDescriptions.Add(new SortDescription(nameof(FileSystemItem.Name), ListSortDirection.Descending));
                vm.Items.CollectionChanged += (_, e) =>
                {
                    if (changed || e.Action != NotifyCollectionChangedAction.Reset || vm.Items.Count != 1001) return;
                    changed = true;
                    switch (filter)
                    {
                        case "search": vm.SearchText = "item-0002"; break;
                        case "sorted-search": vm.SearchText = "item-00"; break;
                        case "hidden": vm.ShowHiddenFiles = true; break;
                        case "files": vm.ShowFilesOnly = true; break;
                        case "folders": vm.ShowFoldersOnly = true; break;
                    }
                };
                try
                {
                    Run(vm.NavigateToDirectoryAsync(destination));
                    var expected = vm.Items.Where(item => (vm.ShowHiddenFiles || !item.IsHidden) &&
                        (!vm.ShowFilesOnly || !item.IsDirectory) && (!vm.ShowFoldersOnly || item.IsDirectory) &&
                        (vm.SearchText.Length == 0 || item.Name.Contains(vm.SearchText))).ToArray();
                    var actual = vm.FilteredItemsView!.Cast<FileSystemItem>().ToArray();
                    Assert(changed && vm.Items.Count == 1001 && actual.ToHashSet().SetEquals(expected),
                        $"Deferred {filter} lost: expected {expected.Length}, actual {actual.Length}.");
                    grid.SelectAll();
                    Assert(grid.SelectedItems.Cast<FileSystemItem>().ToHashSet().SetEquals(expected), $"SelectAll must use the new filter immediately after publication: selected={grid.SelectedItems.Count}, control={grid.Items.Count}, expected={expected.Length}.");
                    Assert(grid.EnableRowVirtualization, "Filter repair must preserve virtualization.");
                    if (filter == "sorted-search") Assert(actual.Select(i => i.Name).SequenceEqual(expected.Select(i => i.Name).OrderDescending(StringComparer.Ordinal)), "Deferred filter must preserve view sort.");
                }
                finally { grid.ItemsSource = null; Cleanup(vm); }
            });

        audit("filter change and reentrant navigation preserve the latest snapshot", () =>
        {
            var vm = new NavigationSnapshotProbe(settings) { IsHomePage = false };
            Task? newer = null; bool changed = false;
            vm.Items.CollectionChanged += (_, e) =>
            {
                if (changed || e.Action != NotifyCollectionChangedAction.Reset || vm.Items.Count != 1001) return;
                changed = true; vm.SearchText = "obsolete-filter";
                newer = vm.NavigateToDirectoryAsync(latest); vm.SearchText = "latest";
            };
            try
            {
                Run(vm.NavigateToDirectoryAsync(destination)); Assert(newer != null, "Newer navigation must be exercised."); Run(newer!);
                Assert(vm.CurrentPath == latest && vm.Items.Count == 1 && vm.FilteredItemsView!.Cast<FileSystemItem>().Single().Name == "latest.txt", "An obsolete filter flush must not overwrite the new folder/filter.");
            }
            finally { Cleanup(vm); }
        });
        audit("filter refresh reentrancy cannot finish an obsolete publication", () =>
        {
            var vm = new NavigationSnapshotProbe(settings) { IsHomePage = false };
            bool changed = false, redirected = false; Task? newer = null;
            vm.Items.CollectionChanged += (_, e) =>
            {
                if (!changed && e.Action == NotifyCollectionChangedAction.Reset && vm.Items.Count == 1001)
                { changed = true; vm.SearchText = "item-0002"; }
            };
            ((INotifyCollectionChanged)vm.FilteredItemsView!).CollectionChanged += (_, _) =>
            {
                if (changed && !redirected && vm.FilteredItemsView!.Cast<FileSystemItem>().Count() == 1)
                { redirected = true; newer = vm.NavigateToDirectoryAsync(latest); vm.SearchText = "latest"; }
            };
            try
            {
                Run(vm.NavigateToDirectoryAsync(destination)); Assert(newer != null, "Filter repair must trigger the view observer."); Run(newer!);
                Assert(vm.CurrentPath == latest && vm.Items.Single().Name == "latest.txt" && !vm.IsLoading, "Filter-view reentrancy must retain the newest loading state and rows.");
            }
            finally { Cleanup(vm); }
        });
        audit("cancelled old acquisition cannot apply deferred filters to newer rows", () =>
        {
            var vm = new NavigationSnapshotProbe(settings) { IsHomePage = false, BlockMetadata = true };
            vm.SortByColumn(nameof(FileSystemItem.TagsText));
            Task? older = null;
            try
            {
                older = vm.NavigateToDirectoryAsync(destination); Run(vm.Entered.Task);
                vm.SearchText = "obsolete-filter"; vm.BlockMetadata = false;
                var newer = vm.NavigateToDirectoryAsync(latest); vm.SearchText = "latest"; Run(newer); vm.Release.TrySetResult(); Run(older);
                Assert(vm.CurrentPath == latest && vm.Items.Single().Name == "latest.txt" && vm.FilteredItemsView!.Cast<FileSystemItem>().Count() == 1, "Cancelled acquisition must not refresh/publish old data or conditions.");
            }
            finally { vm.Release.TrySetResult(); if (older != null) Run(older); Cleanup(vm); }
        });
    }
}

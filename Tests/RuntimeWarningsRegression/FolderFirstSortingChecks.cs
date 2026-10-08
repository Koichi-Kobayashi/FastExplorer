using System.Reflection;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;

internal static partial class Program
{
    private static void CheckFolderFirstSorting()
    {
        var flags = BindingFlags.Instance | BindingFlags.NonPublic;
        var type = typeof(ExplorerViewModel);
        int checks = 0;
        var errors = new List<string>();
        void Verify(bool safe, string issue) { checks++; if (!safe) errors.Add(issue); }
        var vm = new ExplorerViewModel(new FileSystemService((_, _) => { }));
        var rows = new[]
        {
            new FileSystemItem { Name = "ZZZFolder", FullPath = @"C:\sorting\ZZZFolder", IsDirectory = true },
            new FileSystemItem { Name = "aaa.txt", FullPath = @"C:\sorting\aaa.txt", Size = 10, Extension = ".txt" },
            new FileSystemItem { Name = "AAAFolder", FullPath = @"C:\sorting\AAAFolder", IsDirectory = true },
            new FileSystemItem { Name = "zzz.txt", FullPath = @"C:\sorting\zzz.txt", Size = 20, Extension = ".txt" },
            new FileSystemItem { Name = "BBBFolder", FullPath = @"C:\sorting\BBBFolder", IsDirectory = true },
            new FileSystemItem { Name = "bbb.txt", FullPath = @"C:\sorting\bbb.txt", Size = 10, Extension = ".txt" },
        };
        foreach (var view in new[] { "ordinary", "downloads", "recycle" })
        foreach (var column in new[] { "Name", "Size", "Extension", "LastModified", "DeletedDate" })
        foreach (bool ascending in new[] { true, false })
        foreach (var method in new[] { "SortItemList", "SortItemListParallel" })
        {
            vm.IsDownloadsView = view == "downloads"; vm.IsRecycleBinView = view == "recycle";
            type.GetField("_sortColumn", flags)!.SetValue(vm, column);
            type.GetField("_sortAscending", flags)!.SetValue(vm, ascending);
            var items = rows.Reverse().ToList();
            type.GetMethod(method, flags)!.Invoke(vm, [items]);
            Verify(items.Take(3).All(item => item.IsDirectory) && items.Skip(3).All(item => !item.IsDirectory), $"Folder priority failed: {view}/{column}/{ascending}/{method}.");
            string[] directoryNames = ascending ? ["AAAFolder", "BBBFolder", "ZZZFolder"] : ["ZZZFolder", "BBBFolder", "AAAFolder"];
            Verify(items.Where(item => item.IsDirectory).Select(item => item.Name).SequenceEqual(directoryNames), $"Equal column values were not stabilized by folder name: {column}/{ascending}/{method}.");
            string[] fileNames = ascending ? ["aaa.txt", "bbb.txt", "zzz.txt"] : ["zzz.txt", "bbb.txt", "aaa.txt"];
            Verify(items.Where(item => !item.IsDirectory).Select(item => item.Name).SequenceEqual(fileNames), $"Within-file comparison/tie ordering failed: {column}/{ascending}/{method}.");
        }
        vm.IsRecycleBinView = false; vm.IsDownloadsView = false;
        type.GetField("_sortColumn", flags)!.SetValue(vm, "Name"); type.GetField("_sortAscending", flags)!.SetValue(vm, true);
        var legacyNames = new List<FileSystemItem> { new() { Name = "file2" }, new() { Name = "file10" }, new() { Name = "FILE1" } };
        type.GetMethod("SortItemList", flags)!.Invoke(vm, [legacyNames]);
        Verify(legacyNames.Select(item => item.Name).SequenceEqual(new[] { "FILE1", "file10", "file2" }), "Existing ordinal, case-insensitive name comparison changed.");
        int[] days = [2, 3, 3, 1, 1, 2];
        for (int i = 0; i < rows.Length; i++) rows[i].LastModified = rows[i].DeletedDate = new DateTime(2026, 1, days[i]);
        foreach (var column in new[] { "LastModified", "DeletedDate" })
        foreach (bool ascending in new[] { true, false })
        foreach (var method in new[] { "SortItemList", "SortItemListParallel" })
        {
            type.GetField("_sortColumn", flags)!.SetValue(vm, column); type.GetField("_sortAscending", flags)!.SetValue(vm, ascending);
            var items = rows.ToList(); type.GetMethod(method, flags)!.Invoke(vm, [items]);
            string[] expected = ascending ? ["BBBFolder", "ZZZFolder", "AAAFolder", "zzz.txt", "bbb.txt", "aaa.txt"] :
                ["AAAFolder", "ZZZFolder", "BBBFolder", "aaa.txt", "bbb.txt", "zzz.txt"];
            Verify(items.Select(item => item.Name).SequenceEqual(expected), "Date comparison did not order each group by the selected timestamp.");
        }
        if (errors.Count > 0) throw new InvalidOperationException(string.Join(Environment.NewLine, errors));
        Console.WriteLine($"PASS: {checks} sorting checks across all supported columns, directions, views, both sort paths and existing name comparison.");
    }

    private static void CheckSortingUpdates()
    {
        var vm = new ExplorerViewModel(new FileSystemService((_, _) => { }));
        var other = new ExplorerViewModel(new FileSystemService((_, _) => { }));
        var folder = new FileSystemItem { Name = "ZZZFolder", FullPath = @"C:\sorting\ZZZFolder", IsDirectory = true };
        var file = new FileSystemItem { Name = "aaa.txt", FullPath = @"C:\sorting\aaa.txt", Extension = ".txt", Size = 10 };
        vm.Items.Add(file); vm.Items.Add(folder); other.Items.Add(file); other.Items.Add(folder);
        var grid = new System.Windows.Controls.DataGrid { ItemsSource = vm.FilteredItemsView, CanUserAddRows = false, SelectionMode = System.Windows.Controls.DataGridSelectionMode.Extended };
        grid.SelectedItems.Add(file);
        foreach (var column in new[] { "Name", "DateModified", "Size", "Type", "DeletedDate", "DateCreated" })
        foreach (var direction in new[] { "Ascending", "Descending" })
        {
            vm.SortByColumn(column); vm.SortByColumn(direction);
            Assert(vm.Items[0] == folder && vm.FilteredItemsView!.Cast<FileSystemItem>().First() == folder, "Public sorting did not keep folders first.");
            Assert(other.Items[0] == file && grid.SelectedItems.Contains(file), "Sorting affected another tab/pane or lost selection.");
        }
        var added = new FileSystemItem { Name = "AAAFolder", FullPath = @"C:\sorting\AAAFolder", IsDirectory = true };
        var flags = BindingFlags.Instance | BindingFlags.NonPublic;
        var items = new List<FileSystemItem> { file, folder, added };
        vm.SortByColumn("Name"); vm.SortByColumn("Ascending");
        typeof(ExplorerViewModel).GetMethod("SortItemListParallel", flags)!.Invoke(vm, [items]);
        typeof(ExplorerViewModel).GetMethod("ReplaceItemsInPlace", flags)!.Invoke(vm, [items, CancellationToken.None]);
        Assert(vm.Items.SequenceEqual(new[] { added, folder, file }) && grid.SelectedItems.Contains(file), "Refresh after creation changed folder priority or selection.");
        folder.Name = "000Folder"; vm.SortByColumn("Ascending");
        Assert(vm.Items[0] == folder, "Renamed folder did not follow the active sort.");
        items.Remove(added); typeof(ExplorerViewModel).GetMethod("ReplaceItemsInPlace", flags)!.Invoke(vm, [items, CancellationToken.None]);
        vm.SortByColumn("Ascending"); Assert(vm.Items.SequenceEqual(new[] { folder, file }), "Refresh after removal lost folder priority.");
        Console.WriteLine("PASS: public sort switches, independent tab/pane state, WPF selection retention and add/remove/rename refresh.");
    }
}

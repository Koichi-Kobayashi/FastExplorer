using System.IO;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;

internal static partial class Program
{
    private static void CheckRenameSort(string root)
    {
        foreach (var mode in new[] { FolderSortMode.AlwaysFoldersFirst, FolderSortMode.Explorer })
        foreach (bool ascending in new[] { true, false })
        {
            var settings = new WindowSettingsService(Path.Combine(root, $"rename-{mode}-{ascending}.json"),
                new WindowSettings { FolderSortMode = mode });
            var model = new ExplorerViewModel(new FileSystemService((_, _) => { }), windowSettingsService: settings);
            try
            {
                foreach (var column in new[] { "Name", "Size", "Extension", "LastModified", "DateCreated", "DeletedDate", "FullPath", "OriginalPath", "TagsText" })
                {
                    typeof(ExplorerViewModel).GetField("_sortColumn", Private)!.SetValue(model, column);
                    typeof(ExplorerViewModel).GetField("_sortAscending", Private)!.SetValue(model, ascending);
                    model.Items.Clear();
                    foreach (bool folder in new[] { true, false })
                    foreach (int n in new[] { 1, 2, 10, 20 })
                        model.Items.Add(new FileSystemItem {
                            Name = $"item{n}.txt", FullPath = Path.Combine(root, (folder ? "folder" : "file") + n, $"item{n}.txt"),
                            IsDirectory = folder, Size = n, Extension = folder ? "" : ".txt",
                            DateCreated = new DateTime(2020, 1, n), LastModified = new DateTime(2021, 1, n),
                            DeletedDate = new DateTime(2022, 1, n), OriginalPath = "original" + n, TagsText = "tag" + n
                        });
                    void SortExpected(List<FileSystemItem> rows) => typeof(ExplorerViewModel).GetMethod("SortItemList", Private)!.Invoke(model, [rows]);
                    var initial = model.Items.ToList(); SortExpected(initial);
                    model.Items.Clear(); foreach (var item in initial) model.Items.Add(item);
                    foreach (bool folder in new[] { true, false })
                    {
                        var item = model.Items.First(i => i.IsDirectory == folder);
                        string path = Path.Combine(Path.GetDirectoryName(item.FullPath)!, "item100.csv");
                        Assert(ReferenceEquals(model.UpdateRenamedItem(item.FullPath, path, 100), item), "Rename retains its item instance");
                        var expected = model.Items.ToList(); SortExpected(expected);
                        Assert(model.Items.SequenceEqual(expected), $"Rename source order is final immediately: {mode}/{column}/{ascending}/{folder}");
                    }
                    var before = model.Items.ToArray();
                    using ((IDisposable)typeof(ExplorerViewModel).GetMethod("DeferItemsViewRefresh", Private)!.Invoke(model, null)!)
                    {
                        foreach (var item in before.Take(3))
                            model.UpdateRenamedItem(item.FullPath, Path.Combine(Path.GetDirectoryName(item.FullPath)!, "item0.bin"), 0);
                        Assert(model.Items.SequenceEqual(before), "A menu lease also defers source collection moves for multiple renames");
                    }
                    Pump();
                    var after = model.Items.ToList(); SortExpected(after);
                    Assert(model.Items.SequenceEqual(after), $"Menu release applies all pending rename keys: {mode}/{column}/{ascending}");
                    Assert(model.Items.Count == before.Length && model.Items.ToHashSet().SetEquals(before), "Deferred sorting preserves all original instances");
                }
            }
            finally { typeof(ExplorerViewModel).GetMethod("CleanupTabResources", Private)!.Invoke(model, null); }
        }
        Console.WriteLine("PASS: immediate and menu-deferred rename order across 9 columns, both directions and folder modes");
    }
}

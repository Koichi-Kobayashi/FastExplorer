using System.IO;
using System.Reflection;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;

internal static partial class Program
{
    private static void CheckDirectoryOrder(string root)
    {
        string[] names = ["f1", "f10", "f02", "f2", "資料１", "資料20", "資料3", "Å", "A\u030a", "a", "A", "👍", "同名", "同名"];
        var source = Enumerable.Range(0, 10020).Select(i => new FileSystemItem {
            Name = i < names.Length ? names[i] : $"項目{i:D5}",
            IsDirectory = i % 11 == 0
        }).ToList();
        var expected = source.OrderByDescending(x => x.IsDirectory)
            .ThenBy(x => x.Name, Comparer<string>.Create(Expected)).ToList();
        var rng = new Random(706);
        var almost = expected.ToList();
        (almost[^2], almost[^1]) = (almost[^1], almost[^2]);
        foreach (var list in new[] { expected.ToList(), expected.AsEnumerable().Reverse().ToList(),
            source.OrderBy(_ => rng.Next()).ToList(), almost, source }) {
            FileSystemService.SortDirectoryByName(list, default);
            Assert(list.Select(i => (i.IsDirectory, i.Name)).SequenceEqual(expected.Select(i => (i.IsDirectory, i.Name))),
                "Directory sort must match logical/ordinal order including the last pair");
        }
        try {
            FileSystemService.SortDirectoryByName(expected, new CancellationToken(true));
            Assert(false, "Already ordered scan ignored cancellation");
        } catch (OperationCanceledException) { }

        var folder = Directory.CreateDirectory(Path.Combine(root, "typed-load"));
        folder.CreateSubdirectory("z");
        for (int i = 0; i < 47; i++)
            File.WriteAllBytes(Path.Combine(folder.FullName, $"資料{i}." + (i % 2 == 0 ? "csv" : "txt")), new byte[i % 5]);
        var fs = new FileSystemService((_, _) => { });
        var settings = new WindowSettingsService(Path.Combine(root, "order.json"), new WindowSettings());
        var model = new ExplorerViewModel(fs, windowSettingsService: settings);
        var ordered = fs.GetItems(folder.FullName, true).ToArray();
        var empty = Directory.CreateDirectory(Path.Combine(root, "empty-order")).FullName;
        try {
            var widgets = model.PendingHomeWidgets;
            Wait(model.TryNavigateToPathAsync(folder.FullName));
            Assert(ReferenceEquals(widgets, model.PendingHomeWidgets), "Opening a folder must not start hidden home work");
            Assert(settings.GetSettings().QuickAccessFolderUsages.Any(u => u.Path == folder.FullName), "Keep history on navigation");
            model.NavigateToHome();
            Wait(model.PendingHomeWidgets);
            Assert(model.RecentFoldersList.Any(i => i.Path == folder.FullName), "Refresh history on return home");
            foreach (var mode in Enum.GetValues<FolderSortMode>())
            foreach (var col in new[] {"Name","Size","LastModified","DateCreated","Type","TagsText","FullPath","OriginalPath","DeletedDate"})
            foreach (var direction in new[] {"Ascending","Descending"}) {
                Wait(model.TryNavigateToPathAsync(empty));
                settings.SetFolderSortMode(mode);
                model.SortByColumn(col);
                model.SortByColumn(direction);
                Wait(model.PendingSort);
                var baseline = ordered.ToList();
                typeof(ExplorerViewModel).GetMethod("SortItemList", Private)!.Invoke(model, [baseline]);
                Wait(model.TryNavigateToPathAsync(folder.FullName));
                Wait(model.PendingInitialTags);
                Assert(model.Items.Select(x => x.FullPath).SequenceEqual(baseline.Select(x => x.FullPath)),
                    $"Full navigation order {mode} {col} {direction}");
            }
            Wait(model.TryNavigateToPathAsync(empty));
            model.SortByColumn("Size");
            var load = model.TryNavigateToPathAsync(folder.FullName);
            model.SortByColumn("Name");
            Wait(load); Wait(model.PendingSort);
            Assert(model.Items.Select(i => i.Name).SequenceEqual(ordered.Select(i => i.Name)), "Column changed during navigation");
        } finally { model.CleanupTabResources(); }
    }
}

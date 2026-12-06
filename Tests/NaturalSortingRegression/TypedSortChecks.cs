using System.IO;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;

internal static partial class Program
{
    private static void CheckTypedSort(ExplorerViewModel vm, WindowSettingsService settings, string root)
    {
        var rows = Enumerable.Range(0, 257).Select(i => new FileSystemItem
        {
            Name = i % 4 == 0 ? "FILE2.txt" : i % 4 == 1 ? "file10.txt" : "file2.txt",
            FullPath = @"C:ixture" + i % 11,
            Extension = i % 3 == 0 ? ".PNG" : ".txt",
            OriginalPath = @"C:original" + i % 7,
            TagsText = i % 3 == 0 ? "Work" : "",
            IsDirectory = i % 5 == 0,
            Size = i % 3,
            LastModified = new DateTime(2026, 1, i % 5 + 1),
            DateCreated = new DateTime(2026, 2, i % 4 + 1),
            DeletedDate = new DateTime(2026, 3, i % 2 + 1)
        }).Reverse().ToArray();
        var column = typeof(ExplorerViewModel).GetField("_sortColumn", Private)!;
        var ascending = typeof(ExplorerViewModel).GetField("_sortAscending", Private)!;
        var createLegacyComparison = typeof(ExplorerViewModel).GetMethod("CreateItemComparison", Private)!;
        const int parallelCount = 65_539;
        var large = Enumerable.Range(0, parallelCount)
            .Select(i => new FileSystemItem { Name = "row" + i, Size = parallelCount - i }).ToArray();
        var originalMode = settings.GetSettings().FolderSortMode;
        try
        {
            foreach (var mode in Enum.GetValues<FolderSortMode>())
            foreach (var name in new[] { "Name", "Size", "LastModified", "DateCreated", "DeletedDate", "Extension",
                "FullPath", "OriginalPath", "TagsText" })
            foreach (bool asc in new[] { true, false })
            {
                settings.GetSettings().FolderSortMode = mode;
                column.SetValue(vm, name);
                ascending.SetValue(vm, asc);
                var legacy = (Comparison<FileSystemItem>)createLegacyComparison.Invoke(vm, null)!;
                var expected = rows.OrderBy(row => row, Comparer<FileSystemItem>.Create(legacy));
                var snapshot = new FileListSort(rows, name, asc, mode, default);
                Assert(snapshot.IsCurrent() && snapshot.Sort(default).SequenceEqual(expected),
                    $"Typed sort: {name}, {asc}, {mode}. Preserve existing order and stable equal rows.");
            }

            var largeSnapshot = new FileListSort(large, "Size", true, FolderSortMode.AlwaysFoldersFirst, default);
            Assert(largeSnapshot.Sort(default).SequenceEqual(large.Reverse()), "Typed size sorting across merge partitions.");
            large[0].Size = 0;
            Assert(!largeSnapshot.IsCurrent(), "Reject a published order when a cached size changes.");

            var smaller = Path.Combine(root, "size-2.bin");
            var larger = Path.Combine(root, "size-13.bin");
            File.WriteAllBytes(smaller, new byte[2]);
            File.WriteAllBytes(larger, new byte[13]);
            var fromDisk = new[]
            {
                new FileSystemItem { Name = "large", FullPath = larger },
                new FileSystemItem { Name = "small", FullPath = smaller },
                new FileSystemItem { Name = "missing", FullPath = Path.Combine(root, "missing.bin") }
            };
            var diskSnapshot = new FileListSort(fromDisk, "Size", true, FolderSortMode.AlwaysFoldersFirst, default);
            Assert(diskSnapshot.Sort(default).SequenceEqual(new[] { fromDisk[2], fromDisk[1], fromDisk[0] }),
                "Use disk sizes for uncached files and zero for unavailable files.");
            Assert(fromDisk.All(item => !item.HasCachedSize), "Reading a snapshot does not change row metadata.");

            using var cancel = new CancellationTokenSource();
            cancel.Cancel();
            try
            {
                largeSnapshot.Sort(cancel.Token);
                throw new InvalidOperationException("Cancelled typed sort returned a result.");
            }
            catch (OperationCanceledException error) when (error.CancellationToken == cancel.Token)
            {
                Assert(true, "Typed sort honors cancellation.");
            }

            settings.GetSettings().FolderSortMode = FolderSortMode.AlwaysFoldersFirst;
            foreach (var item in rows) vm.Items.Add(item);
            vm.SortByColumn("Size");
            Wait(vm.PendingSort);
            vm.SortByColumn("Descending");
            Wait(vm.PendingSort);
            var reversed = new FileListSort(rows, "Size", false, FolderSortMode.AlwaysFoldersFirst, default);
            Assert(vm.Items.SequenceEqual(reversed.Sort(default)), "The public sort publishes typed order above the UI threshold.");
        }
        finally
        {
            settings.GetSettings().FolderSortMode = originalMode;
            vm.Items.Clear();
            column.SetValue(vm, "Name");
            ascending.SetValue(vm, true);
        }
    }
}

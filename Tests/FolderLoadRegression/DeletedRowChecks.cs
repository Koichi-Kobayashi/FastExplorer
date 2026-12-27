using System.Collections.Specialized;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;

internal static partial class Program
{
    private static void CheckDeletedRows(Action<string, Action> audit, WindowSettingsService settings)
    {
        foreach (bool asynchronous in new[] { false, true })
        foreach (var deletedIndices in new[]
        {
            new[] { 0 }, new[] { 100 }, new[] { 599 }, new[] { 0, 100, 599 },
            Enumerable.Range(0, 600).Where(i => i != 50).ToArray(),
            Enumerable.Range(0, 600).ToArray()
        })
        {
            audit($"deleted rows disappear without walking down the list (async={asynchronous}; {string.Join(",", deletedIndices.Take(3))}; count={deletedIndices.Length})", () =>
            {
                var vm = new ExplorerViewModel(new FileSystemService((_, _) => { }), windowSettingsService: settings);
                var grid = new DataGrid { AutoGenerateColumns = false, CanUserAddRows = false,
                    ItemsSource = vm.FilteredItemsView, SelectionMode = DataGridSelectionMode.Extended };
                grid.Columns.Add(new DataGridTextColumn { Binding = new Binding(nameof(FileSystemItem.Name)) });
                try
                {
                    var original = Enumerable.Range(0, 600).Select(i => new FileSystemItem
                    {
                        Name = $"item-{i:000}.txt", FullPath = Path.Combine(Root, $"item-{i:000}.txt")
                    }).ToArray();
                    foreach (var item in original) vm.Items.Add(item);
                    grid.Measure(new Size(600, 300)); grid.Arrange(new Rect(0, 0, 600, 300)); grid.UpdateLayout();
                    var deleted = deletedIndices.Select(i => original[i]).ToHashSet();
                    var survivors = original.Where(item => !deleted.Contains(item)).ToArray();
                    grid.SelectedItems.Add(original[deletedIndices[0]]);
                    grid.SelectedItems.Add(original[50]); grid.SelectedItems.Add(original[250]);
                    int moves = 0, removes = 0, adds = 0, resets = 0;
                    vm.Items.CollectionChanged += (_, e) =>
                    {
                        if (e.Action == NotifyCollectionChangedAction.Move) moves++;
                        if (e.Action == NotifyCollectionChangedAction.Remove) removes++;
                        if (e.Action == NotifyCollectionChangedAction.Add) adds++;
                        if (e.Action == NotifyCollectionChangedAction.Reset) resets++;
                        // Observe every intermediate state, not only the final correct ordering.
                        Assert(vm.Items.Where(deleted.Contains).SequenceEqual(original.Where(item => deleted.Contains(item) && vm.Items.Contains(item))),
                            "Deleted rows must retain their relative order until removal.");
                        Assert(vm.Items.Where(item => !deleted.Contains(item)).SequenceEqual(survivors),
                            "Surviving rows must stay in order throughout deletion.");
                    };
                    var refreshed = survivors.Select(item => new FileSystemItem
                    {
                        Name = item.Name, FullPath = item.FullPath, Size = 42
                    }).ToArray();
                    var result = typeof(ExplorerViewModel).GetMethod(asynchronous ? "ReplaceItemsInPlaceAsync" : "ReplaceItemsInPlace", Private)!
                        .Invoke(vm, [refreshed, CancellationToken.None]);
                    if (result is Task task) Run(task);
                    grid.UpdateLayout();
                    // 非同期で大量の行をすべて消す場合は、Items.Clear() で一度だけ通知する。
                    // 1行でも残る場合は、その行と選択を維持するため個別の削除通知が必要。
                    bool bulkClear = asynchronous && original.Length > 500 && survivors.Length == 0;
                    Assert(moves == 0 && adds == 0 && removes == (bulkClear ? 0 : deleted.Count) &&
                        resets == (bulkClear ? 1 : 0),
                        $"Unexpected deletion notifications: {moves} moves, {adds} adds, {removes} removes, {resets} resets.");
                    Assert(vm.Items.SequenceEqual(survivors) && vm.Items.All(item => item.Size == 42),
                        "Refresh must retain surviving row objects and update their metadata.");
                    Assert(grid.SelectedItems.Cast<FileSystemItem>().SequenceEqual(new[] { original[50], original[250] }.Where(item => !deleted.Contains(item))),
                        "The WPF grid must retain surviving selections.");
                }
                finally
                {
                    grid.ItemsSource = null;
                    typeof(ExplorerViewModel).GetMethod("CleanupTabResources", Private)!.Invoke(vm, null);
                }
            });
        }
    }
}

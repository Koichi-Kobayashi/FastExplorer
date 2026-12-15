using System.Collections.Specialized;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;

internal static partial class Program
{
    private sealed class NavigationSnapshotProbe(WindowSettingsService settings)
        : ExplorerViewModel(new FileSystemService((_, _) => { }), windowSettingsService: settings)
    {
        internal bool BlockMetadata;
        internal TaskCompletionSource Entered = new(TaskCreationOptions.RunContinuationsAsynchronously);
        internal TaskCompletionSource Release = new(TaskCreationOptions.RunContinuationsAsynchronously);
        protected override async Task LoadTagsForItemsAsync(List<FileSystemItem> items, CancellationToken ct)
        {
            if (!BlockMetadata) return;
            Entered.TrySetResult();
            await Release.Task; // 遅れて戻る古い照会も公開されないことを確認する。
            for (int i = 0; i < items.Count; i++)
                items[i].TagsText = i == items.Count - 1 ? "A" : "Z";
        }
    }

    private static void CheckNavigationSnapshots(Action<string, Action> audit, WindowSettingsService settings)
    {
        string source = Path.Combine(Root, "snapshot-source"), destination = Path.Combine(Root, "snapshot-destination"),
            empty = Path.Combine(Root, "snapshot-empty");
        Directory.CreateDirectory(source); Directory.CreateDirectory(destination); Directory.CreateDirectory(empty);
        foreach (var folder in new[] { source, destination })
            for (int i = 0; i < 650; i++)
            {
                string path = Path.Combine(folder, $"item-{i:0000}");
                if (i % 5 == 0) Directory.CreateDirectory(path);
                else File.WriteAllText(path, "data");
            }
        NavigationSnapshotProbe Model()
        {
            var vm = new NavigationSnapshotProbe(settings) { CurrentPath = source, IsHomePage = false };
            foreach (var item in new FileSystemService((_, _) => { }).GetItems(source)) vm.Items.Add(item);
            return vm;
        }
        void Cleanup(ExplorerViewModel vm) => typeof(ExplorerViewModel).GetMethod("CleanupTabResources", Private)!.Invoke(vm, null);

        foreach (bool details in new[] { true, false })
        foreach (bool emptyDestination in new[] { false, true })
            audit($"navigation publishes a complete folder in one reset (details={details}, empty={emptyDestination})", () =>
            {
                var vm = Model(); vm.BlockMetadata = true;
                vm.ViewMode = details ? ViewMode.Details : ViewMode.List;
                if (!details) { vm.SearchText = "item-000?"; vm.SetGroupBy("Type"); }
                // タグ順を選んだ場合は、並べ替えに必要なデータを待つ経路を確認する。
                vm.SortByColumn(nameof(FileSystemItem.TagsText));
                System.Windows.Controls.Primitives.Selector control;
                if (details)
                {
                    var grid = new DataGrid { AutoGenerateColumns = false, CanUserAddRows = false };
                    grid.Columns.Add(new DataGridTextColumn { Binding = new Binding(nameof(FileSystemItem.Name)) });
                    control = grid;
                }
                else control = new ListView();
                var list = (ItemsControl)control; list.ItemsSource = vm.FilteredItemsView;
                list.Measure(new Size(600, 300)); list.Arrange(new Rect(0, 0, 600, 300)); list.UpdateLayout();
                control.SelectedItem = vm.Items[50]; vm.SelectedItem = vm.Items[50]; vm.SelectedItems.Add(vm.Items[50]);
                string target = emptyDestination ? empty : destination;
                int expectedCount = emptyDestination ? 0 : 650;
                var before = vm.Items.ToArray(); int resets = 0, individual = 0; bool complete = true;
                if (details) ((System.ComponentModel.IEditableCollectionView)vm.FilteredItemsView!).EditItem(vm.Items[50]);
                vm.Items.CollectionChanged += (_, e) =>
                {
                    if (e.Action == NotifyCollectionChangedAction.Reset) resets++; else individual++;
                    complete &= vm.Items.Count == expectedCount && vm.Items.All(item => Path.GetDirectoryName(item.FullPath) == target);
                };
                Task? navigation = null;
                try
                {
                    navigation = vm.NavigateToDirectoryAsync(target);
                    if (!emptyDestination)
                    {
                        Run(vm.Entered.Task);
                        Assert(vm.Items.SequenceEqual(before) && resets == 0 && individual == 0,
                            "The complete source folder must remain visible while the destination loads.");
                    }
                    vm.Release.TrySetResult(); Run(navigation); Run(InitialTags(vm)); list.UpdateLayout();
                    Assert(resets == 1 && individual == 0 && complete,
                        "Folder navigation must publish exactly one complete snapshot, with no incremental removal or addition.");
                    if (!emptyDestination)
                        Assert(vm.Items.Last(item => !item.IsDirectory).TagsText == "Z" &&
                            vm.Items.First(item => !item.IsDirectory).TagsText == "A",
                            "Tag sorting uses the fetched tags for the first published order.");
                    Assert(list.Items.Count == (details ? expectedCount : Math.Min(10, expectedCount)) &&
                        (details || vm.FilteredItemsView!.GroupDescriptions.Count == 1) &&
                        control.SelectedItem == null && vm.SelectedItem == null && vm.SelectedItems.Count == 0,
                        "The WPF list must display the complete destination and discard source selection.");
                }
                finally { vm.Release.TrySetResult(); if (navigation != null) Run(navigation); list.ItemsSource = null; Cleanup(vm); }
            });

        audit("open-folder command waits for destination rows and preserves source selection while loading", () =>
        {
            var vm = Model(); vm.BlockMetadata = true;
            vm.SortByColumn(nameof(FileSystemItem.TagsText));
            var selected = vm.Items[50]; vm.SelectedItem = selected;
            var before = vm.Items.ToArray();
            Task? navigation = null;
            try
            {
                navigation = vm.NavigateToItemCommand.ExecuteAsync(new FileSystemItem
                {
                    FullPath = destination, Name = Path.GetFileName(destination), IsDirectory = true
                });
                Run(vm.Entered.Task);
                Assert(!navigation.IsCompleted,
                    "Enter navigation must remain pending until the destination snapshot is published.");
                Assert(vm.Items.SequenceEqual(before) && ReferenceEquals(vm.SelectedItem, selected),
                    "Waiting for Enter navigation must retain the selected source row.");
                vm.Release.TrySetResult(); Run(navigation);
                Assert(vm.CurrentPath == destination && vm.Items.Count == 650 &&
                    vm.Items.All(item => Path.GetDirectoryName(item.FullPath) == destination),
                    "Command completion must make only destination rows available for first-row focus.");
            }
            finally { vm.Release.TrySetResult(); if (navigation != null) Run(navigation); Cleanup(vm); }
        });

        audit("changing populated folders publishes the new rows before slow tags", () =>
        {
            var vm = Model(); vm.BlockMetadata = true;
            int resets = 0;
            vm.Items.CollectionChanged += (_, e) => { if (e.Action == NotifyCollectionChangedAction.Reset) resets++; };
            var timer = System.Diagnostics.Stopwatch.StartNew();
            Task? navigation = null;
            try
            {
                navigation = vm.NavigateToDirectoryAsync(destination);
                Run(vm.Entered.Task);
                Assert(navigation.IsCompleted && vm.CurrentPath == destination && vm.Items.Count == 650 &&
                    vm.Items.All(item => Path.GetDirectoryName(item.FullPath) == destination) && resets == 1,
                    "File rows must replace the previous folder in one reset while tag lookup is still pending.");
                Run(navigation);
                var tags = InitialTags(vm);
                Assert(!tags.IsCompleted && !vm.IsLoading && vm.Items.All(item => item.TagsText.Length == 0),
                    "The destination is usable before metadata finishes.");

                var selected = vm.Items.Last();
                vm.SelectedItem = selected; vm.SelectedItems.Add(selected);
                vm.SortByColumn(nameof(FileSystemItem.TagsText));
                var listReadyMs = timer.ElapsedMilliseconds;
                vm.Release.TrySetResult(); Run(tags);
                Assert(vm.Items.First(item => !item.IsDirectory) == selected && selected.TagsText == "A" &&
                    vm.SelectedItems.Contains(selected), "Late tags update the active sort and preserve selection.");
                Console.WriteLine($"POPULATED NAVIGATION: rows ready while tags held {listReadyMs} ms.");
            }
            finally
            {
                vm.Release.TrySetResult();
                if (navigation != null) Run(navigation);
                Run(InitialTags(vm));
                Cleanup(vm);
            }
        });

        audit("empty folder to large folder publishes without progressive additions", () =>
        {
            var vm = new NavigationSnapshotProbe(settings) { CurrentPath = empty, IsHomePage = false };
            int resets = 0, individual = 0; bool complete = true;
            vm.Items.CollectionChanged += (_, e) =>
            {
                if (e.Action == NotifyCollectionChangedAction.Reset) resets++; else individual++;
                complete &= vm.Items.Count == 650;
            };
            try
            {
                Run(vm.NavigateToDirectoryAsync(destination)); Run(InitialTags(vm));
                Assert(resets == 1 && individual == 0 && complete && vm.Items.Count == 650,
                    "Navigation from an empty folder must also show all destination rows at once.");
            }
            finally { Cleanup(vm); }
        });

        audit("restored Downloads publishes grouped rows in one reset", () =>
        {
            var downloads = KnownFolderDisplayNames.GetPath("Downloads");
            if (string.IsNullOrEmpty(downloads))
                downloads = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), "Downloads");
            if (!Directory.Exists(downloads) || !new FileSystemService().GetItems(downloads).Any())
            {
                Console.WriteLine("SKIP: Downloads has no listable entries.");
                return;
            }

            var vm = new NavigationSnapshotProbe(settings);
            typeof(ExplorerViewModel).GetMethod("RestoreInitialPath", Private)!.Invoke(vm, [downloads]);
            var changes = new List<(NotifyCollectionChangedAction Action, int Count)>();
            vm.Items.CollectionChanged += (_, e) => changes.Add((e.Action, vm.Items.Count));
            try
            {
                Run(vm.NavigateToDirectoryAsync(downloads));
                Run(InitialTags(vm));
                Assert(vm.IsDownloadsView && vm.IsGroupingEnabled && vm.Items.Count > 0,
                    "The restored Downloads tab loads with date grouping.");
                Assert(changes.SequenceEqual([(NotifyCollectionChangedAction.Reset, vm.Items.Count)]),
                    "The restored Downloads tab must publish every row in a single reset.");
            }
            finally { Cleanup(vm); }
        });

        audit("failed folder switch retains the source snapshot", () =>
        {
            var vm = Model(); var before = vm.Items.ToArray(); int changes = 0;
            vm.Items.CollectionChanged += (_, _) => changes++;
            try
            {
                Run(vm.NavigateToDirectoryAsync(Path.Combine(Root, "snapshot-missing")));
                Assert(changes == 0 && vm.CurrentPath == source && vm.Items.SequenceEqual(before),
                    "An unavailable destination must leave the source folder intact.");
            }
            finally { Cleanup(vm); }
        });

        audit("cancelled folder switch cannot publish its late snapshot", () =>
        {
            var vm = Model(); vm.BlockMetadata = true;
            vm.SortByColumn(nameof(FileSystemItem.TagsText));
            Task? older = null;
            try
            {
                older = vm.NavigateToDirectoryAsync(destination); Run(vm.Entered.Task);
                vm.BlockMetadata = false;
                Run(vm.NavigateToDirectoryAsync(empty));
                vm.Release.TrySetResult(); Run(older);
                Assert(vm.CurrentPath == empty && vm.Items.Count == 0 && !vm.IsLoading,
                    "A late folder load must never overwrite a newer navigation.");
            }
            finally { vm.Release.TrySetResult(); if (older != null) Run(older); Cleanup(vm); }
        });

        audit("reentrant folder switch wins during snapshot publication", () =>
        {
            var vm = Model(); Task? newer = null;
            try
            {
                vm.Items.CollectionChanged += (_, e) =>
                {
                    if (e.Action == NotifyCollectionChangedAction.Reset && vm.CurrentPath == destination)
                        newer ??= vm.NavigateToDirectoryAsync(empty);
                };
                Run(vm.NavigateToDirectoryAsync(destination));
                Assert(newer != null, "Snapshot notification must allow a newer navigation request.");
                Run(newer!);
                Assert(vm.CurrentPath == empty && vm.Items.Count == 0 && !vm.IsLoading,
                    "The superseded publication must not alter the newer folder or loading state.");
            }
            finally { Cleanup(vm); }
        });
    }
}

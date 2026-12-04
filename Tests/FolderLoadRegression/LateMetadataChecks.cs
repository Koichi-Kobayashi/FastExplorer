using System.Diagnostics;
using System.IO;
using System.Windows.Threading;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;

internal static partial class Program
{
    private sealed class GatedMetadataModel(WindowSettingsService settings)
        : ExplorerViewModel(new FileSystemService((_, _) => { }), windowSettingsService: settings)
    {
        internal int Reads;
        internal TaskCompletionSource Release = new(TaskCreationOptions.RunContinuationsAsynchronously);
        protected override async Task LoadTagsForItemsAsync(List<FileSystemItem> items, CancellationToken ct)
        {
            int read = Interlocked.Increment(ref Reads);
            if (read == 1) await Release.Task; // 故意にキャンセルを無視する遅い照会。
            foreach (var item in items) item.TagsText = read == 1 ? "old-result" : "latest-result";
        }
    }

    private static void CheckLateInitialTags(Action<string, Action> audit, WindowSettingsService settings)
    {
        foreach (bool navigateAway in new[] { true, false })
        {
            audit(navigateAway ? "late initial metadata cannot affect a newer folder" : "late initial metadata cannot overwrite newer tags", () => {
                string first = Path.Combine(Root, "late-first"), second = Path.Combine(Root, "late-second");
                Directory.CreateDirectory(first); Directory.CreateDirectory(second);
                File.WriteAllText(Path.Combine(first, "first.txt"), "first");
                File.WriteAllText(Path.Combine(second, "second.txt"), "second");
                var vm = new GatedMetadataModel(settings);
                Task? initial = null;
                try
                {
                    initial = vm.NavigateToPathCommand.ExecuteAsync(first);
                    var until = Stopwatch.StartNew();
                    while (vm.Reads == 0)
                    {
                        if (until.Elapsed.TotalSeconds > 10) throw new TimeoutException("Initial metadata never started.");
                        Run(Dispatcher.CurrentDispatcher.InvokeAsync(() => { }, DispatcherPriority.Background).Task);
                    }
                    Run(initial);
                    var oldTags = InitialTags(vm);
                    Assert(vm.Items.Count == 1 && !vm.IsLoading && !oldTags.IsCompleted && vm.NavigateToPathCommand.CanExecute(second), "Files and navigation commands must be usable while initial tags are still blocked.");
                    var row = vm.Items.Single(); vm.SelectedItem = row; vm.SelectedItems.Add(row);
                    if (navigateAway)
                    {
                        Run(vm.NavigateToDirectoryAsync(second));
                        Run(InitialTags(vm));
                    }
                    else Run(vm.RefreshTagsAsync());
                    vm.Release.TrySetResult(); Run(oldTags);
                    Assert(vm.Items.Single().Name == (navigateAway ? "second.txt" : "first.txt") && vm.Items.Single().TagsText == "latest-result", "An older initial lookup must never replace the newest folder or tags.");
                    Assert(row.TagsText != "old-result", "The worker must change only its detached metadata snapshot.");
                    if (!navigateAway) Assert(ReferenceEquals(row, vm.Items.Single()) && vm.SelectedItem == row && vm.SelectedItems.Contains(row), "A tag-only update must preserve the visible selection.");
                }
                finally
                {
                    vm.Release.TrySetResult();
                    if (initial != null) Run(initial);
                    Run(InitialTags(vm));
                    typeof(ExplorerViewModel).GetMethod("CleanupTabResources", Private)!.Invoke(vm, null);
                }
            });
        }
    }
}

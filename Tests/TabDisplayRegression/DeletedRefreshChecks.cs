using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Runtime.ExceptionServices;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;

internal static partial class Program
{
    private sealed class DeletedRefreshModel(FileSystemService files, WindowSettingsService settings)
        : ExplorerViewModel(files, windowSettingsService: settings)
    {
        protected override Task LoadTagsForItemsAsync(List<FileSystemItem> items, CancellationToken ct) => Task.CompletedTask;
    }

    private static void CheckDeletedRefresh(string root)
    {
        var source = Path.Combine(root, "deleted-refresh"); var vault = Path.Combine(root, "deleted-refresh-vault");
        Directory.CreateDirectory(source); Directory.CreateDirectory(vault);
        foreach (int i in Enumerable.Range(0, 211)) File.WriteAllText(Path.Combine(source, $"listing-fixture-{i:000}.csv"), $"id,value\n{i},fixture\n");
        var model = new DeletedRefreshModel(new FileSystemService((_, _) => { }), FakeService(Path.Combine(root, "deleted-refresh-settings.json")));
        Models.Add(model);
        Await(model.NavigateToDirectoryAsync(source)); Pump();
        int cancellations = 0, missing = 0;
        var samples = new List<string>();
        EventHandler<FirstChanceExceptionEventArgs> observe = (_, args) =>
        {
            if (args.Exception is OperationCanceledException)
            {
                Interlocked.Increment(ref cancellations);
                lock (samples) if (samples.Count < 8) samples.Add(args.Exception.GetType().Name + "\n" + new StackTrace(true));
            }
            if (args.Exception is FileNotFoundException or DirectoryNotFoundException && args.Exception.Message.Contains(source, StringComparison.OrdinalIgnoreCase))
                Interlocked.Increment(ref missing);
        };
        AppDomain.CurrentDomain.FirstChanceException += observe;
        try
        {
            for (int cycle = 0; cycle < 3; cycle++)
            {
                var changes = typeof(ExplorerViewModel).Assembly.GetType("FastExplorer.Services.FileOperationChanges")!.GetMethod("Notify", BindingFlags.Static | BindingFlags.NonPublic)!;
                foreach (string file in Directory.GetFiles(source).Order().Take(7))
                {
                    File.Move(file, Path.Combine(vault, Path.GetFileName(file)));
                    changes.Invoke(null, [new[] { file }]);
                }
                WaitForTags(() => model.Items.Count == 204); Pump();
                foreach (string file in Directory.GetFiles(vault))
                {
                    string restored = Path.Combine(source, Path.GetFileName(file));
                    File.Move(file, restored); changes.Invoke(null, [new[] { restored }]);
                }
                WaitForTags(() => model.Items.Count == 211); Pump();
                Assert(model.Items.All(item => File.ReadAllText(item.FullPath).Contains("fixture")), "Watcher delete/restore keeps all CSV contents");
            }
            // Include the debounced watcher refresh, not just the earlier explicit
            // operation notification that can already have updated the row count.
            var flags = BindingFlags.Instance | BindingFlags.NonPublic;
            WaitForTags(() => !(bool)typeof(ExplorerViewModel).GetField("_refreshPending", flags)!.GetValue(model)! &&
                !(bool)typeof(ExplorerViewModel).GetField("_applyingOperationChanges", flags)!.GetValue(model)! &&
                (typeof(ExplorerViewModel).GetField("_activeNavigationTask", flags)!.GetValue(model) as Task)?.IsCompleted != false);
            Pump();
            var publish = typeof(ExplorerViewModel).GetMethod("ReplaceItemsInPlaceAsync", flags)!;
            var original = model.Items.ToArray();
            using var token = new CancellationTokenSource(); token.Cancel();
            var cancelled = (Task<bool>)publish.Invoke(model, [original.Reverse().ToArray(), token.Token])!;
            Await(cancelled);
            Assert(!cancelled.Result && model.Items.SequenceEqual(original), "Pre-cancelled publication returns false without changing rows");
            var gate = typeof(ExplorerViewModel).Assembly.GetType("FastExplorer.Services.UiInteractionGate")!;
            var setGate = gate.GetMethod("SetActive", BindingFlags.Static | BindingFlags.NonPublic)!;
            setGate.Invoke(null, [true]);
            try
            {
                using var pendingToken = new CancellationTokenSource();
                var pending = (Task<bool>)publish.Invoke(model, [original.Reverse().ToArray(), pendingToken.Token])!;
                Pump(); pendingToken.Cancel(); Await(pending);
                Assert(!pending.Result && model.Items.SequenceEqual(original), "Cancellation while waiting for input returns false without publishing stale rows");
            }
            finally { setGate.Invoke(null, [false]); }
        }
        finally { AppDomain.CurrentDomain.FirstChanceException -= observe; }
        Console.WriteLine($"Seven-CSV watcher delete/restore: missing={missing}, cancellations={cancellations}");
        foreach (string sample in samples) Console.WriteLine(sample);
        Assert(missing == 0, "Deleted-file refresh should not throw missing-file exceptions");
        Assert(cancellations == 0, "Routine seven-CSV delete/restore refresh should not throw cancellation exceptions");
    }
}

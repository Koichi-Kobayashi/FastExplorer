using System.IO;
using System.Reflection;
using System.Windows.Threading;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;

internal static partial class Program
{
    private sealed class SlowRestoreOperation(string path, string vault, int delay, bool failOnce) : IUndoableOperation
    {
        public string Description => "復元表示の検証";
        public int UndoCalls;
        public bool Undo()
        {
            Interlocked.Increment(ref UndoCalls);
            if (failOnce) { failOnce = false; throw new IOException("意図した復元失敗"); }
            File.Move(vault, path);
            NotifyRestorePath(path);
            Thread.Sleep(delay); // Longer than both refresh timers across the batch.
            return true;
        }
        public bool Redo()
        {
            File.Move(path, vault);
            NotifyRestorePath(path);
            Thread.Sleep(delay);
            return true;
        }
    }

    private static void NotifyRestorePath(string path) => typeof(ExplorerViewModel).Assembly
        .GetType("FastExplorer.Services.FileOperationChanges")!
        .GetMethod("Notify", BindingFlags.Static | BindingFlags.NonPublic)!.Invoke(null, [new[] { path }]);

    private static void CheckBatchRestoreDisplay(string root, int count, bool partialFailure)
    {
        string source = Path.Combine(root, "batch-display-" + count), vault = source + "-vault";
        Directory.CreateDirectory(source); Directory.CreateDirectory(vault);
        File.WriteAllText(Path.Combine(source, "retained.txt"), "retained");
        var operations = Enumerable.Range(0, count).Select(i =>
        {
            string name = $"restore-{i:000}.csv", saved = Path.Combine(vault, name);
            File.WriteAllText(saved, "fixture-" + i);
            return new SlowRestoreOperation(Path.Combine(source, name), saved, count == 7 ? 160 : 8,
                partialFailure && i == count / 2);
        }).ToArray();
        var views = Enumerable.Range(0, 2).Select(i => new DeletedRefreshModel(new FileSystemService((_, _) => { }),
            FakeService(Path.Combine(root, $"batch-display-{count}-settings-{i}.json")))).ToArray();
        foreach (var view in views) { Models.Add(view); Await(view.NavigateToDirectoryAsync(source)); }
        Pump();
        var retained = views.Select(v => v.Items.Single()).ToArray();
        foreach (var (view, item) in views.Zip(retained)) view.SelectedItems.Add(item);
        var history = new UndoRedoService();
        history.AddOperation(new BatchOperation(operations, "まとめて復元"));
        var observed = new List<int>[] { new(), new() };
        var publications = new int[2];
        int expectedDuringWork = 1;
        bool publishedDuringWork = false;
        for (int i = 0; i < views.Length; i++)
        {
            int index = i;
            views[i].PropertyChanged += (_, e) =>
            {
                if (e.PropertyName == nameof(ExplorerViewModel.Items)) publications[index]++;
            };
        }
        var timer = new DispatcherTimer(DispatcherPriority.Render) { Interval = TimeSpan.FromMilliseconds(5) };
        timer.Tick += (_, _) =>
        {
            for (int i = 0; i < views.Length; i++)
            {
                observed[i].Add(views[i].Items.Count);
                if (history.IsExecuting && views[i].Items.Count != expectedDuringWork) publishedDuringWork = true;
            }
        };
        timer.Start();
        try
        {
            CheckTransition(history.UndoAsync, 1, count + (partialFailure ? 0 : 1), !partialFailure);
            Assert(operations.All(op => op.UndoCalls == 1), "A failed restore does not stop later files");
            if (partialFailure)
            {
                Assert(Directory.GetFiles(vault).Length == 1, "Only the failed file remains unrestored");
                CheckTransition(history.UndoAsync, count, count + 1, true);
                Assert(operations.Count(op => op.UndoCalls == 2) == 1, "Retry restores only the failed file");
            }
            Assert(Directory.GetFiles(source).Length == count + 1 && Directory.GetFiles(vault).Length == 0,
                "All restored files exist after completion");
            CheckTransition(history.RedoAsync, count + 1, 1, true);
            CheckTransition(history.UndoAsync, 1, count + 1, true);
            foreach (var (view, item) in views.Zip(retained))
                Assert(view.Items.Contains(item) && view.SelectedItems.Contains(item), "Existing row identity and selection survive publication");
            Assert(Directory.GetFiles(source).Where(p => p.EndsWith(".csv")).All(p => File.ReadAllText(p).StartsWith("fixture-")),
                "Restored file contents remain intact");
        }
        finally { timer.Stop(); }

        void CheckTransition(Func<Task<bool>> execute, int before, int after, bool success)
        {
            foreach (var samples in observed) samples.Clear();
            Array.Clear(publications);
            expectedDuringWork = before;
            publishedDuringWork = false;
            Task<bool> work = execute();
            Await(work);
            Assert(work.Result == success, "Undo/Redo reports the actual batch outcome");
            WaitForTags(() => views.All(v => v.Items.Count == after));
            Pump();
            Assert(!publishedDuringWork, "No successful rows are shown until all restoration attempts finish");
            for (int i = 0; i < views.Length; i++)
            {
                Assert(observed[i].All(n => n == before || n == after),
                    $"Pane {i}: no intermediate rows rendered ({before} -> {after}; seen {string.Join(',', observed[i].Distinct())})");
                Assert(publications[i] == 1, $"Pane {i}: batch has one Items publication (actual {publications[i]})");
            }
            // Wait for the redundant watcher refresh to settle before the next batch.
            var flags = BindingFlags.Instance | BindingFlags.NonPublic;
            WaitForTags(() => views.All(v => !(bool)typeof(ExplorerViewModel).GetField("_refreshPending", flags)!.GetValue(v)! &&
                !(bool)typeof(ExplorerViewModel).GetField("_applyingOperationChanges", flags)!.GetValue(v)! &&
                (typeof(ExplorerViewModel).GetField("_activeNavigationTask", flags)!.GetValue(v) as Task)?.IsCompleted != false));
            Pump();
        }
    }
}

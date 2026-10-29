using System.IO;
using System.Windows;
using System.Windows.Threading;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;

internal static partial class Program
{
    private sealed class AnsweringTransferService(Func<string, string, string> answer) : FileSystemService((_, _) => { })
    {
        internal int Prompts;
        protected override Task<string> ConfirmOverwriteAsync(string source, string destination)
        {
            Interlocked.Increment(ref Prompts);
            return Task.FromResult(answer(source, destination));
        }
    }

    private static void PumpTransfer(Task task)
    {
        var deadline = DateTime.UtcNow.AddSeconds(40);
        while (!task.IsCompleted)
        {
            if (DateTime.UtcNow > deadline) throw new TimeoutException("Transfer did not finish.");
            var frame = new DispatcherFrame();
            Dispatcher.CurrentDispatcher.BeginInvoke(DispatcherPriority.ApplicationIdle, new Action(() => frame.Continue = false));
            Dispatcher.PushFrame(frame);
            Thread.Sleep(1);
        }
        task.GetAwaiter().GetResult();
    }

    private static void CloseTransferModel(ExplorerViewModel model)
    {
        model.CurrentPath = string.Empty;
        model.CleanupTabResources();
        // Test-only dispatchers must not be retained by weak path-change subscriptions in later blocking tests.
        typeof(ExplorerViewModel).GetField("_cachedDispatcher", System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic)!.SetValue(model, null);
    }

    private static void CheckTransferCancellation(string root)
    {
        CheckCancellationExceptionFlow(root);
        var previous = SynchronizationContext.Current;
        SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
        try
        {
            // Both real entry points, copy and move, at first conflict and after five completed files.
            foreach (bool paste in new[] { false, true })
            foreach (bool move in new[] { false, true })
            foreach (int completed in new[] { 0, 5 })
            foreach (int count in new[] { 1, 10 })
            {
                if (completed >= count) continue;
                var folder = Path.Combine(root, $"cancel-{paste}-{move}-{completed}-{count}");
                var source = Path.Combine(folder, "source"); var target = Path.Combine(folder, "target");
                Directory.CreateDirectory(source); Directory.CreateDirectory(target);
                var paths = Enumerable.Range(0, count).Select(i => Path.Combine(source, $"{i:D2}.txt")).ToArray();
                for (int i = 0; i < count; i++)
                {
                    File.WriteAllText(paths[i], "incoming " + i);
                    if (i >= completed) File.WriteAllText(Path.Combine(target, Path.GetFileName(paths[i])), "original " + i);
                }
                var service = new AnsweringTransferService((_, _) => "Cancel");
                var history = paste ? (UndoRedoService)FastExplorer.App.Services.GetService(typeof(UndoRedoService))! : new UndoRedoService();
                history.Clear();
                ExplorerViewModel? vm = null;
                FileTransferContext operation;
                try
                {
                    if (paste)
                    {
                        vm = new ExplorerViewModel(service) { CurrentPath = target, IsHomePage = false };
                        typeof(ExplorerViewModel).GetField("_cachedDispatcher", System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic)!.SetValue(vm, Dispatcher.CurrentDispatcher);
                        var data = new DataObject(); data.SetData(DataFormats.FileDrop, paths);
                        if (move) data.SetData("FastExplorer.CutOperation", true);
                        PumpTransfer(vm.PasteItemsAsync(data));
                        operation = vm.LastTransferOperation!;
                    }
                    else
                    {
                        operation = new FileTransferContext();
                        PumpTransfer(ExplorerPageViewModel.DropItemsWithIntentCoreAsync(paths.ToList(), target, !move, service, history, move, operation));
                    }
                    Assert(operation.IsCancellationRequested && service.Prompts == 1, "Cancellation failed to stop the user operation.");
                    Assert(operation.Items.Count(item => item.Status == TransferStatus.Success) == completed,
                        $"Completed transfers were lost or fabricated ({paste}/{move}/{completed}/{count}): " + string.Join("; ", operation.Items.Select(item => item.Status + ":" + item.Error)));
                    Assert(operation.Items[completed].Status == TransferStatus.Cancelled, "Current conflict was not Cancelled.");
                    Assert(operation.Items.Skip(completed + 1).All(item => item.Status == TransferStatus.NotStarted), "A pending transfer started after cancellation.");
                    for (int i = 0; i < count; i++)
                    {
                        Assert(File.ReadAllText(Path.Combine(target, Path.GetFileName(paths[i]))) == (i < completed ? "incoming " : "original ") + i, "Cancellation damaged completed or existing data.");
                        Assert(File.Exists(paths[i]) == (!move || i >= completed), "Cancellation removed an unprocessed source.");
                    }
                    Assert(history.CanUndo == (completed > 0), "Cancellation recorded invalid Undo history.");
                    if (completed > 0)
                    {
                        Assert(history.Undo(), "Partial-success Undo failed.");
                        Assert(!history.CanUndo && history.CanRedo, "Successful partial batch was not a single history entry.");
                        for (int i = 0; i < completed; i++)
                            Assert(File.Exists(paths[i]) && !File.Exists(Path.Combine(target, Path.GetFileName(paths[i]))), "Undo did not restore the successful subset.");
                        Assert(history.Redo(), "Partial-success Redo failed.");
                    }
                    var fresh = new FileTransferContext();
                    service = new AnsweringTransferService((_, _) => "No");
                    var retry = service.CopyItemWithResultAsync(paths[completed], Path.Combine(target, Path.GetFileName(paths[completed])), fresh);
                    PumpTransfer(retry);
                    Assert(retry.Result.Status == TransferStatus.Skipped && !fresh.IsCancellationRequested, "Cancellation leaked into a new operation.");
                }
                finally { history.Clear(); if (vm != null) { CloseTransferModel(vm); } }
            }

            foreach (bool move in new[] { false, true })
            foreach (bool paste in new[] { false, true })
            {
                var folder = Path.Combine(root, $"all-folders-{move}-{paste}");
                var target = Path.Combine(folder, "target"); Directory.CreateDirectory(target);
                var paths = new List<string>();
                foreach (var name in new[] { "A", "B" })
                {
                    var source = Path.Combine(folder, name); Directory.CreateDirectory(source); paths.Add(source);
                    Directory.CreateDirectory(Path.Combine(target, name));
                    foreach (var file in new[] { "one.txt", "two.txt" })
                    {
                        File.WriteAllText(Path.Combine(source, file), "incoming");
                        File.WriteAllText(Path.Combine(target, name, file), "original");
                    }
                }
                var service = new AnsweringTransferService((_, _) => "YesToAll");
                var operation = new FileTransferContext();
                var history = paste ? (UndoRedoService)FastExplorer.App.Services.GetService(typeof(UndoRedoService))! : new UndoRedoService();
                history.Clear();
                if (paste)
                {
                    var vm = new ExplorerViewModel(service) { CurrentPath = target, IsHomePage = false };
                    typeof(ExplorerViewModel).GetField("_cachedDispatcher", System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic)!.SetValue(vm, Dispatcher.CurrentDispatcher);
                    try
                    {
                        var data = new DataObject(); data.SetData(DataFormats.FileDrop, paths.ToArray());
                        if (move) data.SetData("FastExplorer.CutOperation", true);
                        PumpTransfer(vm.PasteItemsAsync(data));
                        operation = vm.LastTransferOperation!;
                    }
                    finally { CloseTransferModel(vm); }
                }
                else PumpTransfer(ExplorerPageViewModel.DropItemsWithIntentCoreAsync(paths, target, !move, service, history, move, operation));
                Assert(service.Prompts == 1 && operation.OverwriteAll, "YesToAll did not cross top-level folder boundaries.");
                Assert(!history.CanUndo && operation.Items.All(item => item.Status == TransferStatus.Success), "Merge recorded unsafe Undo history or incorrect results.");
                foreach (var name in new[] { "A", "B" })
                    foreach (var file in new[] { "one.txt", "two.txt" })
                        Assert(File.ReadAllText(Path.Combine(target, name, file)) == "incoming", "YesToAll omitted a later conflict.");
            }

            CheckMixedTransferResults(root);
            CheckTransferBoundaryCancellation(root);
            CheckTransferAnswerIsolation(root);
            CheckCancelledTransferRefresh(root);
        }
        finally { SynchronizationContext.SetSynchronizationContext(previous); }
    }

    private static void CheckMixedTransferResults(string root)
    {
        var folder = Path.Combine(root, "mixed-transfer-results"); var target = Path.Combine(folder, "target");
        Directory.CreateDirectory(target);
        var paths = Enumerable.Range(0, 6).Select(i => Path.Combine(folder, i + ".txt")).ToList();
        foreach (var path in paths) File.WriteAllText(path, "source");
        foreach (int i in new[] { 1, 4 }) File.WriteAllText(Path.Combine(target, i + ".txt"), "keep");
        var service = new AnsweringTransferService((source, _) => Path.GetFileName(source) == "1.txt" ? "No" : "Cancel");
        var operation = new FileTransferContext(); var history = new UndoRedoService();
        using (var locked = new FileStream(paths[2], FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            PumpTransfer(ExplorerPageViewModel.DropItemsWithIntentCoreAsync(paths, target, true, service, history, operation: operation));
        Assert(operation.Items.Select(item => item.Status).SequenceEqual(new[] { TransferStatus.Success, TransferStatus.Skipped, TransferStatus.Failed, TransferStatus.Success, TransferStatus.Cancelled, TransferStatus.NotStarted }), "Success/Skip/Failure/Cancel/NotStarted were conflated.");
        Assert(File.ReadAllText(Path.Combine(target, "1.txt")) == "keep" && File.ReadAllText(Path.Combine(target, "4.txt")) == "keep", "Skip or Cancel overwrote existing data.");
        Assert(history.Undo() && !history.CanUndo && File.Exists(paths[2]), "Mixed results registered invalid history.");

        var merge = Path.Combine(folder, "merge"); Directory.CreateDirectory(merge); Directory.CreateDirectory(Path.Combine(target, "merge"));
        File.WriteAllText(Path.Combine(merge, "first.txt"), "first"); File.WriteAllText(Path.Combine(merge, "conflict.txt"), "source");
        File.WriteAllText(Path.Combine(target, "merge", "conflict.txt"), "keep");
        service = new AnsweringTransferService((_, _) => "Cancel"); operation = new FileTransferContext();
        var task = service.CopyItemWithResultAsync(merge, Path.Combine(target, "merge"), operation, recordHistory: true); PumpTransfer(task);
        Assert(task.Result.Status == TransferStatus.Cancelled && task.Result.History == null, "Cancelled merge was registered as a completed copy.");
        Assert(File.ReadAllText(Path.Combine(target, "merge", "conflict.txt")) == "keep", "Cancelled merge changed the conflict.");
        Assert(!Directory.EnumerateFiles(target, ".fastexplorer-*", SearchOption.AllDirectories).Any(), "Cancellation leaked staging files.");

        foreach (bool deleted in new[] { false, true })
        {
            var source = Path.Combine(folder, "edit-" + deleted + ".txt"); var destination = Path.Combine(target, Path.GetFileName(source));
            File.WriteAllText(source, "incoming"); File.WriteAllText(destination, "old");
            service = new AnsweringTransferService((_, path) => { if (deleted) File.Delete(path); else File.WriteAllText(path, "new save"); return "YesToAll"; });
            operation = new FileTransferContext(); var changed = service.CopyItemWithResultAsync(source, destination, operation); PumpTransfer(changed);
            Assert(changed.Result.Status == TransferStatus.Failed && !operation.IsCancellationRequested && !operation.OverwriteAll, "Confirmation validation failure became Skip/Cancel/approval.");
            Assert(deleted ? !File.Exists(destination) : File.ReadAllText(destination) == "new save", "Confirmation overwrote a changed destination.");
        }
        var readonlySource = Path.Combine(folder, "readonly.txt"); var readonlyTarget = Path.Combine(target, "readonly.txt");
        File.WriteAllText(readonlySource, "incoming"); File.WriteAllText(readonlyTarget, "old"); File.SetAttributes(readonlyTarget, FileAttributes.ReadOnly);
        try
        {
            operation = new FileTransferContext { OverwriteAll = true }; service = new AnsweringTransferService((_, _) => throw new Exception("Unexpected prompt"));
            var rejected = service.CopyItemWithResultAsync(readonlySource, readonlyTarget, operation); PumpTransfer(rejected);
            Assert(rejected.Result.Status == TransferStatus.Failed && File.ReadAllText(readonlyTarget) == "old" && service.Prompts == 0, "YesToAll bypassed publication protection.");
        }
        finally { File.SetAttributes(readonlyTarget, FileAttributes.Normal); }
    }

    private static void CheckTransferBoundaryCancellation(string root)
    {
        var source = Path.Combine(root, "staging-cancel-source"); var target = Path.Combine(root, "staging-cancel-target");
        Directory.CreateDirectory(source);
        File.WriteAllText(Path.Combine(source, "a.txt"), "a"); File.WriteAllText(Path.Combine(source, "b.txt"), "b");
        int checks = 0; bool cancelled = false;
        try { FileTransfer.CopyNewDirectoryCancellable(source, target, () => { if (++checks == 3) throw new TransferCancelledException(); }); }
        catch (TransferCancelledException) { cancelled = true; }
        Assert(cancelled && !Directory.Exists(target) && Directory.GetFiles(source).Length == 2, "Staging cancellation published incomplete data or removed source.");
        Assert(!Directory.EnumerateDirectories(root, ".fastexplorer-*").Any(), "Staging cancellation left temporary directories.");

        var operation = new FileTransferContext();
        var item = operation.Plan(source, target, TransferKind.Copy);
        var recovery = new FileRecoveryRequiredException(target, target + ".backup", new IOException("injected"));
        PumpTransfer(operation.ExecuteAsync(item, () => throw recovery));
        Assert(item.Status == TransferStatus.RecoveryRequired && ReferenceEquals(item.Error, recovery), "Recovery details were swallowed into ordinary failure.");
    }

    private static void CheckTransferAnswerIsolation(string root)
    {
        var target = Path.Combine(root, "isolation-target"); Directory.CreateDirectory(target);
        var a = Path.Combine(root, "isolation-a.txt"); var b = Path.Combine(root, "isolation-b.txt");
        File.WriteAllText(a, "new a"); File.WriteAllText(b, "new b");
        File.WriteAllText(Path.Combine(target, Path.GetFileName(a)), "old a"); File.WriteAllText(Path.Combine(target, Path.GetFileName(b)), "old b");
        var first = new FileTransferContext(); var second = new FileTransferContext();
        var yes = new AnsweringTransferService((_, _) => "YesToAll"); var no = new AnsweringTransferService((_, _) => "No");
        var tasks = new[] { yes.CopyItemWithResultAsync(a, Path.Combine(target, Path.GetFileName(a)), first), no.CopyItemWithResultAsync(b, Path.Combine(target, Path.GetFileName(b)), second) };
        PumpTransfer(Task.WhenAll(tasks));
        Assert(first.OperationId != second.OperationId && first.OverwriteAll && !second.OverwriteAll && no.Prompts == 1, "Concurrent answer state leaked.");
        Assert(File.ReadAllText(Path.Combine(target, Path.GetFileName(b))) == "old b", "Another operation inherited YesToAll.");
    }

    private sealed class TransferRefreshModel(FileSystemService service) : ExplorerViewModel(service)
    {
        protected override Task LoadTagsForItemsAsync(List<FileSystemItem> items, CancellationToken token) => Task.CompletedTask;
    }

    private static void CheckCancelledTransferRefresh(string root)
    {
        var source = Path.Combine(root, "refresh-source"); var target = Path.Combine(root, "refresh-target");
        Directory.CreateDirectory(source); Directory.CreateDirectory(target);
        var first = Path.Combine(source, "first.txt"); var conflict = Path.Combine(source, "conflict.txt"); var later = Path.Combine(source, "later.txt");
        File.WriteAllText(first, "first"); File.WriteAllText(conflict, "incoming"); File.WriteAllText(later, "later");
        File.WriteAllText(Path.Combine(target, "conflict.txt"), "original");
        var service = new AnsweringTransferService((_, _) => "Cancel");
        var models = Enumerable.Range(0, 4).Select(_ => new TransferRefreshModel(service) { CurrentPath = target, IsHomePage = false }).ToArray();
        var flags = System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic;
        try
        {
            foreach (var model in models)
            {
                typeof(ExplorerViewModel).GetField("_cachedDispatcher", flags)!.SetValue(model, Dispatcher.CurrentDispatcher);
                // Exercise explicit completion notifications, independent of Watcher delivery.
                model.CleanupFileSystemWatcher();
                var existing = new FileSystemItem { Name = "conflict.txt", FullPath = Path.Combine(target, "conflict.txt"), Size = 8 };
                model.Items.Add(existing); model.SelectedItem = existing;
            }
            PumpTransfer(ExplorerPageViewModel.DropItemsWithIntentCoreAsync(new() { first, conflict, later }, target, true, service, null));
            var deadline = DateTime.UtcNow.AddSeconds(10);
            while (models.Any(model => !model.Items.Any(item => item.Name == "first.txt")))
            {
                if (DateTime.UtcNow > deadline) throw new TimeoutException("Cancelled transfer did not refresh all subscribed views without F5.");
                var frame = new DispatcherFrame();
                Dispatcher.CurrentDispatcher.BeginInvoke(DispatcherPriority.ApplicationIdle, new Action(() => frame.Continue = false));
                Dispatcher.PushFrame(frame); Thread.Sleep(5);
            }
            foreach (var model in models)
                Assert(model.Items.Count == 2 && model.Items.All(item => item.Name != "later.txt") && model.SelectedItem?.Name == "conflict.txt",
                    "Partial completion fabricated skipped/pending rows or lost selection in a subscribed pane/tab.");
        }
        finally { foreach (var model in models) { CloseTransferModel(model); } }
    }
}

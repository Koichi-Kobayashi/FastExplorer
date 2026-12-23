using System.IO;
using System.Reflection;
using System.Windows;
using System.Windows.Input;
using FastExplorer.Helpers;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;

internal static partial class Program
{
    private static void CheckConflictDialogs()
    {
        var root = Path.Combine(Path.GetTempPath(), "FastExplorer-dialog-" + Guid.NewGuid());
        Directory.CreateDirectory(root);
        var from = Path.Combine(root, "source.txt"); var to = Path.Combine(root, "destination.txt");
        File.WriteAllText(from, "incoming"); File.WriteAllText(to, "original");
        var previous = SynchronizationContext.Current;
        SynchronizationContext.SetSynchronizationContext(new System.Windows.Threading.DispatcherSynchronizationContext());
        try
        {
            foreach (bool content in new[] { false, true })
            foreach (string action in new[] { "Yes", "No", "Close", "Escape", "Dismiss" })
            {
                var operation = new FileTransferContext();
                var prompt = new ConflictPrompt(operation, from, to);
                object dialog = content ? new OverwriteContentDialog(new Wpf.Ui.Controls.ContentDialogHost()) : new OverwriteMessageBox();
                var type = content ? typeof(Wpf.Ui.Controls.ContentDialog) : typeof(Wpf.Ui.Controls.MessageBox);
                var resultType = content ? typeof(Wpf.Ui.Controls.ContentDialogResult) : typeof(Wpf.Ui.Controls.MessageBoxResult);
                if (content) OverwriteConfirmation.Configure((OverwriteContentDialog)dialog, prompt);
                else OverwriteConfirmation.Configure((OverwriteMessageBox)dialog, prompt);
                var view = content ? ((OverwriteContentDialog)dialog).Resolution! : ((OverwriteMessageBox)dialog).Resolution!;
                Assert((string)type.GetProperty("PrimaryButtonText")!.GetValue(dialog)! == ConflictResolutionView.Text("ConflictContinue", "続行") &&
                    (string)type.GetProperty("SecondaryButtonText")!.GetValue(dialog)! == "", "Legacy approval footer remained.");
                var completion = Activator.CreateInstance(typeof(TaskCompletionSource<>).MakeGenericType(resultType))!;
                type.GetProperty("Tcs", BindingFlags.Instance | BindingFlags.NonPublic)!.SetValue(dialog, completion);
                Assert(view.ListView.Rows.Count == 1 && !view.ListView.CanContinue, "One conflict did not open as an undecided list.");
                if (action is "Yes" or "No")
                {
                    PumpTransfer(view.ListView.InitializeAsync());
                    view.ListView.SetAll(action == "Yes" ? ConflictAction.Replace : ConflictAction.Skip);
                    Assert((content ? ((OverwriteContentDialog)dialog).Decision : ((OverwriteMessageBox)dialog).Decision) == "Cancel",
                        "A selection committed without Continue.");
                    view.ListView.ApplyChoices();
                }
                else if (action == "Escape")
                {
                    using var source = new System.Windows.Interop.HwndSource(new System.Windows.Interop.HwndSourceParameters("conflict-escape") { Width = 1, Height = 1 });
                    var key = new KeyEventArgs(Keyboard.PrimaryDevice, source, 0, Key.Escape) { RoutedEvent = UIElement.PreviewKeyDownEvent };
                    dialog.GetType().GetMethod("OnPreviewKeyDown", BindingFlags.Instance | BindingFlags.NonPublic)!.Invoke(dialog, [key]);
                    Assert(key.Handled, "Root Escape was not consumed.");
                }
                else if (action == "Close")
                {
                    var buttonType = content ? typeof(Wpf.Ui.Controls.ContentDialogButton) : typeof(Wpf.Ui.Controls.MessageBoxButton);
                    type.GetMethod("OnButtonClick", BindingFlags.Instance | BindingFlags.NonPublic)!.Invoke(dialog, [Enum.Parse(buttonType, "Close")]);
                }
                else if (content) ((OverwriteContentDialog)dialog).Hide();
                else type.GetMethod("OnClosing", BindingFlags.Instance | BindingFlags.NonPublic)!.Invoke(dialog, [new System.ComponentModel.CancelEventArgs()]);
                Assert(((Task)completion.GetType().GetProperty("Task")!.GetValue(completion)!).IsCompleted, "Dialog did not close.");
                string decision = content ? ((OverwriteContentDialog)dialog).Decision : ((OverwriteMessageBox)dialog).Decision;
                Assert(decision == (action is "Yes" or "No" ? action : "Cancel"), "Root dismissal confused Skip and Cancel.");
            }
        }
        finally { SynchronizationContext.SetSynchronizationContext(previous); Directory.Delete(root, true); }
    }

    private static void CheckConflictTransfers(string root)
    {
        var previous = SynchronizationContext.Current;
        SynchronizationContext.SetSynchronizationContext(new System.Windows.Threading.DispatcherSynchronizationContext());
        try
        {
            foreach (int count in new[] { 1, 10 })
            foreach (int conflicts in new[] { 1, 5 })
            {
                if (conflicts > count) continue;
                var folder = Path.Combine(root, $"inventory-{count}-{conflicts}");
                var source = Path.Combine(folder, "from"); var target = Path.Combine(folder, "to");
                Directory.CreateDirectory(source); Directory.CreateDirectory(target);
                var context = new FileTransferContext();
                for (int i = 0; i < count; i++)
                {
                    var path = Path.Combine(source, $"{i}.txt"); File.WriteAllText(path, "incoming");
                    var destination = Path.Combine(target, Path.GetFileName(path));
                    if (i < conflicts) File.WriteAllText(destination, "original");
                    context.Plan(path, destination, TransferKind.Copy);
                }
                context.DiscoverConflicts();
                Assert(context.Conflicts is { Complete: true } && context.Conflicts.Paths.Count == conflicts, "Target count was mistaken for conflict count.");
                var first = context.Items[0]; var prompt = new ConflictPrompt(context, first.SourcePath, first.DestinationPath);
                Assert(prompt.Single == (conflicts == 1) && prompt.Multiple == (conflicts > 1), "Single/multiple classification is wrong.");
                string? answer = null; var view = new ConflictResolutionView(prompt, value => answer = value);
                var list = view.ListView;
                Assert(list.Rows.Count == conflicts && !list.CanContinue, "Known conflicts were not shown immediately or were preapproved.");
                PumpTransfer(list.InitializeAsync());
                list.SetAll(ConflictAction.Replace);
                if (conflicts > 1) list.Rows[1].Action = ConflictAction.Skip;
                list.Rows[0].DetailsExpanded = true;
                Assert(view.GoBack() && !list.Rows[0].DetailsExpanded && !context.IsCancellationRequested, "Closing details cancelled the operation.");
                Assert(context.Choices.Count == 0 && answer == null, "Selection committed a transfer decision before Continue.");
                list.ApplyChoices();
                Assert(answer == "Yes" && context.Choices.Count == conflicts - 1, "Individual choices were not queued.");
            }

            CheckUnifiedConflictList(root);

            foreach (bool paste in new[] { false, true })
            foreach (bool move in new[] { false, true })
            {
                var folder = Path.Combine(root, $"keep-both-{paste}-{move}");
                var source = Path.Combine(folder, "source"); var target = Path.Combine(folder, "target");
                Directory.CreateDirectory(source); Directory.CreateDirectory(target);
                string name = "日本語の資料" + new string('あ', 100) + ".txt";
                var from = Path.Combine(source, name); var to = Path.Combine(target, name);
                File.WriteAllText(from, "incoming"); File.WriteAllText(to, "original");
                var taken = KeepBothName.Candidate(to, 2); File.WriteAllText(taken, "reserved");
                var history = paste ? (UndoRedoService)FastExplorer.App.Services.GetService(typeof(UndoRedoService))! : new UndoRedoService();
                history.Clear(); var context = new FileTransferContext();
                var service = new AnsweringTransferService((_, _) => "KeepBoth");
                if (paste)
                {
                    var model = new FastExplorer.ViewModels.Pages.ExplorerViewModel(service) { CurrentPath = target, IsHomePage = false };
                    typeof(FastExplorer.ViewModels.Pages.ExplorerViewModel).GetField("_cachedDispatcher", BindingFlags.Instance | BindingFlags.NonPublic)!.SetValue(model, System.Windows.Threading.Dispatcher.CurrentDispatcher);
                    try
                    {
                        var data = new DataObject(); data.SetData(DataFormats.FileDrop, new[] { from });
                        if (move) data.SetData("FastExplorer.CutOperation", true);
                        PumpTransfer(model.PasteItemsAsync(data)); context = model.LastTransferOperation!;
                    }
                    finally { CloseTransferModel(model); }
                }
                else PumpTransfer(ExplorerPageViewModel.DropItemsWithIntentCoreAsync(new() { from }, target, !move, service, history, move, context));
                var created = context.Items[0].DestinationPath;
                Assert(context.Items[0].Status == TransferStatus.Success && created == KeepBothName.Candidate(to, 3), "Keep both failed to avoid a reserved name.");
                Assert(File.ReadAllText(to) == "original" && File.ReadAllText(taken) == "reserved" && File.ReadAllText(created) == "incoming", "Keep both overwrote existing data.");
                Assert(File.Exists(from) != move, "Keep both changed copy/move intent.");
                history.Undo(); Assert(!File.Exists(created) && File.ReadAllText(to) == "original" && File.Exists(from), "Keep-both Undo was unsafe.");
                history.Redo(); Assert(File.Exists(created), "Keep-both Redo failed.");
            }

            var mixed = Path.Combine(root, "individual-safety"); Directory.CreateDirectory(mixed);
            var sources = Path.Combine(mixed, "source"); var targets = Path.Combine(mixed, "target");
            Directory.CreateDirectory(sources); Directory.CreateDirectory(targets);
            var paths = Enumerable.Range(0, 5).Select(i => Path.Combine(sources, i + ".txt")).ToList();
            foreach (var path in paths) { File.WriteAllText(path, "incoming"); File.WriteAllText(Path.Combine(targets, Path.GetFileName(path)), "original"); }
            var operation = new FileTransferContext(); int prompts = 0;
            var choicesService = new AnsweringTransferService((_, _) =>
            {
                prompts++;
                foreach (var path in paths.Skip(1))
                {
                    var destination = Path.Combine(targets, Path.GetFileName(path));
                    operation.SetChoice(path, destination, ConflictDetails.Capture(new(path, destination)).Snapshot with { Answer = Path.GetFileName(path) == "1.txt" ? "No" : "Yes" });
                }
                File.WriteAllText(Path.Combine(targets, "2.txt"), "changed after comparison");
                File.Delete(Path.Combine(targets, "3.txt"));
                return "Yes";
            });
            PumpTransfer(ExplorerPageViewModel.DropItemsWithIntentCoreAsync(paths, targets, true, choicesService, null, operation: operation));
            Assert(prompts == 1 && operation.Items[0].Status == TransferStatus.Success && operation.Items[1].Status == TransferStatus.Skipped && operation.Items[2].Status == TransferStatus.Failed && operation.Items[3].Status == TransferStatus.Failed && operation.Items[4].Status == TransferStatus.Success, "Individual choices lost per-item results or validation.");
            Assert(File.ReadAllText(Path.Combine(targets, "2.txt")) == "changed after comparison", "Queued choice overwrote a changed file.");
            Assert(!File.Exists(Path.Combine(targets, "3.txt")), "Deleted comparison target silently became a new-file copy.");
            File.WriteAllText(Path.Combine(targets, "3.txt"), "original");
            var skipService = new AnsweringTransferService((_, _) => "NoToAll");
            var skip = new FileTransferContext();
            PumpTransfer(ExplorerPageViewModel.DropItemsWithIntentCoreAsync(paths, targets, true, skipService, null, operation: skip));
            Assert(skipService.Prompts == 1 && skip.Items.All(item => item.Status == TransferStatus.Skipped), "Bulk skip did not cover the operation.");

            var mergeSource = Path.Combine(root, "keep-both-merge", "from", "folder");
            var mergeTarget = Path.Combine(root, "keep-both-merge", "to", "folder");
            Directory.CreateDirectory(mergeSource); Directory.CreateDirectory(mergeTarget);
            File.WriteAllText(Path.Combine(mergeSource, "shared.txt"), "incoming");
            File.WriteAllText(Path.Combine(mergeTarget, "shared.txt"), "original");
            var mergeHistory = new UndoRedoService(); var merge = new FileTransferContext();
            PumpTransfer(ExplorerPageViewModel.DropItemsWithIntentCoreAsync(new() { mergeSource }, Path.GetDirectoryName(mergeTarget)!, true,
                new AnsweringTransferService((_, _) => "KeepBoth"), mergeHistory, operation: merge));
            Assert(File.ReadAllText(Path.Combine(mergeTarget, "shared (2).txt")) == "incoming" && merge.Items.Single(item => item.Children.Count > 0).History == null,
                "Keep-both merge failed or fabricated a whole-folder history.");
            mergeHistory.Undo();
            Assert(!File.Exists(Path.Combine(mergeTarget, "shared (2).txt")) && File.ReadAllText(Path.Combine(mergeTarget, "shared.txt")) == "original", "Merged keep-both child Undo changed existing data.");

            foreach (bool move in new[] { false, true })
            {
                var race = Path.Combine(root, "keep-both-race-" + move); Directory.CreateDirectory(race);
                var from = Path.Combine(race, "from.txt"); var to = Path.Combine(race, "to.txt");
                File.WriteAllText(from, "incoming"); File.WriteAllText(to, "original");
                var competitor = KeepBothName.Candidate(to, 2); int boundaries = 0;
                Action validate = () =>
                {
                    // This is the existing post-confirmation merge validator boundary, after Exists(candidate).
                    if (++boundaries == 3) File.WriteAllText(competitor, "created concurrently");
                };
                var context = new FileTransferContext();
                var method = typeof(FileSystemService).GetMethod("TransferItemCoreAsync", BindingFlags.Instance | BindingFlags.NonPublic)!;
                var service = new AnsweringTransferService((_, _) => "KeepBoth");
                var transfer = Task.Run(() => (Task<TransferItemResult>)method.Invoke(service,
                    [from, to, move ? TransferKind.Move : TransferKind.Copy, context, true, null, validate])!);
                PumpTransfer(transfer);
                Assert(transfer.Result.Status == TransferStatus.Success && transfer.Result.DestinationPath == KeepBothName.Candidate(to, 3), "A late name collision did not retry safely.");
                Assert(File.ReadAllText(competitor) == "created concurrently" && File.ReadAllText(to) == "original" && File.ReadAllText(transfer.Result.DestinationPath) == "incoming", "Late keep-both collision overwrote data.");
                Assert(File.Exists(from) != move && !Directory.EnumerateFileSystemEntries(race, ".fastexplorer-*").Any(), "Late keep-both collision lost the source or leaked staging files.");
            }

            var longCandidate = KeepBothName.Candidate(Path.Combine(targets, new string('あ', 250) + ".txt"), 100);
            Assert(Path.GetFileName(longCandidate).Length <= 255 && longCandidate.EndsWith(" (100).txt"), "Long keep-both name broke component limits or extension.");
            var huge = Path.Combine(root, "bounded-discovery"); Directory.CreateDirectory(huge);
            var large = new FileTransferContext();
            for (int i = 0; i < TransferConflicts.EntryLimit + 10; i++) large.Plan(paths[0], Path.Combine(targets, i + ".txt"), TransferKind.Copy);
            large.DiscoverConflicts();
            Assert(large.Conflicts is { Complete: false }, "Bounded discovery claimed an exact conflict count.");
            CheckConflictList(root);
            CheckConflictLoading(root);
        }
        finally { SynchronizationContext.SetSynchronizationContext(previous); }
    }
}

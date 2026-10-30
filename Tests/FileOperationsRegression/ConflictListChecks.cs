using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Threading;
using FastExplorer.Helpers;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;

internal static partial class Program
{
    private sealed class ListedTransferService(Func<FileTransferContext> context, bool cancel) : FileSystemService((_, _) => { })
    {
        private readonly Dispatcher _dispatcher = Dispatcher.CurrentDispatcher;
        internal int Prompts;
        protected override async Task<string> ConfirmOverwriteAsync(string source, string destination)
        {
            Prompts++;
            return await await _dispatcher.InvokeAsync(async () =>
            {
                string answer = "Cancel";
                var operation = context();
                var view = new ConflictResolutionView(new(operation, source, destination), value => answer = value);
                var list = view.ListView!;
                Assert(list != null && list.Rows.Count == 5 && !list.CanContinue, "Multiple conflicts did not open as an undecided list.");
                await list!.InitializeAsync();
                list.SetAll(ConflictAction.Skip);
                list.Rows[0].Action = ConflictAction.Replace;
                list.Rows[2].Action = ConflictAction.KeepBoth;
                Assert(list.Rows.Where((_, index) => index is not (0 or 2)).All(row => row.Action == ConflictAction.Skip), "Individual change modified other rows.");
                Assert(operation.Choices.Count == 0 && list.Rows.All(row => File.ReadAllText(row.Path.Destination) == "original"), "Choosing actions changed files or committed decisions.");
                if (!cancel) list.ApplyChoices();
                return answer;
            });
        }
    }

    private static void CheckConflictList(string root)
    {
        foreach (bool paste in new[] { false, true })
        foreach (bool move in new[] { false, true })
        foreach (bool cancel in new[] { false, true })
        {
            var folder = Path.Combine(root, $"list-entry-{paste}-{move}-{cancel}");
            var source = Path.Combine(folder, "source"); var target = Path.Combine(folder, "destination");
            Directory.CreateDirectory(source); Directory.CreateDirectory(target);
            var paths = Enumerable.Range(0, 6).Select(i => Path.Combine(source, $"{i:D2} 日本語の資料.txt")).ToList();
            foreach (var path in paths) File.WriteAllText(path, "incoming");
            foreach (var path in paths.Skip(1)) File.WriteAllText(Path.Combine(target, Path.GetFileName(path)), "original");
            var operation = new FileTransferContext();
            ExplorerViewModel? model = null;
            var service = new ListedTransferService(() => paste ? model!.LastTransferOperation! : operation, cancel);
            var history = paste ? (UndoRedoService)FastExplorer.App.Services.GetService(typeof(UndoRedoService))! : new UndoRedoService();
            history.Clear();
            try
            {
                if (paste)
                {
                    model = new ExplorerViewModel(service) { CurrentPath = target, IsHomePage = false };
                    typeof(ExplorerViewModel).GetField("_cachedDispatcher", System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic)!.SetValue(model, Dispatcher.CurrentDispatcher);
                    var data = new DataObject(); data.SetData(DataFormats.FileDrop, paths.ToArray());
                    if (move) data.SetData("FastExplorer.CutOperation", true);
                    PumpTransfer(model.PasteItemsAsync(data)); operation = model.LastTransferOperation!;
                }
                else PumpTransfer(ExplorerPageViewModel.DropItemsWithIntentCoreAsync(paths, target, !move, service, history, move, operation));
                Assert(service.Prompts == 1, $"Listed decisions were not shared through the operation ({paste}/{move}/{cancel}, prompts={service.Prompts}): " + string.Join("; ", operation.Items.Select(item => item.Status + ":" + item.Error)));
                Assert(operation.Items[0].Status == TransferStatus.Success, "A completed item was rolled back.");
                if (cancel)
                {
                    Assert(operation.IsCancellationRequested && operation.Items[1].Status == TransferStatus.Cancelled && operation.Items.Skip(2).All(item => item.Status == TransferStatus.NotStarted), "List cancellation did not stop pending transfers.");
                    Assert(operation.Choices.Count == 0 && paths.Skip(1).All(path => File.ReadAllText(Path.Combine(target, Path.GetFileName(path))) == "original"), "List cancellation committed choices or changed existing files.");
                }
                else
                {
                    Assert(operation.Items[1].Status == TransferStatus.Success && operation.Items[2].Status == TransferStatus.Skipped && operation.Items[3].Status == TransferStatus.Success && operation.Items.Skip(4).All(item => item.Status == TransferStatus.Skipped), "Listed actions did not match the actual targets.");
                    Assert(File.ReadAllText(Path.Combine(target, Path.GetFileName(paths[1]))) == "incoming" && File.ReadAllText(Path.Combine(target, Path.GetFileName(paths[3]))) == "original", "List replace/keep-both results were wrong.");
                    Assert(File.ReadAllText(operation.Items[3].DestinationPath) == "incoming" && File.Exists(paths[3]) != move, "List keep-both lost copy/move intent.");
                }
                history.Undo();
                Assert(!File.Exists(Path.Combine(target, Path.GetFileName(paths[0]))) && File.Exists(paths[0]), "Safe partial/list history could not be undone.");
                if (!cancel) Assert(!File.Exists(operation.Items[3].DestinationPath) && File.ReadAllText(Path.Combine(target, Path.GetFileName(paths[1]))) == "incoming", "Undo removed an overwrite or retained a safe new file.");
            }
            finally { if (model != null) CloseTransferModel(model); }
        }

        var manySource = Path.Combine(root, "list-many", "source"); var manyTarget = Path.Combine(root, "list-many", "destination");
        Directory.CreateDirectory(manySource); Directory.CreateDirectory(manyTarget);
        var many = new FileTransferContext();
        for (int i = 0; i < 150; i++)
        {
            var from = Path.Combine(manySource, "folder" + i, "同名の資料.txt");
            var to = Path.Combine(manyTarget, "folder" + i, "同名の資料.txt");
            Directory.CreateDirectory(Path.GetDirectoryName(from)!); Directory.CreateDirectory(Path.GetDirectoryName(to)!);
            File.WriteAllText(from, "incoming"); File.WriteAllText(to, "original");
            many.Plan(from, to, TransferKind.Copy);
        }
        many.DiscoverConflicts();
        foreach (var item in many.Items) many.Conflicts!.Observe(new(item.SourcePath, item.DestinationPath));
        var first = many.Items[0]; string? result = null;
        var resolution = new ConflictResolutionView(new(many, first.SourcePath, first.DestinationPath), answer => result = answer);
        var large = resolution.ListView!;
        Assert(large.Rows.Count == 150 && large.Rows.Select(row => row.Location).Distinct().Count() == 150, "Same-name rows lost their distinguishing locations or known conflicts were capped at 32.");
        Assert(large.Rows.All(row => row.Action == ConflictAction.Unselected) && !large.CanContinue, "A new operation inherited actions.");
        bool inputHandled = false;
        var loading = large.InitializeAsync();
        Dispatcher.CurrentDispatcher.BeginInvoke(DispatcherPriority.Input, new Action(() => inputHandled = true));
        PumpTransfer(loading);
        Assert(inputHandled, "Loading list snapshots prevented UI input from running.");
        large.SetAll(ConflictAction.KeepBoth);
        large.Rows[149].Action = ConflictAction.Skip;
        Assert(large.CanContinue && large.Rows.Take(149).All(row => row.Action == ConflictAction.KeepBoth) && result == null && many.Choices.Count == 0, "Bulk/individual list selections were coupled or committed early.");
        large.Rows[0].DetailsExpanded = true;
        Assert(resolution.GoBack() && !large.Rows[0].DetailsExpanded && !many.IsCancellationRequested, "Closing list details cancelled the operation.");
        large.ApplyChoices();
        Assert(result == "KeepBoth" && many.Choices.Count == 149 && many.Choices[FileTransferContext.ChoiceKey(large.Rows[149].Path.Source, large.Rows[149].Path.Destination)].Answer == "No", "Displayed row order was used as transfer identity.");
        var box = (ListBox)large.FindName("ConflictRows");
        Assert(VirtualizingPanel.GetIsVirtualizing(box) && VirtualizingPanel.GetVirtualizationMode(box) == VirtualizationMode.Recycling && ScrollViewer.GetCanContentScroll(box), "Conflict list virtualization was disabled.");
        large.Width = 720; large.Height = 400; large.Measure(new Size(720, 400)); large.Arrange(new Rect(0, 0, 720, 400)); large.UpdateLayout();
        int realized = Enumerable.Range(0, large.Rows.Count).Count(index => box.ItemContainerGenerator.ContainerFromIndex(index) != null);
        Assert(realized > 0 && realized < large.Rows.Count, "List eagerly realized every conflict row.");
        large.Width = 400; large.Measure(new Size(400, 400)); large.Arrange(new Rect(0, 0, 400, 400)); large.UpdateLayout();
        Assert(large.Rows.All(row => row.IsCompact), "Narrow list did not adapt its action column.");
        large.StopLoading();

        var smallOperation = new FileTransferContext();
        foreach (var row in large.Rows.Take(3)) smallOperation.Plan(row.Path.Source, row.Path.Destination, TransferKind.Copy);
        smallOperation.DiscoverConflicts();
        var small = new ConflictListView(new(smallOperation, large.Rows[0].Path.Source, large.Rows[0].Path.Destination), _ => { })
            { Width = 720, MaxHeight = 500 };
        PumpTransfer(small.InitializeAsync());
        void LayoutSmall()
        {
            small.Measure(new Size(720, double.PositiveInfinity));
            small.Arrange(new Rect(new Point(), small.DesiredSize)); small.UpdateLayout();
        }
        LayoutSmall();
        double collapsedHeight = small.DesiredSize.Height;
        Assert(double.IsNaN(small.Height) && collapsedHeight < 450, "Three conflicts retained an oversized fixed-height list.");
        small.Rows[0].DetailsExpanded = true; LayoutSmall();
        Assert(small.DesiredSize.Height > collapsedHeight && small.DesiredSize.Height <= 500, "Details did not grow within the bounded list.");
        foreach (var row in small.Rows) row.DetailsExpanded = true;
        LayoutSmall();
        Assert(small.DesiredSize.Height <= 500 && small.Rows.All(row => row.SourcePath == row.Path.Source && row.DestinationPath == row.Path.Destination), "Expanded details exceeded the cap or reversed source/destination.");
        small.StopLoading();

        var pair = new FileTransferContext();
        var sameDestination = large.Rows[0].Path.Destination;
        pair.SetChoice(large.Rows[0].Path.Source, sameDestination, large.Rows[0].Details!.Snapshot);
        pair.SetChoice(large.Rows[1].Path.Source, sameDestination, large.Rows[1].Details!.Snapshot);
        Assert(pair.Choices.Count == 2, "Two source paths sharing a destination overwrote each other's decision.");
        first.Status = TransferStatus.Success;
        first.DestinationPath = KeepBothName.Candidate(first.DestinationPath, 2);
        var late = many.Items[1];
        var pending = new ConflictPrompt(many, late.SourcePath, late.DestinationPath).KnownPending;
        Assert(pending.Count == 149 && pending.All(path => path.Source != first.SourcePath), "Late conflict discovery offered an already completed keep-both item again.");
    }
}

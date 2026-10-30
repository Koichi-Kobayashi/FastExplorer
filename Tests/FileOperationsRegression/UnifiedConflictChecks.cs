using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Threading;
using FastExplorer.Helpers;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;

internal static partial class Program
{
    private sealed class UnifiedConflictService(Func<FileTransferContext> context, ConflictAction action) : FileSystemService((_, _) => { })
    {
        private readonly Dispatcher _dispatcher = Dispatcher.CurrentDispatcher;
        internal int Prompts;
        protected override async Task<string> ConfirmOverwriteAsync(string source, string destination)
        {
            Prompts++;
            return await await _dispatcher.InvokeAsync(async () =>
            {
                string? answer = null;
                var operation = context();
                var view = new ConflictResolutionView(new(operation, source, destination), value => answer = value);
                var list = view.ListView;
                Assert(list.Rows.Count == 1 && !list.CanContinue, "Single conflict bypassed the undecided list.");
                await list.InitializeAsync();
                list.ApplyChoices();
                Assert(answer == null, "An unselected single conflict was accepted.");
                list.SetAll(action);
                Assert(answer == null && operation.Choices.Count == 0 && File.ReadAllText(destination) == "original",
                    "Single selection modified files or committed before Continue.");
                if (action != ConflictAction.Unselected) list.ApplyChoices();
                view.StopLoading();
                return answer ?? "Cancel";
            });
        }
    }

    private static void CheckUnifiedConflictList(string root)
    {
        foreach (bool paste in new[] { false, true })
        foreach (bool move in new[] { false, true })
        foreach (var action in Enum.GetValues<ConflictAction>())
        {
            var folder = Path.Combine(root, $"unified-single-{paste}-{move}-{action}");
            var source = Path.Combine(folder, "source"); var target = Path.Combine(folder, "destination");
            Directory.CreateDirectory(source); Directory.CreateDirectory(target);
            var from = Path.Combine(source, "資料.txt"); var to = Path.Combine(target, "資料.txt");
            File.WriteAllText(from, "incoming"); File.WriteAllText(to, "original");
            var operation = new FileTransferContext(); ExplorerViewModel? model = null;
            var history = paste ? (UndoRedoService)FastExplorer.App.Services.GetService(typeof(UndoRedoService))! : new UndoRedoService();
            history.Clear();
            var service = new UnifiedConflictService(() => paste ? model!.LastTransferOperation! : operation, action);
            try
            {
                if (paste)
                {
                    model = new ExplorerViewModel(service) { CurrentPath = target, IsHomePage = false };
                    typeof(ExplorerViewModel).GetField("_cachedDispatcher", System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic)!.SetValue(model, Dispatcher.CurrentDispatcher);
                    var data = new DataObject(); data.SetData(DataFormats.FileDrop, new[] { from });
                    if (move) data.SetData("FastExplorer.CutOperation", true);
                    PumpTransfer(model.PasteItemsAsync(data)); operation = model.LastTransferOperation!;
                }
                else PumpTransfer(ExplorerPageViewModel.DropItemsWithIntentCoreAsync(new() { from }, target, !move, service, history, move, operation));
                Assert(service.Prompts == 1, "Single conflict confirmation repeated or was omitted.");
                var result = operation.Items[0];
                if (action == ConflictAction.Unselected)
                    Assert(operation.IsCancellationRequested && result.Status == TransferStatus.Cancelled && File.ReadAllText(to) == "original" && File.Exists(from), "Single list cancellation damaged files.");
                else if (action == ConflictAction.Skip)
                    Assert(!operation.IsCancellationRequested && result.Status == TransferStatus.Skipped && File.ReadAllText(to) == "original" && File.Exists(from), "Single list skip became cancellation or modified files.");
                else
                {
                    Assert(result.Status == TransferStatus.Success && File.ReadAllText(result.DestinationPath) == "incoming" && File.Exists(from) != move, "Single list lost its operation or copy/move intent.");
                    if (action == ConflictAction.KeepBoth)
                    {
                        Assert(result.DestinationPath != to && File.ReadAllText(to) == "original", "Single keep-both overwrote the original.");
                        history.Undo();
                        Assert(!File.Exists(result.DestinationPath) && File.Exists(from) && File.ReadAllText(to) == "original", "Single keep-both history could not be safely undone.");
                    }
                }
            }
            finally { if (model != null) CloseTransferModel(model); }
        }

        foreach (int count in new[] { 1, 2, 5, 16 })
        {
            var folder = Path.Combine(root, "unified-layout-" + count);
            var source = Path.Combine(folder, "source"); var target = Path.Combine(folder, "destination");
            Directory.CreateDirectory(source); Directory.CreateDirectory(target);
            var context = new FileTransferContext();
            for (int i = 0; i < count; i++)
            {
                var from = Path.Combine(source, i + new string('あ', 65) + ".txt");
                var to = Path.Combine(target, i + " different English name.txt");
                File.WriteAllText(from, "incoming"); File.WriteAllText(to, "original"); context.Plan(from, to, TransferKind.Copy);
            }
            context.DiscoverConflicts(); var first = context.Items[0];
            var view = new ConflictResolutionView(new(context, first.SourcePath, first.DestinationPath), _ => { });
            var list = view.ListView; list.Width = 720; list.MaxHeight = 500;
            PumpTransfer(list.InitializeAsync());
            list.Measure(new Size(720, double.PositiveInfinity)); list.Arrange(new Rect(new Point(), list.DesiredSize)); list.UpdateLayout();
            Assert(list.Rows.Count == count && double.IsNaN(list.Height) && list.DesiredSize.Height <= 500, "Unified list count or bounded height is wrong.");
            if (count <= 2) Assert(list.DesiredSize.Height < 400, "Small conflict list retained a large blank area.");
            Assert(((TextBlock)list.FindName("Summary")).Text == string.Format(ConflictResolutionView.Text(count == 1 ? "ConflictListCountOne" : "ConflictListCount", "Found {0} conflicts."), count), "Unified count wording is inconsistent.");
            var row = list.Rows[0];
            Assert(row.Name == Path.GetFileName(first.SourcePath) + " → " + Path.GetFileName(first.DestinationPath), "Filename direction or destination name was lost.");
            Assert(row.SourceDisplayPath == Path.Combine("source", Path.GetFileName(first.SourcePath)) && row.DestinationDisplayPath == Path.Combine("destination", Path.GetFileName(first.DestinationPath)), "Details did not use the planned roots.");
            Assert(row.SourcePath == first.SourcePath && row.DestinationPath == first.DestinationPath && row.AbsolutePaths.Contains(first.SourcePath), "Absolute tooltip identity was lost.");
            Assert(row.IconItem.FullPath == first.SourcePath, "Shell icon used the wrong side.");
            list.Width = 400; list.Measure(new Size(400, double.PositiveInfinity)); list.Arrange(new Rect(new Point(), list.DesiredSize)); list.UpdateLayout();
            Assert(list.Rows.All(item => item.IsCompact) && list.DesiredSize.Width <= 400, "Long names pushed a narrow list beyond its width.");
            view.StopLoading();
        }

        var roots = Path.Combine(root, "planned-folder-roots");
        var fromRoot = Path.Combine(roots, "source"); var toRoot = Path.Combine(roots, "destination");
        var operationRoots = new FileTransferContext();
        foreach (var branch in new[] { "A", "B" })
        {
            Directory.CreateDirectory(Path.Combine(fromRoot, branch)); Directory.CreateDirectory(Path.Combine(toRoot, branch));
            File.WriteAllText(Path.Combine(fromRoot, branch, "same.txt"), "incoming"); File.WriteAllText(Path.Combine(toRoot, branch, "same.txt"), "original");
        }
        operationRoots.Plan(fromRoot, toRoot, TransferKind.Copy); operationRoots.DiscoverConflicts();
        var known = operationRoots.Conflicts!.Paths[0];
        var nestedList = new ConflictListView(new(operationRoots, known.Source, known.Destination), _ => { });
        Assert(nestedList.Rows.Count == 2 && nestedList.Rows.Select(row => row.Location).Distinct().Count() == 2,
            "Same-named nested files lost their distinct locations.");
        Assert(nestedList.Rows.All(row => row.SourceDisplayPath.EndsWith(Path.Combine("source", Path.GetRelativePath(fromRoot, row.SourcePath)), StringComparison.Ordinal)), "Planned folder ancestry was omitted.");
        var outside = new ConflictListRow(new(Path.Combine(root, "elsewhere", "same.txt"), known.Destination), fromRoot, toRoot);
        Assert(outside.SourceDisplayPath == outside.SourcePath, "A late conflict outside the root was shortened misleadingly.");
        nestedList.StopLoading();
    }
}

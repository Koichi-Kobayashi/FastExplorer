using System.Diagnostics;
using System.IO;
using System.Reflection;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;

internal static partial class Program
{
    private sealed class OperationModel(WindowSettingsService settings)
        : ExplorerViewModel(new FileSystemService((_, _) => { }), windowSettingsService: settings)
    {
        internal int LastTagBatch;
        protected override Task LoadTagsForItemsAsync(List<FileSystemItem> items, CancellationToken token)
        { LastTagBatch = items.Count; return Task.CompletedTask; }
    }
    private static void CheckOperationChanges()
    {
        void WaitFor(Func<bool> ready)
        {
            var watch = Stopwatch.StartNew();
            while (!ready()) { if (watch.Elapsed > TimeSpan.FromSeconds(15)) throw new TimeoutException("Explicit operation results did not reach the view."); Run(Task.Delay(10)); }
        }
        OperationModel View(string path)
        {
            var settings = (WindowSettingsService)Activator.CreateInstance(typeof(WindowSettingsService), Private, null,
                [Path.Combine(Root, Guid.NewGuid() + ".json"), null], null)!;
            var model = new OperationModel(settings); Models.Add(model);
            Run(model.NavigateToDirectoryAsync(path));
            typeof(ExplorerViewModel).GetMethod("CleanupFileSystemWatcher", Private)!.Invoke(model, null);
            return model;
        }
        bool Has(ExplorerViewModel view, string path) => view.Items.Any(item => item.FullPath == path);
        var parent = Path.Combine(Root, "explicit-changes"); Directory.CreateDirectory(parent);
        var source = Path.Combine(Root, "explicit-source"); Directory.CreateDirectory(source);
        var retainedPath = Path.Combine(parent, "retained.txt"); File.WriteAllText(retainedPath, "keep");
        var left = View(parent); var right = View(parent);
        typeof(ExplorerViewModel).GetMethod("SetTabVisible", Private)!.Invoke(right, [false]);
        var retained = left.Items.Single(); left.SelectedItem = retained;
        left.SearchText = "only";
        var file = Path.Combine(source, "only.txt"); File.WriteAllText(file, "new file");
        var service = new ConfirmingService(); var copy = service.CopyItemAsync(file, parent); Run(copy);
        var target = Path.Combine(parent, "only.txt");
        WaitFor(() => Has(left, target) && Has(right, target));
        Assert(copy.Result && left.LastTagBatch == 1 && right.LastTagBatch == 1, "Copy reloaded unrelated metadata or failed to reach the hidden duplicate tab.");
        Assert(ReferenceEquals(left.Items.Single(item => item.FullPath == retainedPath), retained) && ReferenceEquals(left.SelectedItem, retained), "Diff update replaced unrelated rows or selection.");
        Assert(left.FilteredItemsView!.Cast<FileSystemItem>().All(item => item.Name.Contains("only")), "Copy reset the active filter.");
        File.WriteAllText(file, "overwritten content is longer");
        copy = service.CopyItemAsync(file, parent, overwrite: true); Run(copy);
        WaitFor(() => left.Items.Single(item => item.FullPath == target).Size == new FileInfo(file).Length);
        Assert(Has(right, target) && copy.Result, "Overwrite result did not refresh existing row metadata.");
        var folderSource = Path.Combine(source, "new-folder"); Directory.CreateDirectory(folderSource);
        File.WriteAllText(Path.Combine(folderSource, "child.txt"), "child");
        copy = service.CopyItemAsync(folderSource, parent); Run(copy);
        var folderTarget = Path.Combine(parent, "new-folder");
        WaitFor(() => Has(left, folderTarget) && Has(right, folderTarget));
        Assert(copy.Result && right.Items.Single(item => item.FullPath == folderTarget).IsDirectory, "Completed folder copy did not appear in duplicate views.");

        // Partial merge: one completed child and one locked source; watcher is absent.
        var batch = Path.Combine(source, "batch"); Directory.CreateDirectory(batch);
        File.WriteAllText(Path.Combine(batch, "good.txt"), "good"); File.WriteAllText(Path.Combine(batch, "locked.txt"), "incoming");
        var batchTarget = Path.Combine(parent, "batch"); Directory.CreateDirectory(batchTarget);
        var lockedTarget = Path.Combine(batchTarget, "locked.txt"); File.WriteAllText(lockedTarget, "keep old");
        var nested = View(batchTarget);
        using (var locked = new FileStream(Path.Combine(batch, "locked.txt"), FileMode.Open, FileAccess.ReadWrite, FileShare.None))
        {
            copy = service.CopyItemAsync(batch, parent, overwrite: true); Run(copy);
            WaitFor(() => Has(nested, Path.Combine(batchTarget, "good.txt")));
            Assert(!copy.Result && Has(nested, lockedTarget) && File.ReadAllText(lockedTarget) == "keep old", "Partial copy hid a completed child or damaged a failed overwrite.");
        }

        // A failed delete must remain; completed recycle deletion must disappear.
        typeof(FileSystemService).GetProperty("RecycleItemOverride", Private)!.SetValue(service,
            (Action<string, bool>)((path, directory) => { if (directory) Directory.Delete(path); else File.Delete(path); }));
        using (var locked = new FileStream(retainedPath, FileMode.Open, FileAccess.Read, FileShare.Read))
            Assert(!service.DeleteToRecycleBin(retainedPath), "Locked deletion reported success.");
        Run(Task.Delay(250)); Assert(Has(left, retainedPath), "Failed delete removed an existing row.");
        var deleted = Task.Run(() => service.DeleteToRecycleBin(target)); Run(deleted);
        WaitFor(() => !Has(left, target) && !Has(right, target)); Assert(deleted.Result, "Successful delete was not acknowledged.");

        // Permanent deletion and Copy Undo/Redo use the same completion channel.
        var planType = typeof(FileSystemService).Assembly.GetType("FastExplorer.Services.DeletionPlan")!;
        Run(Task.Run(() => {
            var plan = planType.GetMethod("Capture", BindingFlags.Static | BindingFlags.NonPublic)!.Invoke(null, [retainedPath]);
            planType.GetMethod("Delete", Private)!.Invoke(plan, null);
        }));
        WaitFor(() => !Has(left, retainedPath) && !Has(right, retainedPath));
        var historyCopy = (Task)typeof(FileSystemService).GetMethod("CopyItemWithHistoryAsync", Private)!.Invoke(service, [file, parent, false])!;
        Run(historyCopy);
        var result = historyCopy.GetType().GetProperty("Result")!.GetValue(historyCopy)!;
        var operation = ((ValueTuple<bool, CopyOperation?>)result).Item2!;
        WaitFor(() => Has(left, target));
        var undo = Task.Run(operation.Undo); Run(undo); WaitFor(() => !Has(left, target)); Assert(undo.Result, "Copy Undo did not reconcile removal.");
        var redo = Task.Run(operation.Redo); Run(redo); WaitFor(() => Has(left, target)); Assert(redo.Result, "Copy Redo did not reconcile restoration.");

        // A result queued for the former path must not leak into a new location.
        var elsewhere = Path.Combine(Root, "explicit-elsewhere"); Directory.CreateDirectory(elsewhere);
        Run(left.NavigateToDirectoryAsync(elsewhere));
        File.WriteAllText(file, "updated in former tab path"); copy = service.CopyItemAsync(file, parent, true); Run(copy);
        Run(Task.Delay(250));
        Assert(left.CurrentPath == elsewhere && left.Items.Count == 0 && Has(right, target), "Late completion populated the wrong folder.");
        var pasted = Path.Combine(source, "pasted.txt"); File.WriteAllText(pasted, "clipboard");
        var data = new System.Windows.DataObject();
        var drop = new System.Collections.Specialized.StringCollection { pasted }; data.SetFileDropList(drop);
        Run((Task)typeof(ExplorerViewModel).GetMethod("PasteItemsAsync", Private)!.Invoke(right, [data])!);
        WaitFor(() => Has(right, Path.Combine(parent, "pasted.txt")));
        Assert(left.Items.Count == 0, "Clipboard paste into a previous pane destination changed an unrelated current folder.");
        CheckRecycleRestorationView(View, WaitFor);
    }

    private sealed class RestoreShell(RestoreBin bin) { public object NameSpace(int _) => bin; }
    private sealed class RestoreBin(RestoreEntry entry) { public object Items() => new RestoreEntries(entry); }
    private sealed class RestoreEntries(RestoreEntry entry) { public int Count => 1; public object? Item(int index) => index == 0 ? entry : null; }
    private sealed class RestoreEntry(string physical, string original)
    {
        public string Path => physical;
        public string Name => System.IO.Path.GetFileName(original);
        public object? ExtendedProperty(string key) => key switch {
            "System.Recycle.DeletedFrom" => System.IO.Path.GetDirectoryName(original),
            "System.Recycle.DateDeleted" => DateTime.SpecifyKind(DateTime.UtcNow, DateTimeKind.Unspecified),
            "System.ItemNameDisplay" => Name, _ => null };
        public void InvokeVerb(string verb) { if (verb != "undelete") throw new InvalidOperationException(); File.Move(physical, original); }
    }
    private static void CheckRecycleRestorationView(Func<string, OperationModel> view, Action<Func<bool>> wait)
    {
        var parent = Path.Combine(Root, "explicit-recycle"); Directory.CreateDirectory(parent);
        var original = Path.Combine(parent, "restore.txt"); var physical = Path.Combine(Root, "$Rrestore.txt");
        File.WriteAllText(original, "restore me"); var model = view(parent);
        var service = new FileSystemService();
        typeof(FileSystemService).GetProperty("RecycleItemOverride", Private)!.SetValue(service, (Action<string, bool>)((path, _) => File.Move(path, physical)));
        var deletion = Task.Run(() => service.DeleteToRecycleBin(original)); Run(deletion);
        wait(() => model.Items.Count == 0); Assert(deletion.Result, "Recycle fixture did not delete.");
        var bin = new RecycleBinService();
        typeof(RecycleBinService).GetProperty("ShellFactoryOverride", Private)!.SetValue(bin, (Func<object?>)(() => new RestoreShell(new RestoreBin(new RestoreEntry(physical, original)))));
        var operation = new DeleteOperation(original, false, bin); var history = new UndoRedoService(); history.AddOperation(operation);
        var undo = history.UndoAsync(); Run(undo);
        Assert(undo.Result, "Recycle Undo failed."); wait(() => model.Items.Any(item => item.FullPath == original));
        Assert(File.ReadAllText(original) == "restore me", "Recycle Undo lost restored data.");
    }
}

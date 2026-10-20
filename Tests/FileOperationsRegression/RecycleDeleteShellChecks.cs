using System.IO;
using System.Reflection;
using System.Windows.Threading;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;

internal static partial class Program
{
    private sealed class DeleteShell(DeleteBin bin)
    {
        public object? NameSpace(int id) => id == 10 ? bin : null;
    }
    private sealed class DeleteBin(List<DeleteBinItem> entries)
    {
        public object Items() => this;
        public int Count => entries.Count;
        public object? Item(int index) => index >= 0 && index < entries.Count ? entries[index] : null;
    }
    private sealed record DeleteBinItem(string Path, string Original, DateTime Deleted)
    {
        public string Name => System.IO.Path.GetFileNameWithoutExtension(Original);
        public object? ExtendedProperty(string name) => name switch
        {
            "System.Recycle.DeletedFrom" => System.IO.Path.GetDirectoryName(Original),
            "System.Recycle.DateDeleted" => Deleted,
            "System.ItemNameDisplay" => System.IO.Path.GetFileName(Original),
            _ => null
        };
    }

    private static void PumpRecycleDelete(Task task)
    {
        while (!task.IsCompleted)
        {
            var frame = new DispatcherFrame();
            Dispatcher.CurrentDispatcher.BeginInvoke(DispatcherPriority.ApplicationIdle,
                new Action(() => frame.Continue = false));
            Dispatcher.PushFrame(frame);
            Thread.Sleep(1);
        }
        task.GetAwaiter().GetResult();
    }

    private static void CheckRecycleDeleteShell(string root)
    {
        var service = (RecycleBinService)FastExplorer.App.Services.GetService(typeof(RecycleBinService))!;
        var flags = BindingFlags.Instance | BindingFlags.NonPublic;
        var factory = typeof(RecycleBinService).GetProperty("ShellFactoryOverride", flags)!;
        var delete = typeof(RecycleBinService).GetProperty("DeleteShellItemOverride", flags)!;
        var oldFactory = factory.GetValue(service);
        var oldDelete = delete.GetValue(service);
        var oldContext = SynchronizationContext.Current;
        SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
        try
        {
            foreach (bool directory in new[] { false, true })
            foreach (string mode in new[] { "success", "cancel", "decline", "noop", "ambiguous", "wrong-location", "wrong-generation" })
            {
                var fixture = System.IO.Path.Combine(root, $"delete-shell-{directory}-{mode}");
                Directory.CreateDirectory(fixture);
                var original = System.IO.Path.Combine(fixture, "original.txt");
                var recycled = System.IO.Path.Combine(fixture, "$Rfixture.txt");
                File.WriteAllText(original, "unrelated replacement at original location");
                if (directory) Directory.CreateDirectory(recycled);
                var data = directory ? System.IO.Path.Combine(recycled, "data.txt") : recycled;
                File.WriteAllText(data, "recycled contents");
                var date = DateTime.UtcNow;
                var entry = new DeleteBinItem(recycled,
                    mode == "wrong-location" ? System.IO.Path.Combine(fixture, "elsewhere", "original.txt") : original,
                    mode == "wrong-generation" ? date.AddDays(-1) : date);
                var entries = new List<DeleteBinItem> { entry };
                if (mode == "ambiguous") entries.Add(entry);
                factory.SetValue(service, (Func<object?>)(() => new DeleteShell(new DeleteBin(entries))));
                int calls = 0;
                delete.SetValue(service, (Func<object, bool>)(item =>
                {
                    Assert(ReferenceEquals(item, entry), "Delete must use the matched recycle shell item.");
                    Assert(Thread.CurrentThread.GetApartmentState() == ApartmentState.STA,
                        "Recycle deletion must run in an STA worker.");
                    calls++;
                    if (mode == "success")
                    {
                        if (directory) Directory.Delete(recycled, true); else File.Delete(recycled);
                    }
                    return mode != "cancel";
                }));
                var vm = new ExplorerViewModel(new FileSystemService((_, _) => { }))
                {
                    CurrentPath = "shell:RecycleBinFolder", IsHomePage = false, IsRecycleBinView = true
                };
                var selected = new FileSystemItem
                {
                    Name = "original.txt", FullPath = original, OriginalPath = fixture,
                    DeletedDate = date.ToLocalTime(), IsDirectory = directory
                };
                vm.Items.Add(selected); vm.SelectedItem = selected;
                int confirmations = 0;
                var uiThread = Environment.CurrentManagedThreadId;
                typeof(ExplorerViewModel).GetProperty("ConfirmRecycleBinDeletionOverride", flags)!.SetValue(vm,
                    (Func<string, Task<bool>>)(message =>
                    {
                        confirmations++;
                        Assert(Environment.CurrentManagedThreadId == uiThread && message.Contains(selected.Name),
                            "Recycle confirmation must name the selected item and run on the UI thread.");
                        return Task.FromResult(mode != "decline");
                    }));
                try
                {
                    PumpRecycleDelete(vm.DeleteItemsCommand.ExecuteAsync(null));
                    Assert(confirmations == 1, "Recycle deletion must ask for confirmation exactly once.");
                    Assert(vm.Items.Contains(selected) == (mode != "success"),
                        "Delete command must remove only successfully deleted recycle items: " + mode);
                    Assert(calls == (mode is "success" or "cancel" or "noop" ? 1 : 0),
                        "Cancelled, ambiguous or mismatched deletion must not be retried: " + mode);
                    Assert(File.ReadAllText(original) == "unrelated replacement at original location",
                        "Recycle Delete command changed an unrelated file at the original path.");
                    if (mode != "success") Assert(File.ReadAllText(data) == "recycled contents",
                        "Unsuccessful recycle deletion changed the selected data.");
                }
                finally { typeof(ExplorerViewModel).GetMethod("CleanupTabResources", flags)!.Invoke(vm, null); }
            }
        }
        finally
        {
            factory.SetValue(service, oldFactory); delete.SetValue(service, oldDelete);
            SynchronizationContext.SetSynchronizationContext(oldContext);
        }
    }

    private static void CheckRecycleDeleteConfirmation()
    {
        var flags = BindingFlags.Instance | BindingFlags.NonPublic;
        var vm = new ExplorerViewModel(new FileSystemService((_, _) => { }));
        var items = new[]
        {
            new FileSystemItem { Name = "first.txt", FullPath = "C:\\fixture\\first.txt" },
            new FileSystemItem { Name = "second.txt", FullPath = "C:\\fixture\\second.txt" }
        };
        foreach (var item in items) vm.Items.Add(item);
        try
        {
            int confirmations = 0;
            typeof(ExplorerViewModel).GetProperty("ConfirmRecycleBinDeletionOverride", flags)!.SetValue(vm,
                (Func<string, Task<bool>>)(message =>
                {
                    confirmations++;
                    Assert(message.Contains('2'), "Batch confirmation must show the number of items.");
                    return Task.FromResult(false);
                }));
            var delete = typeof(ExplorerViewModel).GetMethod("DeleteRecycleBinItemsAsync", flags)!;
            PumpRecycleDelete((Task)delete.Invoke(vm, [items])!);
            Assert(confirmations == 1 && vm.Items.Count == 2, "Declining a batch must keep all selected items.");

            var pending = new TaskCompletionSource<bool>();
            var paths = new List<string>();
            var process = typeof(ExplorerViewModel).GetMethod("ProcessRecycleBinItemsAsync", BindingFlags.NonPublic | BindingFlags.Static)!;
            var operation = (Task)process.Invoke(null, [items, vm,
                (Func<string, DateTime?, Task<bool>>)((path, _) => { paths.Add(path); return Task.FromResult(true); }),
                null, (Func<Task<bool>>)(() => pending.Task)])!;
            Assert(paths.Count == 0, "Deletion started before confirmation was answered.");
            items[1].FullPath = "C:\\fixture\\replacement.txt";
            pending.SetResult(true);
            PumpRecycleDelete(operation);
            Assert(paths.SequenceEqual(new[] { "C:\\fixture\\first.txt", "C:\\fixture\\second.txt" }) && vm.Items.Contains(items[1]),
                "Pending confirmation must preserve its original targets and keep a changed view item.");
        }
        finally { typeof(ExplorerViewModel).GetMethod("CleanupTabResources", flags)!.Invoke(vm, null); }
    }

    private static void CheckRealRecycleDelete(string root)
    {
        var service = new RecycleBinService();
        var flags = BindingFlags.NonPublic | BindingFlags.Instance;
        var nativeDelete = typeof(RecycleBinService).GetMethod("DeleteShellItem", BindingFlags.NonPublic | BindingFlags.Static)!;
        // 自分で作った一時項目だけを削除する。確認UI以外は本番と同じShell APIを通す。
        typeof(RecycleBinService).GetProperty("DeleteShellItemOverride", flags)!.SetValue(service,
            (Func<object, bool>)(item => (bool)nativeDelete.Invoke(null, [item, false])!));
        foreach (bool directory in new[] { false, true })
        {
            string path = Path.Combine(root, directory ? "real-delete-folder" : "real-delete-file.txt");
            if (directory) Directory.CreateDirectory(path);
            File.WriteAllText(directory ? Path.Combine(path, "contents.txt") : path, "isolated recycle deletion fixture");
            Assert(new FileSystemService((_, _) => { }).DeleteToRecycleBin(path), "Could not recycle the isolated delete fixture.");
            File.WriteAllText(path, "unrelated new file");
            var task = service.DeleteFromRecycleBinAsync(path);
            PumpRecycleDelete(task);
            Assert(task.Result, "Native recycle deletion failed for its isolated fixture: " + path);
            Assert(File.ReadAllText(path) == "unrelated new file", "Native deletion changed the new file at the original path.");
            Console.WriteLine("PASS native recycle deletion: " + (directory ? "folder" : "file"));
        }
    }
}

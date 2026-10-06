using System.IO;
using System.Reflection;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;

internal static partial class Program
{
    private static void CheckPendingPasteTargets(string root)
    {
        var parent = Path.Combine(root, "pending-cut-paste"); var target = Path.Combine(parent, "target");
        Directory.CreateDirectory(target);
        var first = Path.Combine(parent, "first.txt"); var second = Path.Combine(parent, "second.txt");
        File.WriteAllText(first, "first data"); File.WriteAllText(second, "selected original");
        var service = new FileSystemService((from, _) =>
        {
            if (from != first) return;
            File.Move(second, second + ".original"); File.WriteAllText(second, "replacement data");
        });
        var vm = new FastExplorer.ViewModels.Pages.ExplorerViewModel(service) { CurrentPath = target, IsHomePage = false };
        var history = (UndoRedoService)FastExplorer.App.Services.GetService(typeof(UndoRedoService))!;
        history.Clear();
        var previous = SynchronizationContext.Current;
        SynchronizationContext.SetSynchronizationContext(new System.Windows.Threading.DispatcherSynchronizationContext());
        try
        {
            var data = new System.Windows.DataObject(); data.SetData(System.Windows.DataFormats.FileDrop, new[] { first, second });
            data.SetData("FastExplorer.CutOperation", true);
            var task = (Task)vm.GetType().GetMethod("PasteItemsAsync", BindingFlags.Instance | BindingFlags.NonPublic)!.Invoke(vm, [data])!;
            var deadline = DateTime.UtcNow.AddSeconds(15);
            while (!task.IsCompleted)
            {
                if (DateTime.UtcNow > deadline) throw new TimeoutException("Pending paste timed out.");
                var frame = new System.Windows.Threading.DispatcherFrame();
                System.Windows.Threading.Dispatcher.CurrentDispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.ApplicationIdle,
                    new Action(() => frame.Continue = false));
                System.Windows.Threading.Dispatcher.PushFrame(frame);
            }
            task.GetAwaiter().GetResult();
            Assert(File.ReadAllText(Path.Combine(target, "first.txt")) == "first data", "Cut paste lost its valid first item.");
            Assert(File.ReadAllText(second) == "replacement data" && !File.Exists(Path.Combine(target, "second.txt")), "Cut paste moved a replacement while processing an earlier item.");
            Assert(File.ReadAllText(second + ".original") == "selected original", "Cut paste damaged the displaced original.");
            Assert(history.Undo() && File.ReadAllText(first) == "first data" && File.ReadAllText(second) == "replacement data", "Cut paste Undo affected an unrelated replacement.");
        }
        finally { history.Clear(); vm.CurrentPath = string.Empty; SynchronizationContext.SetSynchronizationContext(previous); }
    }

    private static async Task CheckPendingDropTargets(string root)
    {
        var drop = typeof(ExplorerPageViewModel).GetMethod("DropItemsCoreAsync", BindingFlags.Static | BindingFlags.NonPublic)!;
        foreach (bool copy in new[] { false, true })
        foreach (bool replace in new[] { false, true })
        {
            var parent = Path.Combine(root, $"pending-drop-{copy}-{replace}"); var target = Path.Combine(parent, "target");
            Directory.CreateDirectory(target);
            var first = Path.Combine(parent, "first.txt"); var second = Path.Combine(parent, "second.txt");
            var unselected = Path.Combine(parent, "unselected.txt");
            File.WriteAllText(first, "first data"); File.WriteAllText(second, "second data"); File.WriteAllText(unselected, "unselected data");
            File.WriteAllText(Path.Combine(target, "first.txt"), "existing data");
            var sources = new List<string> { first, second };
            var service = new PendingTransferService((_, _) =>
            {
                if (replace) { File.Move(second, second + ".original"); File.WriteAllText(second, "new unrelated data"); }
                else { sources.Clear(); sources.Add(unselected); }
            });
            var history = new UndoRedoService();
            Assert(await (Task<bool>)drop.Invoke(null, [sources, target, copy, service, history])!, "Pending drop did not finish its valid first item.");
            Assert(File.ReadAllText(unselected) == "unselected data" && !File.Exists(Path.Combine(target, "unselected.txt")), "Pending drop operated on a newly selected source.");
            if (replace)
            {
                Assert(File.ReadAllText(second) == "new unrelated data" && !File.Exists(Path.Combine(target, "second.txt")), "Pending drop moved/copied a replacement at the selected source path.");
                Assert(File.ReadAllText(second + ".original") == "second data", "Pending drop damaged the original item.");
            }
            else
            {
                Assert(File.ReadAllText(Path.Combine(target, "second.txt")) == "second data" && File.Exists(second) == copy, "Pending drop lost its fixed source list or ignored copy intent.");
                Assert(history.Undo() && File.ReadAllText(second) == "second data", "Pending drop Undo did not preserve original source contents.");
            }
        }
    }
}

using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Windows;
using System.Windows.Threading;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using Microsoft.VisualBasic.FileIO;
using Dialog = Wpf.Ui.Controls.MessageBox;
using FileSystem = Microsoft.VisualBasic.FileIO.FileSystem;

internal static partial class Program
{
    private static void CheckDeletePerformance(string root, bool expectBackground)
    {
        var app = new Application { ShutdownMode = ShutdownMode.OnExplicitShutdown };
        app.Resources.MergedDictionaries.Add(new Wpf.Ui.Markup.ThemesDictionary());
        app.Resources.MergedDictionaries.Add(new Wpf.Ui.Markup.ControlsDictionary());
        var dispatcher = app.Dispatcher;
        var run = dispatcher.InvokeAsync(async () =>
        {
            var owner = new Window { Width = 100, Height = 100, ShowInTaskbar = false, Opacity = 0, Style = new Style(typeof(Window)) };
            app.MainWindow = owner;
            owner.Show();
            await MeasureDeletionAsync(root, 1, nested: false, retries: 0, expectBackground); // Warm up WPF and Shell.
            foreach (var (count, nested, retries) in new[]
                { (1, false, 0), (100, false, 0), (1000, false, 0), (10000, false, 0), (10000, true, 0), (10000, true, 3) })
                await MeasureDeletionAsync(root, count, nested, retries, expectBackground);
        });
        var task = run.Task.Unwrap();
        _ = task.ContinueWith(_ => dispatcher.BeginInvokeShutdown(DispatcherPriority.Normal), TaskScheduler.Default);
        Dispatcher.Run();
        task.GetAwaiter().GetResult();
    }

    private static async Task MeasureDeletionAsync(string root, int count, bool nested, int retries, bool expectBackground)
    {
        var parent = Path.Combine(root, Guid.NewGuid().ToString("N"));
        var target = Path.Combine(parent, count == 1 ? "delete.txt" : "delete-folder");
        Directory.CreateDirectory(parent);
        var retained = Path.Combine(parent, "retain.txt");
        File.WriteAllText(retained, "retain");
        if (count == 1) File.WriteAllText(target, "fixture");
        else
        {
            Directory.CreateDirectory(target);
            var destinations = nested ? Enumerable.Range(0, 20).Select(i =>
                Directory.CreateDirectory(Path.Combine(target, $"group-{i / 5}", $"child-{i}", "leaf")).FullName).ToArray() : [target];
            for (int i = 0; i < count; i++) File.WriteAllText(Path.Combine(destinations[i % destinations.Length], $"{i}.txt"), "fixture");
        }

        var dispatcher = Application.Current.Dispatcher;
        var history = (UndoRedoService)FastExplorer.App.Services.GetService(typeof(UndoRedoService))!;
        history.Clear();
        var files = new FileSystemService((_, _) => { });
        var model = new DeleteBenchmarkModel(files);
        try
        {
            await model.NavigateToDirectoryAsync(parent);
            model.SelectedItem = model.Items.Single(item => item.FullPath == target);
            using var watcher = new FileSystemWatcher(parent) { NotifyFilter = NotifyFilters.FileName | NotifyFilters.DirectoryName };
            int watchEvents = 0, dispatcherPosts = 0, attempts = 0, ranOnUi = 0;
            ApartmentState apartment = ApartmentState.Unknown;
            watcher.Deleted += (_, e) => { if (e.FullPath == target) Interlocked.Increment(ref watchEvents); };
            watcher.EnableRaisingEvents = true;

            var flags = BindingFlags.Instance | BindingFlags.NonPublic;
            var click = typeof(Dialog).GetMethod("OnButtonClick", flags)!;
            var time = new Stopwatch();
            double dialogShown = 0, confirmed = 0, started = 0, shellDuration = 0, listUpdated = 0, maxInputDelay = 0;
            files.RecycleItemOverride = (path, directory) =>
            {
                Assert(path == target, "Delete operated outside the benchmark target.");
                if (attempts++ == 0) started = time.Elapsed.TotalMilliseconds;
                if (dispatcher.CheckAccess()) ranOnUi++;
                apartment = Thread.CurrentThread.GetApartmentState();
                if (attempts <= retries) throw new IOException("Injected directory-not-empty retry", unchecked((int)0x80070091));
                var shell = Stopwatch.StartNew();
                if (directory) FileSystem.DeleteDirectory(path, UIOption.OnlyErrorDialogs, RecycleOption.SendToRecycleBin, UICancelOption.ThrowException);
                else FileSystem.DeleteFile(path, UIOption.OnlyErrorDialogs, RecycleOption.SendToRecycleBin, UICancelOption.ThrowException);
                shellDuration = shell.Elapsed.TotalMilliseconds;
            };
            var accept = new DispatcherTimer(DispatcherPriority.Input) { Interval = TimeSpan.FromMilliseconds(1) };
            accept.Tick += (_, _) =>
            {
                var dialog = Application.Current.Windows.OfType<Dialog>().FirstOrDefault(window => window.IsLoaded);
                if (dialog == null) return;
                accept.Stop();
                dialogShown = time.Elapsed.TotalMilliseconds;
                confirmed = time.Elapsed.TotalMilliseconds;
                click.Invoke(dialog, [Wpf.Ui.Controls.MessageBoxButton.Primary]);
            };
            model.Items.CollectionChanged += (_, _) =>
            {
                if (listUpdated == 0 && model.Items.All(item => item.FullPath != target)) listUpdated = time.Elapsed.TotalMilliseconds;
            };

            DispatcherHookEventHandler posted = (_, _) => Interlocked.Increment(ref dispatcherPosts);
            dispatcher.Hooks.OperationPosted += posted;
            using var stop = new CancellationTokenSource();
            var probe = Task.Run(async () =>
            {
                while (!stop.IsCancellationRequested)
                {
                    var queued = Stopwatch.GetTimestamp();
                    await dispatcher.InvokeAsync(() =>
                        maxInputDelay = Math.Max(maxInputDelay, Stopwatch.GetElapsedTime(queued).TotalMilliseconds), DispatcherPriority.Input);
                    await Task.Delay(5);
                }
            });
            double returned, finished;
            try
            {
                time.Start();
                accept.Start();
                var deletion = model.DeleteItemsCommand.ExecuteAsync(null);
                returned = time.Elapsed.TotalMilliseconds;
                await deletion.WaitAsync(TimeSpan.FromSeconds(30));
                finished = time.Elapsed.TotalMilliseconds;
                while (listUpdated == 0 && time.Elapsed < TimeSpan.FromSeconds(35)) await Task.Delay(5);
            }
            finally
            {
                accept.Stop();
                stop.Cancel();
                await probe;
                dispatcher.Hooks.OperationPosted -= posted;
            }
            Console.WriteLine($"files={count} nested={nested} retries={retries} return={returned:F1} dialog={dialogShown:F1} confirmed={confirmed:F1} start={started:F1} finish={finished:F1} shell={shellDuration:F1} maxInput={maxInputDelay:F1} list={listUpdated:F1} listAfterFinish={listUpdated - finished:F1} watcher={watchEvents} posts={dispatcherPosts} shellOnUi={ranOnUi}/{attempts} apartment={apartment}");
            Assert(attempts == retries + 1 && apartment == ApartmentState.STA && listUpdated > 0 && File.ReadAllText(retained) == "retain",
                "Deletion did not complete and reconcile only its own fixture.");
            Assert(await history.UndoAsync() && (File.Exists(target) || Directory.Exists(target)), "Fixture was not recoverable from the Recycle Bin.");
            if (expectBackground) Assert(ranOnUi == 0, "A Shell delete or retry ran on the UI thread.");
        }
        finally { model.CleanupTabResources(); }
    }

    private sealed class DeleteBenchmarkModel(FileSystemService files) : ExplorerViewModel(files)
    {
        protected override Task LoadTagsForItemsAsync(List<FileSystemItem> items, CancellationToken ct) => Task.CompletedTask;
    }
}

using System.Diagnostics;
using System.Collections.Specialized;
using System.IO;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Threading;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;

internal static class Program
{
    private const BindingFlags Private = BindingFlags.Instance | BindingFlags.NonPublic;
    private static readonly string Root = Path.Combine(Path.GetTempPath(), "FastExplorer-ui-work-" + Guid.NewGuid());
    private static readonly List<ExplorerViewModel> Models = new();
    private static int checks;
    private static void Assert(bool value, string message) { checks++; if (!value) throw new InvalidOperationException(message); }
    private static void Run(Task task)
    {
        var clock = Stopwatch.StartNew();
        while (!task.IsCompleted) {
            if (clock.Elapsed > TimeSpan.FromSeconds(60)) throw new TimeoutException("UI work timed out.");
            // Allow the edit completion probe at ContextIdle to run before ending this frame.
            var frame = new DispatcherFrame(); Dispatcher.CurrentDispatcher.BeginInvoke(DispatcherPriority.SystemIdle, new Action(() => frame.Continue = false));
            Dispatcher.PushFrame(frame); Thread.Sleep(1);
        }
        task.GetAwaiter().GetResult();
    }
    private static Task Pending(ExplorerViewModel model, string property) => (Task)typeof(ExplorerViewModel).GetProperty(property, Private)!.GetValue(model)!;
    private static bool InputGate(Action? action = null)
    {
        using var gate = new ManualResetEventSlim();
        var input = Application.Current.Dispatcher.InvokeAsync(() => { action?.Invoke(); gate.Set(); }, DispatcherPriority.Input);
        bool answered = gate.Wait(TimeSpan.FromSeconds(3)); if (!answered) input.Abort(); return answered;
    }
    private static ExplorerViewModel Model()
    {
        var service = (WindowSettingsService)Activator.CreateInstance(typeof(WindowSettingsService), Private, null, [Path.Combine(Root, Guid.NewGuid() + ".json"), null], null)!;
        var model = new ExplorerViewModel(new FileSystemService((_, _) => { }), windowSettingsService: service); model.IsHomePage = false;
        SetWindowsRecentFiles(model, _ => []);
        Models.Add(model); return model;
    }
    private static FileSystemItem Row(int i) => new() { Name = $"item-{i:00000}.txt", FullPath = Path.Combine(Root, $"item-{i:00000}.txt"), Size = i, Extension = ".txt" };
    private static void SetWindowsRecentFiles(ExplorerViewModel model, Func<CancellationToken, IEnumerable<string>> enumerate)
        => typeof(ExplorerViewModel).GetProperty("WindowsRecentFilePaths", Private)!.SetValue(model, enumerate);
    [STAThread]
    private static int Main()
    {
        Directory.CreateDirectory(Root);
        var app = new Application { ShutdownMode = ShutdownMode.OnExplicitShutdown };
        SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
        int failures = 0, audits = 0;
        void Audit(string name, Action action) { audits++; try { action(); Console.WriteLine("PASS " + name); } catch (Exception ex) { failures++; Console.WriteLine("FAIL " + name + ": " + (ex.InnerException ?? ex).Message); } }
        try {
            Audit("unchanged and cancelled grid edits release page input state", () => {
                // Commit is dispatched after CellEditEnding. A constructor-less page has no Dispatcher,
                // and a detached DataGridRow cannot resolve the editing grid or tab.
                foreach (var name in new[] { "ThemesDictionary", "ControlsDictionary" })
                    app.Resources.MergedDictionaries.Add((ResourceDictionary)System.Windows.Markup.XamlReader.Parse(
                        $"<ui:{name} xmlns:ui=\"clr-namespace:Wpf.Ui.Markup;assembly=Wpf.Ui\" />"));
                foreach (var file in new[] { "Resources/DialogStyles", "Resources/ControlAnimationStyles", "Controls/FileDataGridTemplate" })
                    app.Resources.MergedDictionaries.Add(new ResourceDictionary {
                        Source = new Uri($"pack://application:,,,/FastExplorer;component/{file}.xaml")
                    });
                var xaml = System.Xml.Linq.XDocument.Load(Path.Combine(AppContext.BaseDirectory, "../../../../../FastExplorer/App.xaml"));
                foreach (var element in xaml.Descendants().Where(e => e.Name.NamespaceName == "clr-namespace:FastExplorer.Helpers.Converter"))
                    app.Resources[(string)element.Attribute("{http://schemas.microsoft.com/winfx/2006/xaml}Key")!] =
                        Activator.CreateInstance(typeof(ExplorerTab).Assembly.GetType("FastExplorer.Helpers.Converter." + element.Name.LocalName)!)!;
                var pageType = typeof(FastExplorer.Views.Pages.ExplorerPage);
                var settings = (WindowSettingsService)Activator.CreateInstance(typeof(WindowSettingsService), Private, null,
                    [Path.Combine(Root, "edit.json"), null], null)!;
                var owner = new ExplorerPageViewModel(new FileSystemService(), windowSettingsService: settings);
                var tab = new ExplorerTab { ViewModel = Model(), IsItemsLoaded = true };
                owner.Tabs.Add(tab); owner.SelectedTab = tab;
                var page = new FastExplorer.Views.Pages.ExplorerPage(owner);
                foreach (var action in new[] { DataGridEditAction.Commit, DataGridEditAction.Cancel })
                {
                    var item = Row(1);
                    tab.ViewModel.Items.Clear();
                    tab.ViewModel.Items.Add(item);
                    var grid = new DataGrid { DataContext = tab, ItemsSource = tab.ViewModel.Items, CanUserAddRows = false };
                    grid.Measure(new Size(640, 320)); grid.Arrange(new Rect(0, 0, 640, 320)); grid.UpdateLayout();
                    var row = (DataGridRow)grid.ItemContainerGenerator.ContainerFromIndex(0);
                    var editor = new TextBox { Text = item.Name };
                    void Set(string name, object value) => pageType.GetField(name, Private)!.SetValue(page, value);
                    Set("_isRenaming", true);
                    Set("_renamingItem", item);
                    Set("_originalItemName", item.Name);
                    Set("_originalFullPath", item.FullPath);
                    Set("_renameTextBox", editor);
                    Set("_renamingTab", tab);
                    Set("_renamingDataGridRow", row);
                    var args = new DataGridCellEditEndingEventArgs(new DataGridTextColumn(), row, editor, action);
                    pageType.GetMethod("DataGrid_CellEditEnding", Private)!.Invoke(page, new object[] { grid, args });
                    Run(app.Dispatcher.InvokeAsync(() => { }, DispatcherPriority.ContextIdle).Task);
                    Assert(!(bool)pageType.GetField("_isRenaming", Private)!.GetValue(page)!, "Finished edit must stop suppressing clicks.");
                    Assert(pageType.GetField("_renameTextBox", Private)!.GetValue(page) == null, "Editor must be released.");
                    Assert(pageType.GetField("_renamingItem", Private)!.GetValue(page) == null, "Rename target must be released.");
                    Assert(!File.Exists(item.FullPath), "Unchanged edit must not require a filesystem operation.");
                }
            });
            Audit("large sort publishes once after input and retains multiple selection", () => {
                var model = Model(); foreach (var row in Enumerable.Range(0, 4000).Select(Row)) model.Items.Add(row);
                var grid = new DataGrid { ItemsSource = model.FilteredItemsView, CanUserAddRows = false, SelectionMode = DataGridSelectionMode.Extended };
                var one = model.Items[10]; var two = model.Items[2000]; grid.SelectedItems.Add(one); grid.SelectedItems.Add(two);
                bool input = false, wasUnchangedAtInput = false, publishedCompleteOrder = false;
                var changes = new List<NotifyCollectionChangedAction>();
                NotifyCollectionChangedEventHandler observe = (_, e) => {
                    changes.Add(e.Action);
                    publishedCompleteOrder = model.Items.Select(item => item.Name)
                        .SequenceEqual(Enumerable.Range(0, 4000).Reverse().Select(i => $"item-{i:00000}.txt"));
                };
                model.Items.CollectionChanged += observe;
                app.Dispatcher.BeginInvoke(DispatcherPriority.Input, new Action(() => {
                    input = true;
                    wasUnchangedAtInput = changes.Count == 0 && model.Items[0].Name == "item-00000.txt";
                }));
                var timer = Stopwatch.StartNew(); model.SortByColumn("Descending"); Run(Pending(model, "PendingSort"));
                model.Items.CollectionChanged -= observe;
                Assert(input && wasUnchangedAtInput, "Input must run while the original order is still displayed.");
                Assert(changes.SequenceEqual([NotifyCollectionChangedAction.Reset]) && publishedCompleteOrder,
                    "The only notification must expose the complete descending order.");
                Assert(grid.SelectedItems.Count == 2 && grid.SelectedItems.Contains(one) && grid.SelectedItems.Contains(two), "Sorting must retain both selected references.");
                Console.WriteLine($"4,000-row descending sort: {timer.ElapsedMilliseconds} ms, one reset after input.");
            });
            Audit("latest sort request wins", () => {
                var model = Model(); foreach (var row in Enumerable.Range(0, 4000).Select(Row)) model.Items.Add(row);
                model.SortByColumn("Descending"); model.SortByColumn("Ascending"); Run(Pending(model, "PendingSort"));
                Assert(model.Items[0].Name == "item-00000.txt" && model.Items[^1].Name == "item-03999.txt", "An old worker must not overwrite the latest direction.");
            });
            Audit("uncached size sorting resolves actual file sizes", () => {
                var model = Model();
                for (int i = 0; i < 24; i++) { string path = Path.Combine(Root, "size-" + i); File.WriteAllBytes(path, new byte[24 - i]); model.Items.Add(new FileSystemItem { Name = "size-" + i, FullPath = path }); }
                model.SortByColumn("Size"); Run(Pending(model, "PendingSort"));
                Assert(model.Items.Select(i => new FileInfo(i.FullPath).Length).SequenceEqual(Enumerable.Range(1, 24).Select(i => (long)i)), "Size sort must use file metadata and not default zero values.");
            });
            Audit("large replacement yields and preserves identities", () => {
                var model = Model(); foreach (var row in Enumerable.Range(0, 4000).Select(Row)) model.Items.Add(row);
                var original = model.Items.ToArray(); bool input = false, movedAfterInput = false;
                model.Items.CollectionChanged += (_, _) => movedAfterInput |= input;
                app.Dispatcher.BeginInvoke(DispatcherPriority.Input, new Action(() => input = true));
                var task = (Task)typeof(ExplorerViewModel).GetMethod("ReplaceItemsInPlaceAsync", Private)!.Invoke(model, [original.Reverse().ToArray(), CancellationToken.None])!;
                Run(task); Assert(movedAfterInput && model.Items.SequenceEqual(original.Reverse()), "Replacement must yield between slices and retain source objects.");
            });
            string target = Path.Combine(Root, "recent-target.txt"); File.WriteAllText(target, "content");
            Audit("startup quick access does not wait for Windows recent files", () => {
                var model = Model();
                typeof(ExplorerViewModel).GetMethod("AddToRecentFolders", Private)!.Invoke(model, [Root]);
                using var release = new ManualResetEventSlim();
                SetWindowsRecentFiles(model, _ => { if (!release.Wait(TimeSpan.FromSeconds(5))) throw new TimeoutException(); return [target]; });
                bool shownBeforeRelease = false; long firstMs = -1;
                var watch = Stopwatch.StartNew();
                model.RecentFoldersList.CollectionChanged += (_, _) => {
                    if (model.RecentFoldersList.Count > 0 && firstMs < 0) { firstMs = watch.ElapsedMilliseconds; shownBeforeRelease = !release.IsSet; }
                };
                var timer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(600) };
                timer.Tick += (_, _) => { release.Set(); timer.Stop(); };
                timer.Start();
                try {
                    model.NavigateToHome(); Run(Pending(model, "PendingHomeWidgets"));
                    Console.WriteLine($"Startup quick access: first={firstMs} ms, all widgets={watch.ElapsedMilliseconds} ms (Windows recent files delayed 600 ms).");
                    Assert(shownBeforeRelease && model.RecentFoldersList.Single().Path == Root, "Ready quick access must be visible before the recent-file provider finishes.");
                    Assert(model.RecentFilesList.Single().FullPath == target, "Delayed recent files must still be published.");
                } finally { release.Set(); timer.Stop(); Run(Pending(model, "PendingHomeWidgets")); }
            });
            Audit("Windows recent files are read on a separate STA", () => {
                var model = Model(); int worker = 0; ApartmentState apartment = ApartmentState.Unknown; bool input = false;
                SetWindowsRecentFiles(model, _ => { worker = Environment.CurrentManagedThreadId; apartment = Thread.CurrentThread.GetApartmentState(); input = InputGate(); return [Root, Path.Combine(Root, "missing.txt"), target, Path.Combine(Root, ".", Path.GetFileName(target))]; });
                model.NavigateToHome(); Run(Pending(model, "PendingHomeWidgets"));
                Assert(worker != Environment.CurrentManagedThreadId && apartment == ApartmentState.STA && input, "Home file checks and Shell enumeration must not occupy UI, and COM must retain STA.");
                Assert(model.RecentFilesList.Single().FullPath == target, "A new Home tab must show Windows recent files while excluding directories, missing files, and duplicates.");
            });
            Audit("late home result cannot restore a disabled widget", () => {
                var model = Model(); SetWindowsRecentFiles(model, _ => { InputGate(() => model.SetRecentFilesWidgetEnabled(false)); return [target]; });
                model.NavigateToHome(); var old = Pending(model, "PendingHomeWidgets"); Run(old); Run(Pending(model, "PendingHomeWidgets"));
                Assert(model.RecentFilesList.Count == 0, "A cancelled home read must not repopulate a disabled widget.");
            });
            Audit("history execution allows input on STA and rejects overlap", () => {
                var service = new UndoRedoService(); var op = new ProbeOperation(); service.AddOperation(op);
                bool overlapRejected = false, completionPending = false; op.OnInput = () => {
                    overlapRejected = !service.UndoAsync().GetAwaiter().GetResult(); completionPending = !service.CurrentOperation.IsCompleted;
                };
                var undo = service.UndoAsync(); Run(undo);
                Assert(undo.Result && op.InputReceived && op.Worker != Environment.CurrentManagedThreadId && op.Apartment == ApartmentState.STA, "History work must leave input free while preserving shell apartment requirements.");
                Assert(overlapRejected && service.CanRedo && !service.IsExecuting, "One operation must be reserved once, and become available for redo after completion.");
                Assert(completionPending && service.CurrentOperation.IsCompleted, "Window shutdown must have a completion task that remains pending until native history work ends.");
                op.OnInput = null; var redo = service.RedoAsync(); Run(redo); Assert(redo.Result && service.CanUndo, "Asynchronous redo must complete and preserve its history.");
            });
            Audit("history additions retain their order while busy", () => {
                var service = new UndoRedoService(); var older = new ProbeOperation(); var newer = new ProbeOperation(); service.AddOperation(older);
                older.OnInput = () => service.AddOperation(newer); Run(service.UndoAsync());
                Assert(service.CanUndo && !service.CanRedo, "Adding a new branch must invalidate the older redo.");
                Run(service.UndoAsync()); Assert(newer.UndoCalls == 1 && older.UndoCalls == 1, "The newly added operation must remain the latest undo entry.");
            });
            Audit("clearing busy history does not resurrect old entries", () => {
                var service = new UndoRedoService(); var op = new ProbeOperation { OnInput = service.Clear }; service.AddOperation(op); Run(service.UndoAsync());
                Assert(!service.CanUndo && !service.CanRedo && !service.IsExecuting, "Late completion must respect a history clear.");
            });
            Audit("real copy undo and redo keep filesystem safety", () => {
                string source = Path.Combine(Root, "copy-source"), destination = Path.Combine(Root, "copy-target"); File.WriteAllText(source, "safe copy"); File.Copy(source, destination);
                var service = new UndoRedoService(); service.AddOperation(new CopyOperation(source, destination, false));
                var undo = service.UndoAsync(); Run(undo); Assert(undo.Result && File.Exists(source) && !File.Exists(destination), "Asynchronous copy undo must remove only the recorded copy.");
                var redo = service.RedoAsync(); Run(redo); Assert(redo.Result && File.ReadAllText(destination) == "safe copy", "Asynchronous copy redo must restore the expected contents.");
            });
            Console.WriteLine($"{audits - failures}/{audits} audits passed; {checks} assertions; {failures} failures."); return failures == 0 ? 0 : 1;
        } finally {
            foreach (var model in Models) typeof(ExplorerViewModel).GetMethod("CleanupTabResources", Private)!.Invoke(model, null);
            if (Path.GetDirectoryName(Root) != Path.TrimEndingDirectorySeparator(Path.GetTempPath())) throw new InvalidOperationException("Unexpected test root.");
            Directory.Delete(Root, true); app.Shutdown();
        }
    }
    private sealed class ProbeOperation : IUndoableOperation
    {
        public string Description => "Background history probe";
        public int Worker, UndoCalls; public ApartmentState Apartment; public bool InputReceived; public Action? OnInput;
        private bool Work() { Worker = Environment.CurrentManagedThreadId; Apartment = Thread.CurrentThread.GetApartmentState(); InputReceived = InputGate(OnInput); return true; }
        public bool Undo() { UndoCalls++; return Work(); }
        public bool Redo() => Work();
    }
}

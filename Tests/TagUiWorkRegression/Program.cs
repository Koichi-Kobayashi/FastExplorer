using System.Collections.ObjectModel;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Markup;
using System.Windows.Media;
using System.Windows.Threading;
using System.Xml.Linq;
using FastExplorer.Data;
using FastExplorer.Services;
using FastExplorer.ViewModels.Windows;
using Microsoft.Data.Sqlite;
using SettingsModel = FastExplorer.ViewModels.Pages.TagsSettingsViewModel;
using TagRow = FastExplorer.ViewModels.Windows.TagItemViewModel;

internal static class Program
{
    private const BindingFlags Private = BindingFlags.Instance | BindingFlags.NonPublic;
    private static readonly string Root = Path.Combine(Path.GetTempPath(), "FastExplorer-tag-ui-" + Guid.NewGuid());
    private static readonly string Db = Path.Combine(Root, "tags;fixture.db");
    private static int checks;
    private static void Assert(bool value, string message) { checks++; if (!value) throw new InvalidOperationException(message); }
    private static void Run(Task task)
    {
        var timer = Stopwatch.StartNew();
        while (!task.IsCompleted) {
            if (timer.Elapsed > TimeSpan.FromSeconds(30)) throw new TimeoutException("Tag work timed out.");
            var frame = new DispatcherFrame();
            Dispatcher.CurrentDispatcher.BeginInvoke(DispatcherPriority.Background, new Action(() => frame.Continue = false));
            Dispatcher.PushFrame(frame); Thread.Sleep(1);
        }
        task.GetAwaiter().GetResult();
    }
    private static SqliteConnection Connect()
    {
        var conn = new SqliteConnection(new SqliteConnectionStringBuilder { DataSource = Db, Pooling = false, DefaultTimeout = 2 }.ToString());
        conn.Open(); return conn;
    }
    private static void Sql(SqliteConnection conn, string sql) { using var cmd = conn.CreateCommand(); cmd.CommandText = sql; cmd.ExecuteNonQuery(); }
    private static TagDatabaseService Database(string? path = null) => (TagDatabaseService)Activator.CreateInstance(typeof(TagDatabaseService), Private, null, [path ?? Db, 2], null)!;
    private static bool InputGate()
    {
        using var gate = new ManualResetEventSlim();
        var input = Application.Current.Dispatcher.InvokeAsync(gate.Set, DispatcherPriority.Input);
        bool replied = gate.Wait(TimeSpan.FromSeconds(2)); if (!replied) input.Abort(); return replied;
    }
    private static void Locked(Func<Task> operation, Action? whileLocked = null)
    {
        using var conn = Connect(); Sql(conn, "BEGIN EXCLUSIVE;"); bool committed = false, input = false;
        var release = Task.Run(async () => {
            await Task.Delay(150);
            await Application.Current.Dispatcher.InvokeAsync(() => {
                input = true; whileLocked?.Invoke(); Sql(conn, "COMMIT;"); committed = true;
            }, DispatcherPriority.Input);
        });
        try {
            var timer = Stopwatch.StartNew(); var work = operation();
            Assert(timer.ElapsedMilliseconds < 500, "A locked SQLite operation must return promptly to UI.");
            Run(work); Run(release);
            Assert(input && committed, "UI must be able to release the exclusive lock while the database operation is pending.");
        } finally {
            if (!committed) Sql(conn, "ROLLBACK;");
            Run(release);
        }
    }
    private static T? Visual<T>(DependencyObject item) where T : DependencyObject
    {
        if (item is T result) return result;
        for (int i = 0; i < VisualTreeHelper.GetChildrenCount(item); i++) {
            var found = Visual<T>(VisualTreeHelper.GetChild(item, i)); if (found != null) return found;
        }
        return null;
    }
    [STAThread]
    private static int Main()
    {
        Directory.CreateDirectory(Root);
        var app = new Application { ShutdownMode = ShutdownMode.OnExplicitShutdown };
        SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
        int ui = Environment.CurrentManagedThreadId, audits = 0, failures = 0;
        using (var conn = Connect()) {
            var bootstrap = typeof(DbInitializer).Assembly.GetType("FastExplorer.Data.DbBootstrapper")!;
            Run((Task)bootstrap.GetMethod("EnsureDatabaseAsync")!.Invoke(null, [conn, "TagUiTest", "1", CancellationToken.None])!);
            Run(TagKeysRepository.CreateTagKeyAsync(conn, "first", "#112233", 10));
            Run(TagKeysRepository.CreateTagKeyAsync(conn, "second", "#334455", 20));
            Run(TagAssignmentsRepository.SetTagsAsync(conn, Path.Combine(Root, "selected.txt"), ["first"]));
            using (var tx = conn.BeginTransaction()) {
                for (int i = 0; i < 600; i++) {
                    using var cmd = conn.CreateCommand(); cmd.Transaction = tx;
                    cmd.CommandText = "INSERT INTO tag_keys(key,display_name,color,sort_order,is_system,created_utc) VALUES($key,$name,'#123456',100,0,CURRENT_TIMESTAMP);";
                    cmd.Parameters.AddWithValue("$key", "bulk_" + i); cmd.Parameters.AddWithValue("$name", "Bulk " + i); cmd.ExecuteNonQuery();
                }
                tx.Commit();
            }
            Sql(conn, "PRAGMA journal_mode=DELETE;");
        }
        var database = Database();
        void Audit(string name, Action action) {
            audits++; try { action(); Console.WriteLine("PASS " + name); }
            catch (Exception ex) { failures++; Console.WriteLine("FAIL " + name + ": " + (ex.InnerException ?? ex).Message); }
        }
        try {
            Audit("SQLite callbacks run outside UI", () => {
                int callbackThread = ui; bool input = false;
                var task = database.ReadAsync(async (conn, ct) => {
                    conn.CreateFunction("ui_probe", () => { callbackThread = Environment.CurrentManagedThreadId; input = InputGate(); return 7; });
                    using var cmd = conn.CreateCommand(); cmd.CommandText = "SELECT ui_probe();";
                    return (long)(await cmd.ExecuteScalarAsync(ct))!;
                }, 0L);
                Run(task); Assert(task.Result == 7 && callbackThread != ui && input, "Actual SQLite execution must leave UI input free.");
            });
            Audit("settings load releases locked database and publishes on UI", () => {
                var model = new SettingsModel(database); int thread = 0, publishes = 0;
                model.PropertyChanged += (_, e) => { if (e.PropertyName == nameof(model.Tags)) { thread = Environment.CurrentManagedThreadId; publishes++; } };
                Locked(() => model.LoadTagsAsync());
                Assert(model.Tags.Count >= 602 && model.Tags.Any(t => t.IsSystem) && model.Tags.Any(t => t.Key == "first"), "System and user tags must retain metadata.");
                Assert(thread == ui && publishes == 1, "Publish the completed collection once, on UI.");
            });
            var editor = new TagEditDialogViewModel(Path.Combine(Root, "selected.txt"), database);
            Audit("tag editor blocks save until loading is complete", () => {
                Assert(!editor.CanSave, "An unloaded editor must not clear existing assignments.");
                Locked(() => editor.LoadTagsAsync(), () => Assert(editor.IsLoading && !editor.CanSave, "Save must remain disabled while SQLite is blocked."));
                Assert(editor.CanSave && editor.Tags.Single(t => t.Key == "first").IsChecked, "Existing selected tags must be loaded before enabling save.");
            });
            Audit("tagged path filtering stays responsive", () => {
                var all = new TaggedFilesListDialogViewModel(database: database); var filter = new TaggedFilesListDialogViewModel("first", database);
                Locked(() => all.LoadTaggedPathsAsync()); Locked(() => filter.LoadTaggedPathsAsync());
                Assert(all.TaggedPaths.Count == 1 && filter.TaggedPaths.Count == 1 && filter.TaggedPaths[0].Tags.Any(t => t.key == "first"), "All paths and filtered paths must preserve assignments.");
            });
            Audit("tag assignment save captures checkbox state before waiting", () => {
                Task<bool>? save = null;
                Locked(() => save = editor.SaveTagsAsync(), () => {
                    editor.Tags.Single(t => t.Key == "first").IsChecked = false;
                    editor.Tags.Single(t => t.Key == "second").IsChecked = true;
                    Assert(editor.IsSaving && !editor.CanSave, "Prevent duplicate saves while waiting.");
                });
                using var conn = Connect(); var tags = TagAssignmentsRepository.GetTagsForPathAsync(conn, Path.Combine(Root, "selected.txt")).GetAwaiter().GetResult();
                Assert(save!.Result && tags.Count == 1 && tags[0].key == "first", "Save must use the checkbox snapshot captured at invocation.");
            });
            Audit("tag creation captures edits and rejects double submission", () => {
                var model = new TagCreateDialogViewModel(database) { DisplayName = "created_snapshot", Color = "#123456", SortOrder = 12 };
                Task<bool>? save = null; int notifiedOn = 0;
                EventHandler handler = (_, _) => notifiedOn = Environment.CurrentManagedThreadId;
                TagChangeNotifier.TagsChanged += handler;
                try {
                    Locked(() => save = model.SaveAsync(), () => {
                        model.DisplayName = "late_edit"; model.Color = "#FFFFFF"; model.SortOrder = 999;
                        Assert(!model.CanSubmit && !model.SaveAsync().GetAwaiter().GetResult(), "Do not submit a second create while saving.");
                        var tracker = typeof(FileSystemService).Assembly.GetType("FastExplorer.Services.BackgroundFileWork")!;
                        Assert((bool)tracker.GetProperty("IsRunning", BindingFlags.Static | BindingFlags.NonPublic)!.GetValue(null)!, "Pending DB writes must participate in application shutdown waiting.");
                    });
                    using var conn = Connect(); var tags = TagKeysRepository.GetAllTagKeysAsync(conn).GetAwaiter().GetResult(); var row = tags.Single(t => t.key == "created_snapshot");
                    Assert(save!.Result && row.color == "#123456" && row.sortOrder == 12 && !tags.Any(t => t.key == "late_edit"), "Persist the initial snapshot only.");
                    Assert(notifiedOn == ui && model.CanSubmit, "Publish tag changes on UI and release the save guard.");
                } finally { TagChangeNotifier.TagsChanged -= handler; }
            });
            Audit("tag key updates and deletion release SQLite lock", () => {
                var created = new TagCreateDialogViewModel(database) { DisplayName = "assign_created", Color = "#123456" };
                var saved = created.SaveAsync(); Run(saved);
                Assert(saved.Result && created.CreatedTagKey != null, "Successful creation returns the exact saved tag key");
                var targets = new List<string> { Path.Combine(Root, "file.txt"), Path.Combine(Root, "folder") };
                var assigned = database.AssignCreatedTagAsync(created.CreatedTagKey!, targets);
                targets.Clear(); targets.Add(Path.Combine(Root, "wrong-target")); Run(assigned);
                using (var connection = Connect())
                {
                    foreach (var target in new[] { Path.Combine(Root, "file.txt"), Path.Combine(Root, "folder") })
                        Assert(assigned.Result && TagAssignmentsRepository.GetTagsForPathAsync(connection, target).GetAwaiter().GetResult().Any(t => t.key == created.CreatedTagKey),
                            "File/folder multiple assignment uses the original target snapshot");
                    Assert(TagAssignmentsRepository.GetTagsForPathAsync(connection, targets[0]).GetAwaiter().GetResult().Count == 0, "Changing selection cannot replace saved targets");
                }
                var failed = Database(Path.Combine(Root, "missing.db")).AssignCreatedTagAsync(created.CreatedTagKey!, targets); Run(failed);
                Assert(!failed.Result, "Assignment failure is returned to the UI");
                var model = new TagKeyEditDialogViewModel("created_snapshot", "updated_snapshot", "#445566", 7, database);
                Task<bool>? save = null;
                Locked(() => save = model.SaveAsync(), () => model.DisplayName = "late_update");
                using (var conn = Connect()) Assert(save!.Result && TagKeysRepository.GetAllTagKeysAsync(conn).GetAwaiter().GetResult().Single(t => t.key == "created_snapshot").displayName == "updated_snapshot", "Updates must capture initial metadata.");
                Task<bool>? deleted = null; Locked(() => deleted = model.DeleteAsync());
                using (var conn = Connect()) Assert(deleted!.Result && !TagKeysRepository.GetAllTagKeysAsync(conn).GetAwaiter().GetResult().Any(t => t.key == "created_snapshot"), "Delete must finish safely in the worker.");
            });
            Audit("canceling a pending save leaves no partial tag", () => {
                var model = new TagCreateDialogViewModel(database) { DisplayName = "canceled_create", Color = "#123456" };
                using var ct = new CancellationTokenSource(); Task<bool>? saved = null;
                Locked(() => saved = model.SaveAsync(ct.Token), ct.Cancel);
                using var conn = Connect();
                Assert(!saved!.Result && model.CanSubmit && !TagKeysRepository.GetAllTagKeysAsync(conn).GetAwaiter().GetResult().Any(t => t.key == "canceled_create"), "Cancellation must roll back and release the submission guard.");
            });
            Audit("canceled loads preserve the displayed collection", () => {
                var model = new SettingsModel(database); Run(model.LoadTagsAsync()); var before = model.Tags;
                using var ct = new CancellationTokenSource();
                Locked(() => model.LoadTagsAsync(ct.Token), ct.Cancel);
                Assert(ReferenceEquals(before, model.Tags), "A canceled load must not replace or clear current rows.");
            });
            Audit("latest collection load wins", () => {
                // Delay the first read until a newer collection has been published.
                var type = typeof(TagDatabaseService).Assembly.GetType("FastExplorer.Services.TagCollectionLoader`1")!.MakeGenericType(typeof(TagRow));
                var loader = Activator.CreateInstance(type, true)!; var method = type.GetMethod("LoadAsync", Private)!;
                var slow = new TaskCompletionSource<ObservableCollection<TagRow>?>(TaskCreationOptions.RunContinuationsAsynchronously);
                ObservableCollection<TagRow>? displayed = null;
                Task Load(Func<CancellationToken, Task<ObservableCollection<TagRow>?>> read) => (Task)method.Invoke(loader, [read, new Action<ObservableCollection<TagRow>>(v => displayed = v), CancellationToken.None])!;
                var old = Load(_ => slow.Task); var latest = new ObservableCollection<TagRow> { new() { Key = "latest" } };
                Run(Load(_ => Task.FromResult<ObservableCollection<TagRow>?>(latest))); slow.SetResult(new() { new() { Key = "old" } }); Run(old);
                Assert(ReferenceEquals(displayed, latest), "An old read cannot overwrite newer rows.");
            });
            Audit("missing database cannot enable a destructive empty save", () => {
                var absent = Path.Combine(Root, "absent.db"); var model = new TagEditDialogViewModel(Path.Combine(Root, "selected.txt"), Database(absent));
                Run(model.LoadTagsAsync()); var saved = model.SaveTagsAsync(); Run(saved);
                Assert(!model.CanSave && !saved.Result && !File.Exists(absent), "Missing DB must not be created or clear assignments through an empty save.");
            });
            Audit("sidebar tag insertion yields between batches", () => {
                var model = (MainWindowViewModel)RuntimeHelpers.GetUninitializedObject(typeof(MainWindowViewModel));
                var groupField = typeof(MainWindowViewModel).GetField("_tagsGroup", Private)!;
                var group = Activator.CreateInstance(groupField.FieldType)!;
                var menu = (System.Collections.IList)group.GetType().GetProperty("MenuItems")!.GetValue(group)!;
                groupField.SetValue(model, group);
                typeof(MainWindowViewModel).GetField("_tagDatabase", Private)!.SetValue(model, database);
                bool input = false, laterRows = false;
                ((System.Collections.Specialized.INotifyCollectionChanged)menu).CollectionChanged += (_, e) => {
                    if (e.NewItems?.Count > 0 && !input) app.Dispatcher.BeginInvoke(DispatcherPriority.Input, new Action(() => input = true));
                    laterRows |= input && e.NewItems?.Count > 0;
                };
                var task = (Task)typeof(MainWindowViewModel).GetMethod("LoadTagsAsync", Private)!.Invoke(model, [CancellationToken.None])!; Run(task);
                Assert(menu.Count >= 602 && laterRows, "Hundreds of sidebar items must yield to queued input before the final batch.");
            });
            Audit("tag editor virtualizes rows and retains recycled checkboxes", () => {
                var doc = XDocument.Load(Path.Combine(AppContext.BaseDirectory, "TagEdit.source.xaml")); XNamespace wpf = "http://schemas.microsoft.com/winfx/2006/xaml/presentation";
                var element = doc.Descendants(wpf + "ListBox").Single();
                Assert(!element.Ancestors(wpf + "ScrollViewer").Any() && (string?)element.Attribute("VirtualizingPanel.IsVirtualizing") == "True", "The virtual list must have a finite viewport outside an outer scrolling container.");
                var clone = new XElement(element); clone.SetAttributeValue(XNamespace.Xmlns + "ic", "clr-namespace:FluentIcons.Wpf;assembly=FluentIcons.Wpf");
                clone.SetAttributeValue(XNamespace.Xmlns + "x", "http://schemas.microsoft.com/winfx/2006/xaml");
                var list = (ListBox)XamlReader.Parse(clone.ToString());
                var model = new TagEditDialogViewModel("fixture", database) { Tags = new(Enumerable.Range(0, 5000).Select(i => new TagRow { Key = "v" + i, DisplayName = "Virtual " + i, Color = "#123456" })) };
                list.DataContext = new { ViewModel = model }; var window = new Window { Width = 420, Height = 300, Content = list };
                try {
                    window.Show(); window.UpdateLayout();
                    int realized = Enumerable.Range(0, list.Items.Count).Count(i => list.ItemContainerGenerator.ContainerFromIndex(i) != null);
                    Assert(realized is > 0 and < 100, "5,000 tags must not create 5,000 UI containers.");
                    var last = model.Tags[^1]; list.ScrollIntoView(last); window.UpdateLayout();
                    var check = Visual<CheckBox>((DependencyObject)list.ItemContainerGenerator.ContainerFromIndex(4999)!);
                    check!.SetCurrentValue(System.Windows.Controls.Primitives.ToggleButton.IsCheckedProperty, true);
                    Assert(last.IsChecked, "Checkbox changes must update the actual row.");
                    list.ScrollIntoView(model.Tags[0]); window.UpdateLayout(); list.ScrollIntoView(last); window.UpdateLayout();
                    Assert(Visual<CheckBox>((DependencyObject)list.ItemContainerGenerator.ContainerFromIndex(4999)!)!.IsChecked == true, "Recycled checkboxes must retain their row's state.");
                } finally { window.Close(); }
            });
            Audit("sidebar initializes an existing empty database", () => {
                string path = Path.Combine(Root, "empty.db"); File.WriteAllBytes(path, []);
                var model = (MainWindowViewModel)RuntimeHelpers.GetUninitializedObject(typeof(MainWindowViewModel));
                var groupField = typeof(MainWindowViewModel).GetField("_tagsGroup", Private)!;
                var group = Activator.CreateInstance(groupField.FieldType)!;
                var menu = (System.Collections.IList)group.GetType().GetProperty("MenuItems")!.GetValue(group)!;
                groupField.SetValue(model, group);
                typeof(MainWindowViewModel).GetField("_tagDatabase", Private)!.SetValue(model, Database(path));
                Run((Task)typeof(MainWindowViewModel).GetMethod("LoadTagsAsync", Private)!.Invoke(model, [CancellationToken.None])!);
                Assert(menu.Cast<FrameworkElement>().Any(i => i.Tag is string tag && tag.StartsWith("tag:")), "An existing file without a schema must initialize before querying, rather than publishing an empty fallback.");
            });
        } finally {
            app.Shutdown(); SqliteConnection.ClearAllPools();
            var resolved = Path.GetFullPath(Root);
            if (Path.GetDirectoryName(resolved) == Path.TrimEndingDirectorySeparator(Path.GetFullPath(Path.GetTempPath())) && Path.GetFileName(resolved).StartsWith("FastExplorer-tag-ui-")) Directory.Delete(resolved, true);
        }
        Console.WriteLine($"{audits} audits, {checks} assertions, {failures} failures."); return failures == 0 ? 0 : 1;
    }
}

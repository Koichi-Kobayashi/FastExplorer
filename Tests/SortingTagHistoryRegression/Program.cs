using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Text.Json;
using System.Windows;
using System.Windows.Threading;
using FastExplorer.Data;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.Views.Pages;

internal static class Program
{
    private const BindingFlags Private = BindingFlags.NonPublic | BindingFlags.Instance;
    private static readonly string Root = Path.Combine(AppContext.BaseDirectory, "fixtures", Guid.NewGuid().ToString("N"));
    private static readonly List<ExplorerViewModel> Models = [];
    private static int checks;
    private static void Assert(bool condition, string message) { checks++; if (!condition) throw new InvalidOperationException(message); }
    private static T Run<T>(Task<T> task) { Run((Task)task); return task.GetAwaiter().GetResult(); }
    private static void Run(Task task)
    {
        var watch = Stopwatch.StartNew();
        while (!task.IsCompleted) {
            if (watch.Elapsed > TimeSpan.FromSeconds(30)) throw new TimeoutException("Regression timed out.");
            var frame = new DispatcherFrame();
            Dispatcher.CurrentDispatcher.BeginInvoke(DispatcherPriority.ContextIdle, new Action(() => frame.Continue = false));
            Dispatcher.PushFrame(frame); Thread.Sleep(1);
        }
        task.GetAwaiter().GetResult();
    }
    private static WindowSettingsService Settings(WindowSettings? value = null) => new(Path.Combine(Root, Guid.NewGuid() + ".json"), value ?? new WindowSettings {
        IsNetworkPlacesWidgetEnabled = false, IsQuickAccessWidgetEnabled = false, IsRecentFilesWidgetEnabled = false
    });
    private static ExplorerViewModel Model()
    {
        var model = new ExplorerViewModel(new FileSystemService((_, _) => { }), windowSettingsService: Settings());
        model.TagDatabase = new TagDatabaseService(Path.Combine(Root, Guid.NewGuid() + ".db"));
        Models.Add(model); return model;
    }
    private static void CheckColumn(string column)
    {
        var map = typeof(ExplorerPage).GetMethod("GetColumnNameFromSortMemberPath", BindingFlags.NonPublic | BindingFlags.Static)!;
        Assert((string)map.Invoke(null, [column])! == column, "The real grid header must dispatch " + column + " sorting.");
        foreach (int count in new[] { 12, 160 }) {
            var model = Model();
            var items = Enumerable.Range(0, count).Select(i => new FileSystemItem {
                Name = $"name-{count - i:D3}", FullPath = $@"C:\fixture\{i:D3}\item", OriginalPath = $@"C:\original\{i:D3}",
                TagsText = $"tag-{i:D3}", Size = 1, IsDirectory = i < 2
            }).ToArray();
            foreach (var item in items.Reverse()) model.Items.Add(item);
            string Key(FileSystemItem item) => column == "FullPath" ? item.FullPath : column == "OriginalPath" ? item.OriginalPath : item.TagsText;
            foreach (bool ascending in new[] { true, false }) {
                model.SortByColumn(column); Run(model.PendingSort);
                var expected = items.OrderByDescending(item => item.IsDirectory).ThenBy(item => Key(item),
                    ascending ? StringComparer.OrdinalIgnoreCase : Comparer<string>.Create((a, b) => StringComparer.OrdinalIgnoreCase.Compare(b, a))).ToArray();
                Assert(model.Items.SequenceEqual(expected), $"{column} must sort real metadata in both directions for {count} rows, keeping folders first.");
            }
        }
    }
    private static void Assign(ExplorerViewModel model, string file, string key = "home")
    {
        Run(model.TagDatabase.EnsureAsync());
        Assert(Run(model.TagDatabase.WriteAsync((db, ct) => TagAssignmentsRepository.AssignTagAsync(db, file, key, null, ct))), "Fixture assignment must succeed.");
    }
    [STAThread]
    private static int Main()
    {
        Directory.CreateDirectory(Root);
        var app = new Application { ShutdownMode = ShutdownMode.OnExplicitShutdown };
        SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
        var audits = new (string Name, Action Check)[] {
            ("サイズ列は表示が同じでもバイト数で並べ替える", () => {
                var model = Model();
                var items = new[] {
                    new FileSystemItem { Name = "z.bin", Size = 1 },
                    new FileSystemItem { Name = "y.bin", Size = 1023 },
                    new FileSystemItem { Name = "x.bin", Size = 1024 },
                    new FileSystemItem { Name = "a.bin", Size = 1025 },
                    new FileSystemItem { Name = "b.bin", Size = 10000 }
                };
                foreach (var item in items.Reverse()) model.Items.Add(item);
                model.SortByColumn("Size"); Run(model.PendingSort);
                Assert(model.Items.SequenceEqual(items), "Size ascending must use byte counts, including equal display strings.");
                model.SortByColumn("Size"); Run(model.PendingSort);
                Assert(model.Items.SequenceEqual(items.Reverse()), "Size descending must use byte counts, including equal display strings.");
            }),
            ("01 フルパス列の見出しで並べ替える", () => CheckColumn("FullPath")),
            ("02 元の場所列の見出しで並べ替える", () => CheckColumn("OriginalPath")),
            ("03 タグ列の見出しで並べ替える", () => CheckColumn("TagsText")),
            ("04 タグ付きUnicodeファイル名を正確に保持する", () => {
                var model = Model(); var file = Path.Combine(Root, "👩‍💻-\u200Ereport.txt"); File.WriteAllText(file, "original");
                File.WriteAllText(Path.Combine(Root, "👩💻-report.txt"), "different file"); Assign(model, file);
                var method = typeof(ExplorerViewModel).GetMethod("GetTaggedItemsAsync", Private)!;
                var result = Run((Task<IReadOnlyList<FileSystemItem>>)method.Invoke(model, ["tag:home", CancellationToken.None])!);
                Assert(result.Count == 1 && result[0].FullPath == file && result[0].Size == 8,
                    "Format characters inside legal filenames must not resolve a different file.");
            }),
            ("05 環境変数形式の文字列を含むタグキーを保持する", () => {
                const string variable = "FASTEXPLORER_FOURTH_TAG"; var previous = Environment.GetEnvironmentVariable(variable);
                try {
                    Environment.SetEnvironmentVariable(variable, "wrong-tag"); var model = Model(); Run(model.TagDatabase.EnsureAsync());
                    string key = Run(model.TagDatabase.WriteAsync(async (db, ct) => {
                        await TagKeysRepository.CreateTagKeyAsync(db, "%" + variable + "%", "#123456", 1, null, ct);
                    })) ? "%" + variable.ToLowerInvariant() + "%" : throw new Exception("Fixture creation failed.");
                    var file = Path.Combine(Root, "literal-tag.txt"); File.WriteAllText(file, "tagged"); Assign(model, file, key);
                    Assert(NavigationPathIdentity.Normalize("tag:" + key) == "tag:" + key, "Tag identifiers must not expand environment variables.");
                    Assert(Run(model.TryNavigateToPathAsync("tag:" + key)) && model.CurrentPath == "tag:" + key && model.Items.Single().FullPath == file,
                        "Tag navigation must query the literal key.");
                    var commandBar = new CommandBarService(new FileSystemService((_, _) => { })); string? navigated = null, opened = null;
                    commandBar.NavigationRequested += (path, _) => { navigated = path; return Task.CompletedTask; };
                    commandBar.NewTabRequested += (path, _) => opened = path;
                    foreach (var input in new[] { "tag:" + key, "cd tag:" + key })
                        Assert(Run(commandBar.ExecuteCommandAsync(commandBar.ParseInput(input, 0, Root, true))).Success && navigated == "tag:" + key,
                            "Command navigation must preserve literal tag identifiers too.");
                    Assert(Run(commandBar.ExecuteCommandAsync(commandBar.ParseInput("newtab tag:" + key, 0, Root, true))).Success && opened == "tag:" + key,
                        "New-tab commands must preserve literal tag identifiers.");
                } finally { Environment.SetEnvironmentVariable(variable, previous); }
            }),
            ("06 戻る・進むの失敗時に移動履歴を保持する", () => {
                var model = Model(); var first = Path.Combine(Root, "history-a"); var second = Path.Combine(Root, "history-b");
                Directory.CreateDirectory(first); Directory.CreateDirectory(second);
                Assert(Run(model.TryNavigateToPathAsync(first)) && Run(model.TryNavigateToPathAsync(second)), "Fixture folders must open.");
                var back = (Stack<string>)typeof(ExplorerViewModel).GetField("_backHistory", Private)!.GetValue(model)!;
                var forward = (Stack<string>)typeof(ExplorerViewModel).GetField("_forwardHistory", Private)!.GetValue(model)!;
                var before = back.ToArray(); Directory.Delete(first);
                var command = model.NavigateToParentCommand; command.Execute(null);
                Run(command is CommunityToolkit.Mvvm.Input.IAsyncRelayCommand asyncCommand ? asyncCommand.ExecutionTask! :
                    (Task)typeof(ExplorerViewModel).GetField("_activeNavigationTask", Private)!.GetValue(model)!);
                Assert(model.CurrentPath == second && back.SequenceEqual(before) && forward.Count == 0,
                    "An unavailable history target must not consume Back or add a spurious Forward entry.");
                Directory.CreateDirectory(first);
                Run(((CommunityToolkit.Mvvm.Input.IAsyncRelayCommand)model.NavigateToParentCommand).ExecuteAsync(null));
                Assert(model.CurrentPath == first && forward.Peek() == second, "Retrying Back must retain its original destination and add Forward on success.");
                Directory.Delete(second); var backAfter = back.ToArray(); var forwardAfter = forward.ToArray();
                Run(((CommunityToolkit.Mvvm.Input.IAsyncRelayCommand)model.NavigateForwardCommand).ExecuteAsync(null));
                Assert(model.CurrentPath == first && back.SequenceEqual(backAfter) && forward.SequenceEqual(forwardAfter), "Failed Forward must also preserve both history stacks.");
                Directory.CreateDirectory(second);
                Run(((CommunityToolkit.Mvvm.Input.IAsyncRelayCommand)model.NavigateForwardCommand).ExecuteAsync(null));
                Assert(model.CurrentPath == second && back.Peek() == first && forward.Count == 0, "Forward retry must commit only after successful navigation.");
            }),
            ("07 Shiftドロップで別ドライブへの移動を指定する", () => {
                var both = DragDropEffects.Copy | DragDropEffects.Move;
                Assert(FileDropInput.GetEffect(@"C:\source.txt", @"D:\target", DragDropKeyStates.ShiftKey, both) == DragDropEffects.Move,
                    "Shift must override the cross-volume copy default.");
                Assert(FileDropInput.GetEffect(@"C:\source.txt", @"D:\target", 0, both) == DragDropEffects.Copy, "The default remains copy across volumes.");
                Assert(FileDropInput.GetEffect(@"C:\source.txt", @"C:\target", DragDropKeyStates.ControlKey, both) == DragDropEffects.Copy, "Ctrl requests copy on the same volume.");
                Assert(FileDropInput.GetEffect(@"C:\source.txt", @"D:\target", DragDropKeyStates.ShiftKey, DragDropEffects.Copy) == DragDropEffects.None,
                    "An explicitly requested unsupported move must be rejected.");
                Assert(!ExplorerPageViewModel.ShouldCopyDropWithIntent(@"C:\source.txt", @"D:\target", false, true), "The execution route must honor explicit move intent too.");
            }),
            ("08 不正な保存済みタブ表示から復旧する", () => {
                var raw = JsonSerializer.Deserialize<WindowSettings>("{\"TabDisplayMode\":999}")!;
                var service = Settings(raw); var page = new ExplorerPageViewModel(new FileSystemService((_, _) => { }), windowSettingsService: service);
                Assert(page.IsTopTabDisplayMode && !page.IsSideTabDisplayMode, "Invalid persisted mode must fall back to visible top tabs.");
                service.SetTabDisplayMode(TabDisplayMode.Side);
                Assert(page.IsSideTabDisplayMode, "A valid mode change must still work.");
            }),
            ("09 新規作成で末尾文字が失われる名前を拒否する", () => {
                var directory = Path.Combine(Root, "names"); Directory.CreateDirectory(directory);
                var service = new FileSystemService((_, _) => { });
                foreach (var name in new[] { "trailing. ", "trailing.", ".", "..", "CON", "LPT1.txt" }) {
                    Assert(service.CreateFolder(directory, name) == null, "Invalid folder name must be rejected: " + name);
                    Assert(service.CreateFile(directory, name) == null, "Invalid file name must be rejected: " + name);
                }
                Assert(!Directory.EnumerateFileSystemEntries(directory).Any(), "Rejected names must not leave differently named items.");
                Assert(service.CreateFolder(directory, "valid.folder") != null && service.CreateFile(directory, "valid file.txt") != null, "Valid names remain supported.");
            }),
            ("10 最近使ったショートカットの環境変数を展開する", () => {
                const string variable = "FASTEXPLORER_FOURTH_RECENT"; var previous = Environment.GetEnvironmentVariable(variable);
                try {
                    Environment.SetEnvironmentVariable(variable, Root); var target = Path.Combine(Root, "recent-target.txt"); File.WriteAllText(target, "data");
                    var recent = Path.Combine(Root, "recent"); Directory.CreateDirectory(recent); File.WriteAllText(Path.Combine(recent, "entry.lnk"), "mock shortcut");
                    var method = typeof(ExplorerViewModel).GetMethod("ReadRecentFiles", BindingFlags.NonPublic | BindingFlags.Static)!;
                    Func<string, string?> resolver = _ => "%" + variable + "%\\recent-target.txt";
                    var result = (List<FileSystemItem>)method.Invoke(null, [Array.Empty<FileSystemItem>(), recent, resolver, CancellationToken.None])!;
                    Assert(result.Count == 1 && result[0].FullPath == target, "Raw Shell-link environment targets must appear in Recent files.");
                } finally { Environment.SetEnvironmentVariable(variable, previous); }
            })
        };
        int failures = 0;
        try {
            foreach (var audit in audits) {
                try { audit.Check(); Console.WriteLine("PASS " + audit.Name); }
                catch (Exception ex) { failures++; Console.WriteLine("FAIL " + audit.Name + ": " + (ex.InnerException ?? ex).Message); }
            }
            Console.WriteLine($"{audits.Length - failures}/{audits.Length} audits; {checks} assertions; {failures} failures.");
            return failures == 0 ? 0 : 1;
        } finally {
            foreach (var model in Models) model.CleanupTabResources();
            app.Shutdown(); Microsoft.Data.Sqlite.SqliteConnection.ClearAllPools(); Directory.Delete(Root, true);
        }
    }
}

using System.IO;
using System.Reflection;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using System.Globalization;
using FastExplorer.Data;
using FastExplorer.Helpers;
using FastExplorer.Helpers.Converter;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using FastExplorer.ViewModels.Windows;
using Microsoft.Data.Sqlite;

internal static class Program
{
    private const BindingFlags Private = BindingFlags.Instance | BindingFlags.NonPublic;
    private static readonly string Root = Path.Combine(Path.GetTempPath(), "FastExplorer-state-" + Guid.NewGuid());
    private static readonly List<ExplorerViewModel> Models = new();
    private static int checks;
    private static void Assert(bool value, string message) { checks++; if (!value) throw new InvalidOperationException(message); }
    private static object? Call(object obj, string method, params object?[] args) => obj.GetType().GetMethod(method, Private)!.Invoke(obj, args);
    private static void Run(Task task)
    {
        while (!task.IsCompleted) {
            var frame = new DispatcherFrame();
            Dispatcher.CurrentDispatcher.BeginInvoke(DispatcherPriority.Background, new Action(() => frame.Continue = false));
            Dispatcher.PushFrame(frame); Thread.Sleep(1);
        }
        task.GetAwaiter().GetResult();
    }
    private static WindowSettingsService Service() => (WindowSettingsService)Activator.CreateInstance(typeof(WindowSettingsService), Private, null,
        [Path.Combine(Root, Guid.NewGuid() + ".json"), null], null)!;
    private static ExplorerViewModel Model(WindowSettingsService? settings = null)
    {
        var model = new ExplorerViewModel(new FileSystemService((_, _) => { }), windowSettingsService: settings ?? Service());
        Models.Add(model); model.IsHomePage = false;
        typeof(ExplorerViewModel).GetProperty("WindowsRecentFilePaths", Private)!.SetValue(model, (Func<CancellationToken, IEnumerable<string>>)(_ => []));
        return model;
    }
    private static List<FileSystemItem> Recent(ExplorerViewModel model) => (List<FileSystemItem>)typeof(ExplorerViewModel).GetField("_recentFiles", Private)!.GetValue(model)!;
    private static void RefreshHome(ExplorerViewModel model)
    {
        model.NavigateToHome();
        Run((Task)typeof(ExplorerViewModel).GetProperty("PendingHomeWidgets", Private)!.GetValue(model)!);
    }
    private static string FilePath(string name, string text = "content") { string path = Path.Combine(Root, name); File.WriteAllText(path, text); return path; }

    [STAThread]
    private static int Main()
    {
        Directory.CreateDirectory(Root);
        var app = new Application { ShutdownMode = ShutdownMode.OnExplicitShutdown };
        SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
        string language = LocalizationHelper.CurrentLanguageCode;
        var audits = new (string, Action)[]
        {
            ("01 equivalent recent-file paths", () => {
                var vm = Model(); string path = FilePath("recent.txt");
                vm.AddToRecentFiles(path);
                vm.AddToRecentFiles(Path.Combine(Root, ".", "recent.txt"));
                vm.AddToRecentFiles(path.Replace('\\', '/'));
                Assert(Recent(vm).Count == 1 && Recent(vm)[0].FullPath == path, "Equivalent absolute paths must produce one recent-file entry.");
                Recent(vm).Add(new FileSystemItem { FullPath = path.ToUpperInvariant() });
                vm.AddToRecentFiles(path);
                Assert(Recent(vm).Count == 1, "Opening an item must also repair existing case-insensitive duplicates.");
            }),
            ("02 valid recent files after deleted entries", () => {
                var vm = Model();
                for (int i = 0; i < 12; i++) Recent(vm).Add(new FileSystemItem { FullPath = Path.Combine(Root, "deleted-" + i), IsDirectory = false });
                string valid = FilePath("surviving.txt"); vm.AddToRecentFiles(valid);
                Recent(vm).Reverse(); RefreshHome(vm);
                Assert(vm.RecentFilesList.Any(item => item.FullPath == valid), "Deleted history must not prevent later valid session entries from being displayed.");
                vm.IsHomePage = false;
                for (int i = 0; i < 11; i++) vm.AddToRecentFiles(FilePath("valid-" + i));
                RefreshHome(vm);
                Assert(vm.RecentFilesList.Count == 10 && vm.RecentFilesList.All(item => File.Exists(item.FullPath)), "The display limit applies to surviving files.");
            }),
            ("03 shared quick-access updates across panes", () => {
                var settings = Service(); var left = Model(settings); var right = Model(settings);
                string one = Path.Combine(Root, "left"), two = Path.Combine(Root, "right");
                Directory.CreateDirectory(one); Directory.CreateDirectory(two);
                Call(left, "AddToRecentFolders", one); Call(right, "AddToRecentFolders", two);
                Assert(settings.GetSettings().QuickAccessFolderUsages.Select(u => u.Path).ToHashSet().SetEquals([one, two]), "One pane must not overwrite another pane's new folder usage.");
                Call(left, "AddToRecentFolders", two);
                Assert(settings.GetSettings().QuickAccessFolderUsages.Single(u => u.Path == two).AccessCount == 2, "Access counts must incorporate the latest shared usage.");
                Assert(right.GetQuickAccessRecentFolderPathsSnapshot().Single(u => u.Path == two).AccessCount == 2, "A dormant pane must return current shared usage when saving on close.");
            }),
            ("04 equivalent quick-access folder paths", () => {
                var settings = Service(); string folder = Path.Combine(Root, "canonical-folder"); Directory.CreateDirectory(folder);
                settings.GetSettings().QuickAccessFolderUsages = [new() { Path = folder + "\\", AccessCount = 3 }];
                var vm = Model(settings); Call(vm, "AddToRecentFolders", folder.Replace('\\', '/') + "/.");
                var usages = settings.GetSettings().QuickAccessFolderUsages;
                Assert(usages.Count == 1 && usages[0].Path == folder && usages[0].AccessCount == 4, "Folder path spelling must not split its access frequency.");
                settings.GetSettings().QuickAccessFolderUsages = [new() { Path = folder, AccessCount = int.MaxValue }, new() { Path = folder + "\\.", AccessCount = 4 }];
                Call(vm, "AddToRecentFolders", folder);
                Assert(settings.GetSettings().QuickAccessFolderUsages.Single().AccessCount == int.MaxValue, "Merging equivalent legacy usages must preserve counts without overflow.");
                string drive = Path.GetPathRoot(folder)!;
                Call(vm, "AddToRecentFolders", drive); Call(vm, "AddToRecentFolders", "tag:home");
                Assert(settings.GetSettings().QuickAccessFolderUsages.Any(u => u.Path == drive) && settings.GetSettings().QuickAccessFolderUsages.Any(u => u.Path == "tag:home"), "Normalization must preserve drive roots and virtual navigation identifiers.");
            }),
            ("05 localization preserves literal XML entities", () => {
                string path = FilePath("literal.resw", "<root><data name=\"Literal\"><value>&amp;lt;.txt &amp;amp; &amp;#xA;</value></data></root>");
                var read = (Dictionary<string, string>)typeof(LocalizationHelper).GetMethod("LoadFromReswFile", BindingFlags.Static | BindingFlags.NonPublic)!.Invoke(null, [path])!;
                Assert(read["Literal"] == "&lt;.txt &amp; &#xA;", "XML already decodes entities; literal entity text must not be decoded a second time.");
                foreach (string code in new[] { "ja-JP", "en-US", "de-DE", "es-ES", "fr-FR", "hi-IN", "ko-KR", "zh-Hans" }) {
                    LocalizationHelper.CurrentLanguageCode = code;
                    Assert(LocalizationHelper.GetString("FileOverwriteConfirmMessage").Contains('\n'), code + " overwrite confirmations must retain real line breaks.");
                    string size = LocalizationHelper.GetString("FolderSize");
                    Assert(size.StartsWith('<') && size.EndsWith('>'), code + " folder labels must retain angle brackets.");
                    if (code != "ja-JP" && code != "zh-Hans") Assert(LocalizationHelper.GetString("DeleteConfirmMessage").Contains("\"{0}\""), code + " delete confirmations must retain quotation marks.");
                }
                LocalizationHelper.CurrentLanguageCode = "fr-FR";
                Assert(LocalizationHelper.GetString("Today") == "Aujourd'hui", "French apostrophes must survive resource migration.");
            }),
            ("06 exact preview line limit", () => {
                LocalizationHelper.CurrentLanguageCode = "en-US"; var vm = Model();
                string exact = FilePath("exact.txt", string.Join(Environment.NewLine, Enumerable.Range(1, 1000)));
                Run((Task)Call(vm, "LoadTextPreviewAsync", exact, CancellationToken.None)!);
                Assert(!vm.PreviewText.Contains(LocalizationHelper.GetString("PreviewLinesTruncated")), "Exactly 1000 lines must not display a false truncation notice.");
                string extra = FilePath("extra.txt", string.Join(Environment.NewLine, Enumerable.Range(1, 1001)));
                Run((Task)Call(vm, "LoadTextPreviewAsync", extra, CancellationToken.None)!);
                Assert(vm.PreviewText.Contains(LocalizationHelper.GetString("PreviewLinesTruncated")) && !vm.PreviewText.Contains("1001"), "The notice must appear only when an additional line exists.");
            }),
            ("07 stale text while loading a new preview", () => {
                var vm = Model(); vm.PreviewText = "previous file's private text";
                ThreadPool.GetMinThreads(out int min, out int minIo); ThreadPool.GetMaxThreads(out int max, out int maxIo);
                using var gate = new ManualResetEventSlim(); using var entered = new ManualResetEventSlim();
                Task? load = null; Task? blocker = null;
                try {
                    Assert(ThreadPool.SetMinThreads(1, minIo) && ThreadPool.SetMaxThreads(1, maxIo), "Set up a deterministic paused preview read.");
                    blocker = Task.Run(() => { entered.Set(); gate.Wait(); });
                    Assert(entered.Wait(TimeSpan.FromSeconds(5)), "The preview worker must be paused.");
                    load = (Task)Call(vm, "LoadTextPreviewAsync", FilePath("new.txt", "new content"), CancellationToken.None)!;
                    Assert(vm.PreviewText == string.Empty, "Selecting a new preview must clear the previous file's text before reading starts.");
                } finally {
                    gate.Set(); ThreadPool.SetMaxThreads(max, maxIo); ThreadPool.SetMinThreads(min, minIo);
                    if (blocker != null) Run(blocker); if (load != null) Run(load);
                }
                Assert(vm.PreviewText == "new content", "The new preview must eventually replace the cleared content.");
            }),
            ("08 icon caches respect requested size", () => {
                var item = new FileSystemItem { IsDirectory = false, Extension = ".txt", FullPath = FilePath("icon.txt") };
                var converter = new FileIconWithSizeConverter();
                var one = (BitmapSource?)converter.Convert([item, 64d], typeof(ImageSource), null!, CultureInfo.InvariantCulture);
                var two = (BitmapSource?)converter.Convert([item, 128d], typeof(ImageSource), null!, CultureInfo.InvariantCulture);
                Assert(one != null && two != null && one.PixelWidth == 64 && two.PixelWidth == 128, $"A cached 64px file icon must not be returned for a 128px request: {one?.PixelWidth} -> {two?.PixelWidth}.");
                var folders = new FolderPathIconConverter();
                one = (BitmapSource?)folders.Convert(Root, typeof(ImageSource), 64, CultureInfo.InvariantCulture);
                two = (BitmapSource?)folders.Convert(Root, typeof(ImageSource), 128, CultureInfo.InvariantCulture);
                Assert(one != null && two != null && one.PixelWidth == 64 && two.PixelWidth == 128, "Folder icon caching must respect the requested size too.");
                one = (BitmapSource?)folders.Convert(null!, typeof(ImageSource), 64, CultureInfo.InvariantCulture);
                two = (BitmapSource?)folders.Convert(null!, typeof(ImageSource), 128, CultureInfo.InvariantCulture);
                Assert(one != null && two != null && one.PixelWidth == 64 && two.PixelWidth == 128, "Default folder icons must also respect requested sizes.");
            }),
            ("09 properties dialog rejects replaced files", () => {
                string path = FilePath("properties.txt", "original"); var vm = new PropertiesDialogViewModel(path);
                File.Move(path, path + ".original"); File.WriteAllText(path, "replacement"); var before = File.GetAttributes(path);
                vm.IsHidden = true; Run(vm.SaveAttributesCommand.ExecuteAsync(null));
                Assert(File.GetAttributes(path) == before && !string.IsNullOrEmpty(vm.ErrorMessage), "An old properties dialog must not change a replacement file's attributes.");
                File.Delete(path); File.Move(path + ".original", path); Run(vm.SaveAttributesCommand.ExecuteAsync(null));
                Assert(File.GetAttributes(path).HasFlag(FileAttributes.Hidden) && string.IsNullOrEmpty(vm.ErrorMessage), "Restoring the original item must allow a safe retry.");
                File.SetAttributes(path, FileAttributes.Normal);
                string directory = Path.Combine(Root, "properties-directory"); Directory.CreateDirectory(directory);
                var folderVm = new PropertiesDialogViewModel(directory);
                Directory.Move(directory, directory + ".original"); Directory.CreateDirectory(directory);
                before = File.GetAttributes(directory); folderVm.IsHidden = true;
                Run(folderVm.SaveAttributesCommand.ExecuteAsync(null));
                Assert(File.GetAttributes(directory) == before && !string.IsNullOrEmpty(folderVm.ErrorMessage), "Replaced directories must be rejected too.");
                Directory.Delete(directory); Directory.Move(directory + ".original", directory);
                Run(folderVm.SaveAttributesCommand.ExecuteAsync(null));
                Assert(File.GetAttributes(directory).HasFlag(FileAttributes.Hidden) && string.IsNullOrEmpty(folderVm.ErrorMessage), "Saving attributes on the original directory must work.");
                File.SetAttributes(directory, FileAttributes.Normal);
            }),
            ("10 quick tag assignment rejects deleted keys", () => {
                using var db = new SqliteConnection("Data Source=:memory:"); db.Open();
                var bootstrap = typeof(DbInitializer).Assembly.GetType("FastExplorer.Data.DbBootstrapper")!;
                Run((Task)bootstrap.GetMethod("EnsureDatabaseAsync")!.Invoke(null, [db, "StateTests", "1", CancellationToken.None])!);
                bool rejected = false;
                try { Run(TagAssignmentsRepository.AssignTagAsync(db, @"C:\file", "deleted-tag")); } catch (InvalidOperationException) { rejected = true; }
                Assert(rejected, "A context menu containing a deleted tag must not report assignment success.");
                Run(TagAssignmentsRepository.AssignTagAsync(db, @"C:\file", "home"));
                Run(TagAssignmentsRepository.AssignTagAsync(db, @"c:\FILE", "home"));
                Assert(TagAssignmentsRepository.GetTagsForPathAsync(db, @"C:\file").GetAwaiter().GetResult().Count == 1, "Repeated valid assignments remain a successful no-op.");
            })
        };
        int failures = 0;
        try {
            foreach (var (name, audit) in audits) {
                try { audit(); Console.WriteLine("PASS " + name); }
                catch (Exception ex) { failures++; Console.WriteLine("FAIL " + name + ": " + (ex.InnerException ?? ex).Message); }
            }
            Console.WriteLine($"{audits.Length - failures}/{audits.Length} audits passed; {checks} assertions; {failures} failures.");
            return failures == 0 ? 0 : 1;
        } finally {
            foreach (var model in Models) Call(model, "CleanupTabResources");
            LocalizationHelper.CurrentLanguageCode = language;
            if (Path.GetDirectoryName(Root) != Path.TrimEndingDirectorySeparator(Path.GetTempPath())) throw new InvalidOperationException("Unexpected test root.");
            Directory.Delete(Root, true); app.Shutdown();
        }
    }
}

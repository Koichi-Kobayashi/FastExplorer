using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using FastExplorer.Data;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using Microsoft.Data.Sqlite;

internal static class Program
{
    private static readonly string Root = Path.Combine(AppContext.BaseDirectory, "fixtures", Guid.NewGuid().ToString("N"));
    private static readonly List<ExplorerViewModel> Models = new();
    private static int checks;
    private static void Assert(bool condition, string message) { checks++; if (!condition) throw new InvalidOperationException(message); }
    private static void Run(Task task)
    {
        var watch = Stopwatch.StartNew();
        while (!task.IsCompleted) {
            if (watch.Elapsed > TimeSpan.FromSeconds(30)) throw new TimeoutException("Regression timed out.");
            var frame = new DispatcherFrame();
            Dispatcher.CurrentDispatcher.BeginInvoke(DispatcherPriority.Background, new Action(() => frame.Continue = false));
            Dispatcher.PushFrame(frame); Thread.Sleep(1);
        }
        task.GetAwaiter().GetResult();
    }
    private static T Run<T>(Task<T> task) { Run((Task)task); return task.GetAwaiter().GetResult(); }
    private static WindowSettingsService Settings(string name) => new(Path.Combine(Root, name + ".json"), new WindowSettings());
    private static ExplorerViewModel Model()
    {
        var model = new ExplorerViewModel(new FileSystemService((_, _) => { }), windowSettingsService: Settings(Guid.NewGuid().ToString("N")));
        Models.Add(model); return model;
    }
    private static SqliteConnection Database()
    {
        var db = new SqliteConnection("Data Source=:memory:"); db.Open();
        Run(DbBootstrapper.EnsureDatabaseAsync(db, "Regression", "1", default)); return db;
    }
    private static string FileFixture(string name)
    {
        var path = Path.Combine(Root, name); Directory.CreateDirectory(Path.GetDirectoryName(path)!); File.WriteAllText(path, name); return path;
    }
    private static BitmapSource Image(int width, int height, byte red)
    {
        var pixels = new byte[width * height * 4];
        for (int i = 0; i < pixels.Length; i += 4) { pixels[i + 2] = red; pixels[i + 3] = 255; }
        var bitmap = BitmapSource.Create(width, height, 96, 96, PixelFormats.Pbgra32, null, pixels, width * 4);
        bitmap.Freeze(); return bitmap;
    }
    [STAThread]
    private static int Main()
    {
        Directory.CreateDirectory(Root);
        Trace.Listeners.Add(new ConsoleTraceListener());
        var app = new Application { ShutdownMode = ShutdownMode.OnExplicitShutdown };
        SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
        var audits = new (string Name, Action Check)[]
        {
            ("01 settings writers do not share a staging file", () => {
                var service = Settings("shared");
                var staging = Path.Combine(Root, "shared.json.tmp");
                using (var otherWriter = new FileStream(staging, FileMode.CreateNew, FileAccess.Write, FileShare.None)) {
                    try { service.SaveSettings(service.GetSettings()); }
                    catch (IOException) { throw new InvalidOperationException("A different writer's staging file must not block saving settings."); }
                    Assert(File.Exists(staging), "Saving must not remove another writer's staging file.");
                }
                File.Delete(staging);
                var other = Settings("shared");
                Run(Task.WhenAll(Task.Run(() => { for (int i = 0; i < 20; i++) service.SaveSettings(service.GetSettings()); }),
                    Task.Run(() => { for (int i = 0; i < 20; i++) other.SaveSettings(other.GetSettings()); })));
                Assert(!Directory.EnumerateFiles(Root, "shared.json.tmp*").Any(), "Writers must clean up their own staging files.");
            }),
            ("02 tagged paths deduplicate Windows path casing", () => {
                using var db = Database();
                Run(TagAssignmentsRepository.AssignTagAsync(db, @"C:\Fixture\Report.txt", "home"));
                Run(TagAssignmentsRepository.AssignTagAsync(db, @"c:\fixture\REPORT.TXT", "work"));
                var all = Run(TagAssignmentsRepository.GetAllTaggedPathsAsync(db));
                Assert(all.Count == 1 && all[0].tags.Count == 2, "One Windows file with differently cased assignments must produce one row with both tags.");
                using var command = db.CreateCommand();
                command.CommandText = "INSERT INTO tag_assignments SELECT 'c:\\fixture\\REPORT.TXT', tag_id, CURRENT_TIMESTAMP FROM tags JOIN tag_keys USING(tag_key_id) WHERE key='home' AND owner IS NULL;";
                command.ExecuteNonQuery();
                Assert(Run(TagAssignmentsRepository.GetPathsByTagKeyAsync(db, "home")).Count == 1, "Legacy duplicate spellings must not duplicate tag-search paths.");
                Assert(Run(TagAssignmentsRepository.GetTaggedPathsByTagKeyAsync(db, "home")).Count == 1, "Filtered tagged-path dialogs must also deduplicate.");
            }),
            ("03 tag search and assignment accept key casing", () => {
                using var db = Database(); const string path = @"C:\Fixture\tag.txt";
                Run(TagAssignmentsRepository.AssignTagAsync(db, path, "home"));
                Assert(Run(TagAssignmentsRepository.GetPathsByTagKeyAsync(db, "HOME")).Count == 1, "Typing tag:HOME must find the same items as tag:home.");
                var key = Run(TagKeysRepository.CreateTagKeyAsync(db, "Ärea", "#123456", 1));
                Run(TagAssignmentsRepository.AssignTagAsync(db, path, key.ToUpperInvariant()));
                Assert(Run(TagAssignmentsRepository.HasTagAsync(db, path, key.ToUpperInvariant())), "Unicode tag key casing must follow the editor's ordinal comparison.");
                Run(TagAssignmentsRepository.UnassignTagAsync(db, path, key.ToUpperInvariant()));
                Assert(!Run(TagAssignmentsRepository.HasTagAsync(db, path, key)), "Unassignment must resolve the same key identity.");
            }),
            ("04 rejected transfers leave no created destination", () => {
                var service = new FileSystemService((_, _) => { });
                var source = Path.Combine(Root, "source"); Directory.CreateDirectory(source);
                var nested = Path.Combine(source, "should-not-exist");
                Assert(!Run(service.CopyItemAsync(source, nested)) && !Directory.Exists(nested), "Reject self-copy before creating a directory inside the source.");
                Assert(!Run(service.MoveItemAsync(source, nested)) && !Directory.Exists(nested), "Reject self-move before creating a directory inside the source.");
                string absent = Path.Combine(Root, "missing-source"), destination = Path.Combine(Root, "missing-destination");
                Assert(!Run(service.CopyItemAsync(absent, destination)) && !Directory.Exists(destination), "A missing source must not create a destination.");
                Assert(!Run(service.MoveItemAsync(absent, destination)) && !Directory.Exists(destination), "A missing move source must not create a destination.");
            }),
            ("05 ren keeps a nested file in its parent", () => {
                var source = FileFixture("nested/old.txt");
                var service = new CommandBarService(new FileSystemService((_, _) => { }));
                var result = Run(service.ExecuteCommandAsync(service.ParseInput("ren nested/old.txt new.txt", 0, Root, false)));
                Assert(result.Success && File.Exists(Path.Combine(Path.GetDirectoryName(source)!, "new.txt")) && !File.Exists(Path.Combine(Root, "new.txt")),
                    "A basename rename must not silently move a nested source into the pane's current folder.");
            }),
            ("06 cmd fallback supports UNC and literal percent paths", () => {
                const string path = @"\\server\share\100%TEMP%";
                ProcessStartInfo? info = null;
                Assert(Run(TerminalLauncher.OpenAsync(path, _ => true, () => null, start => info = start)), "Fallback must start.");
                Assert(info != null && info.Arguments.Contains("pushd", StringComparison.OrdinalIgnoreCase), "cmd cd /d cannot enter UNC directories; use pushd.");
                Assert(!info!.UseShellExecute && info.Environment.Values.Contains(path) && !info.Arguments.Contains(path), "Pass the literal path through an environment variable so percent signs are not expanded.");
                var local = Path.Combine(Root, "literal%TEMP%! folder"); Directory.CreateDirectory(local);
                Run(TerminalLauncher.OpenAsync(local, Directory.Exists, () => null, start => info = start));
                info!.Arguments = info.Arguments.Replace("/K ", "/C ") + " && cd";
                info.CreateNoWindow = true; info.RedirectStandardOutput = true;
                using var process = Process.Start(info)!;
                var output = Run(process.StandardOutput.ReadToEndAsync()).Trim(); process.WaitForExit();
                Assert(process.ExitCode == 0 && output.Equals(local, StringComparison.OrdinalIgnoreCase), "A real hidden cmd must enter the exact local path containing percent and exclamation characters.");
            }),
            ("07 text shortcut paste processes every path", () => {
                string first = FileFixture("first target.txt"), second = FileFixture("second target.txt");
                var parent = Path.Combine(Root, "shortcuts"); Directory.CreateDirectory(parent);
                var model = Model();
                model.ShortcutCreatorOverride = (stage, target) => File.WriteAllText(stage, target);
                int count = Run(model.PasteShortcutDataAsync(parent, [], $"\"{first}\"{Environment.NewLine}\"{second}\""));
                Assert(count == 2 && Directory.GetFiles(parent, "*.lnk").Length == 2, "Pasting two copied paths as text must create both shortcuts.");
                Assert(Directory.GetFiles(parent, "*.lnk").Select(File.ReadAllText).ToHashSet().SetEquals([first, second]), "Each shortcut must keep its own target.");
                var unquotedParent = Path.Combine(Root, "unquoted-shortcuts"); Directory.CreateDirectory(unquotedParent);
                FileFixture("first"); // A valid prefix must not become an extra target.
                Assert(Run(model.PasteShortcutDataAsync(unquotedParent, [], first + Environment.NewLine + second)) == 2,
                    "Unquoted paths containing spaces must be kept whole, without creating shortcuts for their prefixes.");
            }),
            ("08 path-specific icon cache preserves case", () => {
                var prefix = "case-test:" + Guid.NewGuid() + ":";
                int decodes = 0;
                ImageSource Decode(byte red) { decodes++; return Image(16, 16, red); }
                AsyncIconCache.Get(prefix + "App.ico", 16, () => Decode(40)); Run(AsyncIconCache.WaitForIdleAsync());
                AsyncIconCache.Get(prefix + "app.ico", 16, () => Decode(200)); Run(AsyncIconCache.WaitForIdleAsync());
                var result = (BitmapSource)AsyncIconCache.Get(prefix + "app.ico", 16, () => Decode(200));
                var pixels = new byte[16 * 16 * 4]; result.CopyPixels(pixels, 16 * 4, 0);
                Assert(decodes == 2 && pixels[2] == 200, "Distinct files in a case-sensitive directory must not share a path-specific icon.");
            }),
            ("09 expired cloud status is no longer current", () => {
                long clock = 0; int reads = 0; const string path = @"C:\Cloud\fixture.txt";
                var cache = new CloudStatusCache(p => { reads++; return CloudStatusResult.FromShell(p, 0, 19, 1); }, () => clock);
                var first = Run(cache.GetAsync(path, default))!.Value;
                clock = CloudStatusCache.Lifetime(first.Status) + 1;
                Assert(!cache.IsCurrent(path, first.Version), "An expired visible status must not suppress its next viewport refresh.");
                var next = Run(cache.GetAsync(path, default))!.Value;
                Assert(reads == 2 && next.Version != first.Version, "Expired states must be queried again.");
            }),
            ("10 image preview bounds both dimensions", () => {
                var path = Path.Combine(Root, "portrait.png");
                var encoder = new PngBitmapEncoder(); encoder.Frames.Add(BitmapFrame.Create(Image(256, 1024, 200)));
                using (var stream = File.Create(path)) encoder.Save(stream);
                var model = Model();
                var method = typeof(ExplorerViewModel).GetMethod("LoadImagePreviewAsync", BindingFlags.Instance | BindingFlags.NonPublic)!;
                Run((Task)method.Invoke(model, [path, CancellationToken.None])!);
                var image = model.PreviewImage;
                Assert(image != null && image.PixelHeight <= 800 && image.PixelWidth <= 800, $"Tall previews must bound both dimensions; actual: {image?.PixelWidth} x {image?.PixelHeight}.");
                Assert(Math.Abs((double)image!.PixelWidth / image.PixelHeight - .25) < .01 && image.IsFrozen, "Preview must preserve aspect ratio and worker-thread safety.");
                using (var exclusive = new FileStream(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
                    Assert(exclusive.Length > 0, "A loaded preview must release the source file.");
                var smallPath = Path.Combine(Root, "small.png");
                var small = new PngBitmapEncoder(); small.Frames.Add(BitmapFrame.Create(Image(16, 32, 20)));
                using (var stream = File.Create(smallPath)) small.Save(stream);
                Run((Task)method.Invoke(model, [smallPath, CancellationToken.None])!);
                Assert(model.PreviewImage is { PixelWidth: 16, PixelHeight: 32 }, "Small images must not be enlarged during decoding.");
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
            app.Shutdown(); SqliteConnection.ClearAllPools(); Directory.Delete(Root, true);
        }
    }
}

using System.Globalization;
using System.IO;
using System.Reflection;
using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using FastExplorer.Data;
using FastExplorer.Helpers;
using FastExplorer.Logging;
using FastExplorer.Models;
using FastExplorer.Services;
using FastExplorer.ViewModels.Pages;
using Microsoft.Data.Sqlite;
using Microsoft.Extensions.Logging;

internal static class Program
{
    private const BindingFlags Private = BindingFlags.Instance | BindingFlags.NonPublic;
    private static readonly string Root = Path.Combine(Path.GetTempPath(), "FastExplorer-recovery-" + Guid.NewGuid());
    private static readonly List<ExplorerViewModel> Models = new();
    private static int checks;
    private static void Assert(bool value, string message) { checks++; if (!value) throw new InvalidOperationException(message); }
    private static WindowSettingsService Settings() => (WindowSettingsService)Activator.CreateInstance(typeof(WindowSettingsService), Private, null,
        [Path.Combine(Root, Guid.NewGuid() + ".json"), null], null)!;
    private static ExplorerViewModel Model(FavoriteService? favorites = null)
    {
        var model = new ExplorerViewModel(new FileSystemService((_, _) => { }), favorites, Settings());
        Models.Add(model); model.IsHomePage = false; return model;
    }
    private static SqliteConnection Database()
    {
        var conn = new SqliteConnection("Data Source=:memory:"); conn.Open();
        var type = typeof(DbInitializer).Assembly.GetType("FastExplorer.Data.DbBootstrapper")!;
        ((Task)type.GetMethod("EnsureDatabaseAsync")!.Invoke(null, [conn, "RecoveryTest", "1", CancellationToken.None])!).GetAwaiter().GetResult();
        return conn;
    }
    private static RollingFileLoggerProvider Logger(string name, long size = 1_048_576) => new(new RollingFileLoggerOptions {
        LogDirectoryPath = Path.Combine(Root, name), MaxFileBytes = size });
    private static void Sql(SqliteConnection db, string sql) { using var command = db.CreateCommand(); command.CommandText = sql; command.ExecuteNonQuery(); }
    private static string ReadLog(string path) { using var file = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite); using var reader = new StreamReader(file); return reader.ReadToEnd(); }
    private static object Drop(string method, params object[] args) => typeof(FileSystemItem).Assembly.GetType("FastExplorer.Helpers.FileDropInput")!
        .GetMethod(method, BindingFlags.NonPublic | BindingFlags.Static)!.Invoke(null, args)!;

    [STAThread]
    private static int Main()
    {
        Directory.CreateDirectory(Root);
        var app = new Application { ShutdownMode = ShutdownMode.OnExplicitShutdown };
        string language = LocalizationHelper.CurrentLanguageCode;
        var audits = new (string, Action)[] {
            ("01 undo and redo retry after exceptions", () => {
                var service = new UndoRedoService(); var operation = new RetryOperation(); service.AddOperation(operation);
                Assert(!service.Undo(), "The initial simulated transient failure must be reported.");
                Assert(service.CanUndo && service.Undo() && service.CanRedo, "Undo exceptions must preserve the operation for retry.");
                Assert(!service.Redo(), "The initial redo failure must be reported.");
                Assert(service.CanRedo && service.Redo() && service.CanUndo, "Redo exceptions must preserve the operation for retry.");
                Assert(service.Undo() && service.Redo(), "A recovered operation must keep normal undo/redo ordering.");
            }),
            ("02 editing a deleted tag rejects the save", () => {
                using var db = Database(); bool rejected = false;
                try { TagKeysRepository.UpdateTagKeyAsync(db, "deleted", "new name", "#123456", 1).GetAwaiter().GetResult(); }
                catch (InvalidOperationException) { rejected = true; }
                Assert(rejected, "An editor whose tag has been deleted must not report a successful save.");
                string key = TagKeysRepository.CreateTagKeyAsync(db, "Custom", "#123456", 10).GetAwaiter().GetResult();
                TagKeysRepository.UpdateTagKeyAsync(db, key, "Renamed", "#654321", 11).GetAwaiter().GetResult();
                Assert(TagKeysRepository.GetAllTagKeysAsync(db).GetAwaiter().GetResult().Single(t => t.key == key).displayName == "Renamed", "Existing custom tags must still update successfully.");
            }),
            ("03 storage failure cannot escape the logger", () => {
                using var provider = Logger("storage");
                object writer = typeof(RollingFileLoggerProvider).GetField("_writer", Private)!.GetValue(provider)!;
                var field = writer.GetType().GetField("_writer", Private)!;
                ((StreamWriter)field.GetValue(writer)!).Dispose();
                field.SetValue(writer, new StreamWriter(new FailingStream()));
                provider.CreateLogger("Test").LogError(new IOException("original failure"), "Original error must survive a disk failure.");
                Assert(true, "A log output failure must not interrupt the original error handler.");
                provider.CreateLogger("Test").LogError(new IOException("recovered"), "Storage recovered.");
                Assert(Directory.GetFiles(Path.Combine(Root, "storage")).Any(file => ReadLog(file).Contains("Storage recovered.")), "The next log must reopen storage after a transient failure.");
                provider.Dispose();
                provider.CreateLogger("Test").LogError(new IOException("late callback"), "Must not reopen a disposed provider.");
                Assert(!provider.CreateLogger("Test").IsEnabled(LogLevel.Error), "Disposed storage must remain closed even after a late callback.");
            }),
            ("04 exception rendering cannot escape the logger", () => {
                using var provider = Logger("rendering");
                provider.CreateLogger("Test").LogError(new UnrenderableException(), "Preserve this diagnostic message.");
                string text = string.Join("", Directory.GetFiles(Path.Combine(Root, "rendering")).Select(ReadLog));
                Assert(text.Contains("Preserve this diagnostic message."), "A broken exception ToString must not discard the readable log message.");
                provider.CreateLogger("Test").Log(LogLevel.Error, default, new UnrenderableState(), new IOException("real error"), (_, _) => throw new FormatException("broken formatter"));
                text = string.Join("", Directory.GetFiles(Path.Combine(Root, "rendering")).Select(ReadLog));
                Assert(text.Contains("real error") && text.Contains("[Log message unavailable]"), "Broken formatters and state rendering must preserve the exception diagnostic.");
            }),
            ("05 oversized first log entry does not create an empty rotation", () => {
                using (var provider = Logger("oversized", 256)) provider.CreateLogger("Test").LogError(new IOException("large error"), new string('x', 1000));
                var files = Directory.GetFiles(Path.Combine(Root, "oversized"));
                Assert(files.Length == 1 && new FileInfo(files[0]).Length > 0, "An oversized first entry must occupy one file without leaving an empty index zero.");
                using (var provider = Logger("oversized", 256)) provider.CreateLogger("Test").LogError(new IOException("next entry"), "New record.");
                Assert(Directory.GetFiles(Path.Combine(Root, "oversized")).Length == 2, "The following entry must rotate a nonempty oversized file.");
            }),
            ("06 formatted error messages use the error as their argument", () => {
                LocalizationHelper.CurrentLanguageCode = "en-US";
                string message = LocalizationHelper.GetString("OpenFileError", "Fallback: {0}", "DISK_FAILURE");
                Assert(message.Contains("DISK_FAILURE") && !message.Contains("Fallback:"), "The fallback template must not be substituted as the error argument.");
                message = LocalizationHelper.GetString("MissingRecoveryMessage", "Fallback: {0}", "DISK_FAILURE");
                Assert(message == "Fallback: DISK_FAILURE", "A missing translation must format the provided fallback.");
                foreach (string code in new[] { "ja-JP", "en-US", "fr-FR", "de-DE", "es-ES", "hi-IN", "ko-KR", "zh-Hans" }) {
                    LocalizationHelper.CurrentLanguageCode = code;
                    foreach (string key in new[] { "ExtractionError", "CompressionError", "OpenFileError", "OpenWithProgramError", "OpenTerminalError" })
                        Assert(LocalizationHelper.GetString(key, "Fallback: {0}", "ERROR_DETAIL").Contains("ERROR_DETAIL"), code + " / " + key + " must display the actual exception detail.");
                }
                Assert(LocalizationHelper.GetString("MissingPlainRecoveryMessage", "Plain fallback") == "Plain fallback", "Two-argument fallback calls must retain their existing meaning.");
                Assert(LocalizationHelper.GetString("DeleteConfirmMessage", new object[] { "sample.txt" }).Contains("sample.txt"), "Explicit format argument arrays must still work.");
            }),
            ("07 pinned standard folders survive a language change", () => {
                var favorites = (FavoriteService)RuntimeHelpers.GetUninitializedObject(typeof(FavoriteService));
                typeof(FavoriteService).GetField("_favoritesFilePath", Private)!.SetValue(favorites, Path.Combine(Root, "favorites.json"));
                var recycle = new FavoriteItem { Name = "ごみ箱", Path = "shell:RecycleBinFolder" };
                var impostor = new FavoriteItem { Name = "Desktop", Path = Root };
                typeof(FavoriteService).GetField("_favorites", Private)!.SetValue(favorites, new List<FavoriteItem> { recycle, impostor });
                LocalizationHelper.CurrentLanguageCode = "en-US"; var model = Model(favorites);
                typeof(ExplorerViewModel).GetMethod("LoadPinnedFolders", Private)!.Invoke(model, null);
                Assert(model.PinnedFolders.Contains(recycle) && !model.PinnedFolders.Contains(impostor), "Pinned classification must use standard folder paths rather than translated display names.");
                using var downloads = Microsoft.WindowsAPICodePack.Shell.KnownFolders.Downloads;
                var renamed = new FavoriteItem { Name = "User label", Path = downloads.Path };
                favorites.GetFavorites().Add(renamed);
                typeof(ExplorerViewModel).GetMethod("LoadPinnedFolders", Private)!.Invoke(model, null);
                Assert(model.PinnedFolders.Contains(renamed), "The actual Windows Downloads location must remain pinned even with a custom label.");
            }),
            ("08 renamed extension refreshes a live binding", () => {
                var model = Model(); string oldPath = Path.Combine(Root, "before.txt"), newPath = Path.Combine(Root, "after.csv");
                File.WriteAllText(newPath, "content");
                var item = new FileSystemItem { FullPath = oldPath, Name = "before.txt", Extension = ".txt" }; model.Items.Add(item);
                var text = new TextBlock(); BindingOperations.SetBinding(text, TextBlock.TextProperty, new Binding(nameof(FileSystemItem.Extension)) { Source = item });
                model.UpdateRenamedItem(oldPath, newPath);
                Assert(item.Extension == ".csv" && text.Text == ".csv", "Updating only a renamed item must refresh its extension column.");
            }),
            ("09 drag payload deduplicates and falls back when empty", () => {
                string path = Path.Combine(Root, "drop.txt");
                var data = new DataObject(); data.SetData(DataFormats.FileDrop, new[] { path, path.ToUpperInvariant(), " " });
                var paths = (List<string>)Drop("GetPaths", data);
                Assert(paths.Count == 1 && paths[0] == path, "Repeated external drag entries must not run the same file operation twice.");
                data = new DataObject(); data.SetData(DataFormats.FileDrop, Array.Empty<string>());
                data.SetData("FileSystemItem", new FileSystemItem { FullPath = path });
                Assert(((List<string>)Drop("GetPaths", data)).SequenceEqual([path]), "An empty FileDrop format must allow the usable internal payload.");
                data.SetData("FileSystemItems", new[] { new FileSystemItem { FullPath = path }, new FileSystemItem { FullPath = path.ToUpperInvariant() } });
                Assert(((List<string>)Drop("GetPaths", data)).SequenceEqual([path]), "Internal multi-item payloads must deduplicate too.");
                string originalDragPath = Path.Combine(Root, "drag-original.txt"); data.SetData(DataFormats.FileDrop, new[] { originalDragPath });
                Assert(((List<string>)Drop("GetPaths", data)).SequenceEqual([originalDragPath]), "Nonempty FileDrop paths must retain priority over mutable list items.");
            }),
            ("10 moving tags merges case-insensitive destination collisions", () => {
                using var db = Database();
                TagAssignmentsRepository.AssignTagAsync(db, @"C:\source\child.txt", "home").GetAwaiter().GetResult();
                TagAssignmentsRepository.AssignTagAsync(db, @"c:\TARGET\child.txt", "home").GetAwaiter().GetResult();
                TagAssignmentsRepository.AssignTagAsync(db, @"c:\TARGET\child.txt", "work").GetAwaiter().GetResult();
                TagAssignmentsRepository.UpdatePathAsync(db, @"C:\source", @"C:\target").GetAwaiter().GetResult();
                var tags = TagAssignmentsRepository.GetTagsForPathAsync(db, @"C:\target\child.txt").GetAwaiter().GetResult();
                Assert(tags.Count == 2 && tags.Select(t => t.key).ToHashSet().SetEquals(["home", "work"]), "A move must not duplicate a tag already assigned to the same Windows destination path.");
                Assert(TagAssignmentsRepository.GetTagsForPathAsync(db, @"C:\source\child.txt").GetAwaiter().GetResult().Count == 0, "Successful relocation must clear the source assignments.");
                TagAssignmentsRepository.UpdatePathAsync(db, @"C:\target", @"c:\TARGET").GetAwaiter().GetResult();
                Assert(TagAssignmentsRepository.GetTagsForPathAsync(db, @"c:\TARGET\child.txt").GetAwaiter().GetResult().Count == 2, "Case-only renames must preserve all tags.");
                Sql(db, "CREATE TRIGGER fail_relocation BEFORE INSERT ON tag_assignments BEGIN SELECT RAISE(ABORT, 'failed insert'); END;");
                bool rejected = false;
                try { TagAssignmentsRepository.UpdatePathAsync(db, @"c:\TARGET", @"C:\failed").GetAwaiter().GetResult(); } catch (SqliteException) { rejected = true; }
                Assert(rejected && TagAssignmentsRepository.GetTagsForPathAsync(db, @"C:\target\child.txt").GetAwaiter().GetResult().Count == 2, "A failed relocation must roll back source deletion.");
                Sql(db, "DROP TRIGGER fail_relocation;");
                using (var tx = db.BeginTransaction()) {
                    TagAssignmentsRepository.UpdatePathAsync(db, @"c:\TARGET", @"C:\transaction", tx).GetAwaiter().GetResult(); tx.Rollback();
                }
                Assert(TagAssignmentsRepository.GetTagsForPathAsync(db, @"C:\target\child.txt").GetAwaiter().GetResult().Count == 2, "Caller-owned transactions must remain available for rollback.");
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
            foreach (var model in Models) typeof(ExplorerViewModel).GetMethod("CleanupTabResources", Private)!.Invoke(model, null);
            LocalizationHelper.CurrentLanguageCode = language;
            if (Path.GetDirectoryName(Root) != Path.TrimEndingDirectorySeparator(Path.GetTempPath())) throw new InvalidOperationException("Unexpected test root.");
            Directory.Delete(Root, true); app.Shutdown();
        }
    }
    private sealed class RetryOperation : IUndoableOperation {
        private bool undoFails = true, redoFails = true;
        public string Description => "Transient failure";
        public bool Undo() { if (undoFails) { undoFails = false; throw new IOException("retry undo"); } return true; }
        public bool Redo() { if (redoFails) { redoFails = false; throw new IOException("retry redo"); } return true; }
    }
    private sealed class UnrenderableException : Exception { public override string ToString() => throw new InvalidOperationException("Cannot render"); }
    private sealed class UnrenderableState { public override string ToString() => throw new InvalidOperationException("Cannot render state"); }
    private sealed class FailingStream : Stream {
        public override bool CanRead => false;
        public override bool CanSeek => false;
        public override bool CanWrite => true;
        public override long Length => 0;
        public override long Position { get => 0; set => throw new NotSupportedException(); }
        public override void Flush() { }
        public override void Write(byte[] buffer, int offset, int count) => throw new IOException("Simulated unavailable disk");
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
    }
}

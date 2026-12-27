using System.IO;
using System.Reflection;
using System.Text.Json;
using FastExplorer.Data;
using FastExplorer.Services;
using Microsoft.Data.Sqlite;

internal static partial class Program
{
    private const BindingFlags Private = BindingFlags.Instance | BindingFlags.NonPublic;
    private static readonly string Root = Path.Combine(Path.GetTempPath(), "FastExplorer-persistence-" + Guid.NewGuid());
    private static int checks;
    private static void Assert(bool condition, string message) { checks++; if (!condition) throw new InvalidOperationException(message); }
    private static void Run(Task task) => task.GetAwaiter().GetResult();
    private static T Run<T>(Task<T> task) => task.GetAwaiter().GetResult();
    private static void Sql(SqliteConnection conn, string sql) { using var cmd = conn.CreateCommand(); cmd.CommandText = sql; cmd.ExecuteNonQuery(); }
    private static long Count(SqliteConnection conn, string table) { using var cmd = conn.CreateCommand(); cmd.CommandText = "SELECT COUNT(*) FROM " + table; return (long)cmd.ExecuteScalar()!; }
    private static SqliteConnection Database()
    {
        var conn = new SqliteConnection("Data Source=:memory:"); conn.Open();
        var type = typeof(DbInitializer).Assembly.GetType("FastExplorer.Data.DbBootstrapper")!;
        Run((Task)type.GetMethod("EnsureDatabaseAsync")!.Invoke(null, [conn, "Test", "1", CancellationToken.None])!);
        return conn;
    }
    private static WindowSettingsService Service(string file, WindowSettings? preloaded = null) =>
        (WindowSettingsService)Activator.CreateInstance(typeof(WindowSettingsService), Private, null, [file, preloaded], null)!;
    private static bool Rejected<TException>(Action action) where TException : Exception
    {
        try { action(); return false; } catch (TException) { return true; }
    }

    [STAThread]
    private static int Main(string[] args)
    {
        if (args is ["--writer", var id, var lane]) return RunWriter(id, int.Parse(lane));
        Directory.CreateDirectory(Root);
        var audits = new (string, Action)[]
        {
            ("settings preserve independent changes across processes", ConcurrentSettings),
            ("settings handle reader contention and preserve the last good file", ReaderContention),
            ("settings keep related session fields together", SessionSettings),
            ("a stale window cannot undo a newer split session", StaleSplitSession),
            ("01 Windows path case and duplicate assignments", () => {
                using var db = Database(); const string original = @"C:\Ärea\Report.txt", variant = @"c:\äREA\REPORT.TXT";
                Run(TagAssignmentsRepository.AssignTagAsync(db, original, "home"));
                Assert(Run(TagAssignmentsRepository.HasTagAsync(db, variant, "home")), "Windows path casing must not hide an assigned tag.");
                Assert(Run(TagAssignmentsRepository.GetTagsForPathAsync(db, variant)).Count == 1, "Single-path lookup must use the same path identity.");
                Assert(Run(TagLookupRepository.GetTagTextByPathsAsync(db, [variant]))[variant] == "Home", "Batch lookup must respect path casing.");
                Assert(Run(TagLookupRepository.GetTagTextByPathsOrderedAsync(db, [variant]))[variant] == "Home", "Ordered batch lookup must respect path casing.");
                Assert(Run(TagLookupRepository.GetTagsByPathsAsync(db, [variant]))[variant].Count == 1, "Detailed batch lookup must respect path casing.");
                Run(TagAssignmentsRepository.AssignTagAsync(db, variant, "home"));
                Assert(Count(db, "tag_assignments") == 1, "Assigning the same Windows path must not create a duplicate.");
                var delta = Run(TagAssignmentsRepository.SetTagsAsync(db, variant, ["work"]));
                Assert(delta == (1, 1) && Count(db, "tag_assignments") == 1, "Synchronizing tags must replace the existing path's tags.");
                Run(TagAssignmentsRepository.UnassignTagAsync(db, original, "work"));
                Assert(Count(db, "tag_assignments") == 0, "Unassign must also respect path identity.");
                using var disk = new SqliteConnection(new SqliteConnectionStringBuilder {
                    DataSource = Path.Combine(Root, "reopen.db"), Pooling = false }.ToString());
                disk.Open(); db.BackupDatabase(disk);
                Run(TagAssignmentsRepository.AssignTagAsync(disk, original, "home")); disk.Close(); disk.Open();
                Assert(Run(TagAssignmentsRepository.HasTagAsync(disk, variant, "home")), "The comparison must survive reopening the same connection.");
            }),
            ("batch lookup preserves paths and transactions across SQL batches", () => {
                using var db = Database();
                var paths = Enumerable.Range(0, 513).Select(i => $@"C:\タグ\引用符'-$p{i}.txt").ToArray();
                var assigned = new[] { paths[0], paths[255], paths[256], paths[511], paths[512] };
                foreach (string path in assigned)
                    Run(TagAssignmentsRepository.AssignTagAsync(db, path.ToLowerInvariant(), "home"));
                var input = paths.Concat([paths[255].ToLowerInvariant(), "", " "]).ToArray();

                var plain = Run(TagLookupRepository.GetTagTextByPathsAsync(db, input));
                var ordered = Run(TagLookupRepository.GetTagTextByPathsOrderedAsync(db, input));
                Assert(plain.Count == paths.Length && ordered.Count == paths.Length &&
                    paths.All(path => plain[path] == ordered[path]), "Both text lookups must keep every distinct path.");
                Assert(assigned.All(path => ordered[path] == "Home") && ordered[paths[1]] == "",
                    "Full SQL batches and the final partial batch must keep the right tags.");

                using (var tx = db.BeginTransaction())
                {
                    Run(TagAssignmentsRepository.AssignTagAsync(db, paths[257], "work", tx));
                    var detailed = Run(TagLookupRepository.GetTagsByPathsAsync(db, input, tx));
                    Assert(detailed.Count == assigned.Length + 1 && assigned.All(path => detailed[path].Single().displayName == "Home") &&
                        detailed[paths[257]].Single().displayName == "Work", "Detailed lookup must see the caller's transaction.");
                    tx.Rollback();
                }

                using var canceled = new CancellationTokenSource();
                canceled.Cancel();
                Assert(Rejected<OperationCanceledException>(() => Run(TagLookupRepository.GetTagsByPathsAsync(db, input, ct: canceled.Token))),
                    "Lookup must honor cancellation.");
                var retry = Run(TagLookupRepository.GetTagsByPathsAsync(db, [paths[512]]));
                Assert(retry.Count == 1 && retry[paths[512]].Single().displayName == "Home",
                    "A later short lookup must not include paths from earlier SQL batches.");
            }),
            ("02 clearing shared tags preserves personal tags", () => {
                using var db = Database();
                Sql(db, "INSERT INTO tags(tag_key_id, owner) SELECT tag_key_id, 'alice' FROM tag_keys WHERE key='home'; INSERT INTO tag_assignments SELECT 'C:\\file', tag_id, CURRENT_TIMESTAMP FROM tags WHERE owner='alice';");
                Run(TagAssignmentsRepository.AssignTagAsync(db, @"C:\file", "home"));
                Run(TagAssignmentsRepository.ClearTagsAsync(db, @"C:\file"));
                Assert(Count(db, "tag_assignments") == 1, "ClearTags documents shared tags only; personal assignments must survive.");
                Assert(!Run(TagAssignmentsRepository.HasTagAsync(db, @"C:\file", "home")), "Shared assignment must be removed.");
            }),
            ("03 failed tag creation is atomic", () => {
                using var db = Database(); long before = Count(db, "tag_keys");
                Sql(db, "CREATE TRIGGER fail_tag BEFORE INSERT ON tags BEGIN SELECT RAISE(ABORT, 'injected failure'); END;");
                Assert(Rejected<SqliteException>(() => Run(TagKeysRepository.CreateTagKeyAsync(db, "New tag", "#123456", 1))), "Injected shared-tag creation failure must surface.");
                Assert(Count(db, "tag_keys") == before, "A failed create must not leave an unusable tag key behind.");
                Sql(db, "DROP TRIGGER fail_tag;");
                Assert(Run(TagKeysRepository.CreateTagKeyAsync(db, "New tag", "#123456", 1)) == "new_tag", "Retry must reuse the original key.");
                using var tx = db.BeginTransaction();
                Run(TagKeysRepository.CreateTagKeyAsync(db, "Caller transaction", "#123456", 1, tx)); tx.Rollback();
                Assert(Count(db, "tag_keys") == before + 1, "The caller must retain ownership of an external transaction.");
            }),
            ("04 deletion cleans dependent tags with foreign keys disabled", () => {
                using var db = Database(); string key = Run(TagKeysRepository.CreateTagKeyAsync(db, "Delete me", "#123456", 1));
                Sql(db, "PRAGMA foreign_keys=OFF;"); Run(TagKeysRepository.DeleteTagKeyAsync(db, key));
                Assert(Count(db, "tags") == 5, "Normal SQLite connections must not accumulate orphan tags after deleting a key.");
                string replacement = Run(TagKeysRepository.CreateTagKeyAsync(db, "Replacement", "#123456", 1));
                Run(TagAssignmentsRepository.AssignTagAsync(db, @"C:\file", replacement));
                Assert(Run(TagAssignmentsRepository.GetTagsForPathAsync(db, @"C:\file")).Count == 1, "Reused row IDs must not resurrect orphan tags.");
                Assert(Rejected<InvalidOperationException>(() => Run(TagKeysRepository.DeleteTagKeyAsync(db, replacement))), "Assigned tags remain protected even with foreign keys disabled.");
                Assert(Rejected<InvalidOperationException>(() => Run(TagKeysRepository.DeleteTagKeyAsync(db, "home"))), "System tags remain protected.");
                string failing = Run(TagKeysRepository.CreateTagKeyAsync(db, "Failed deletion", "#123456", 1));
                Sql(db, "INSERT INTO keyword_rules SELECT 'example', tag_key_id, 1 FROM tag_keys WHERE key='failed_deletion'; CREATE TRIGGER fail_delete BEFORE DELETE ON tag_keys BEGIN SELECT RAISE(ABORT, 'injected failure'); END;");
                Assert(Rejected<SqliteException>(() => Run(TagKeysRepository.DeleteTagKeyAsync(db, failing))), "Delete failure must surface.");
                Assert(Count(db, "keyword_rules") == 1 && Count(db, "tags") == 7, "Failed deletion must roll back dependent rows too.");
                Sql(db, "DROP TRIGGER fail_delete;");
                using (var tx = db.BeginTransaction()) { Run(TagKeysRepository.DeleteTagKeyAsync(db, failing, tx)); tx.Rollback(); }
                Assert(Count(db, "keyword_rules") == 1 && Count(db, "tags") == 7, "Deleting within a caller transaction must not commit it.");
            }),
            ("05 missing desired tag must not erase existing assignments", () => {
                using var db = Database(); const string path = @"C:\file";
                Run(TagAssignmentsRepository.AssignTagAsync(db, path, "home"));
                Assert(Rejected<InvalidOperationException>(() => Run(TagAssignmentsRepository.SetTagsAsync(db, path, ["work", "deleted-in-another-window"]))), "A stale editor's missing tag must fail instead of silently accepting a partial tag set.");
                Assert(Run(TagAssignmentsRepository.HasTagAsync(db, path, "home")) && Count(db, "tag_assignments") == 1, "A rejected tag set must preserve all original assignments.");
                Assert(Run(TagAssignmentsRepository.SetTagsAsync(db, path, ["work"])) == (1, 1), "A successful retry must remain possible on the same connection.");
                Assert(Run(TagAssignmentsRepository.SetTagsAsync(db, path, ["WORK"])) == (0, 0), "Existing case-insensitive tag-key behavior must remain intact.");
                using (var tx = db.BeginTransaction()) { Run(TagAssignmentsRepository.SetTagsAsync(db, path, ["home"], tx)); tx.Rollback(); }
                Assert(Run(TagAssignmentsRepository.HasTagAsync(db, path, "work")), "Tag synchronization must not commit a caller's transaction.");
                Sql(db, "CREATE TRIGGER fail_unassign BEFORE DELETE ON tag_assignments BEGIN SELECT RAISE(ABORT, 'injected failure'); END;");
                Assert(Rejected<SqliteException>(() => Run(TagAssignmentsRepository.SetTagsAsync(db, path, ["home"]))), "An injected partial synchronization failure must surface.");
                Assert(Count(db, "tag_assignments") == 1 && Run(TagAssignmentsRepository.HasTagAsync(db, path, "work")), "Synchronization failure must roll back the preceding addition.");
            }),
            ("06 root path relocation preserves descendants", () => {
                using var db = Database();
                Run(TagAssignmentsRepository.AssignTagAsync(db, @"C:\file", "home"));
                Run(TagAssignmentsRepository.AssignTagAsync(db, @"C:\folder\child", "work"));
                Run(TagAssignmentsRepository.AssignTagAsync(db, @"C:\", "important"));
                Run(TagAssignmentsRepository.UpdatePathAsync(db, @"C:\", @"D:\Archive"));
                Assert(Run(TagAssignmentsRepository.HasTagAsync(db, @"D:\Archive\file", "home")), "A root prefix must not require a second directory separator.");
                Assert(Run(TagAssignmentsRepository.HasTagAsync(db, @"D:\Archive\folder\child", "work")), "Descendant suffixes must retain exactly one separator.");
                Assert(Run(TagAssignmentsRepository.HasTagAsync(db, @"D:\Archive", "important")), "The root's own tag must move too.");
                Run(TagAssignmentsRepository.AssignTagAsync(db, @"D:\ArchiveExtra\file", "home"));
                Run(TagAssignmentsRepository.UpdatePathAsync(db, @"D:\Archive\", @"E:\"));
                Assert(Run(TagAssignmentsRepository.HasTagAsync(db, @"E:\file", "home")), "Relocating into a root must not duplicate separators.");
                Assert(Run(TagAssignmentsRepository.HasTagAsync(db, @"D:\ArchiveExtra\file", "home")), "A similarly named sibling must not be rewritten.");
            }),
            ("07 invalid tag colors cannot be persisted", () => {
                using var db = Database(); long before = Count(db, "tag_keys");
                Assert(Rejected<ArgumentException>(() => Run(TagKeysRepository.CreateTagKeyAsync(db, "Invalid", "#GG0000", 1))), "Nonempty invalid colors must be rejected before creation.");
                Assert(Count(db, "tag_keys") == before, "Invalid colors must not create rows.");
                string key = Run(TagKeysRepository.CreateTagKeyAsync(db, "Valid", "#123456", 1));
                Assert(Rejected<ArgumentException>(() => Run(TagKeysRepository.UpdateTagKeyAsync(db, key, "Changed", "garbage", 2))), "Editing must validate colors too.");
                Assert(Run(TagKeysRepository.GetAllTagKeysAsync(db)).Single(t => t.key == key).color == "#123456", "Failed edit must preserve the existing valid color.");
            }),
            ("08 startup accepts the settings writer's JSON", () => {
                string file = Path.Combine(Root, "startup.json");
                var service = Service(file); var settings = service.GetSettings(); settings.Theme = "Dark"; settings.LanguageCode = "en-US"; service.SaveSettings(settings);
                var read = (WindowSettings?)typeof(FastExplorer.App).GetMethod("LoadStartupSettings", BindingFlags.Static | BindingFlags.NonPublic)!.Invoke(null, [file]);
                Assert(read != null && read.Theme == "Dark" && read.LanguageCode == "en-US", "Default NaN window positions serialized as strings must not reset startup language and theme.");
                File.WriteAllText(file, "{/*comment*/\"Theme\":\"Light\",\"Left\":\"NaN\",}");
                read = (WindowSettings?)typeof(FastExplorer.App).GetMethod("LoadStartupSettings", BindingFlags.Static | BindingFlags.NonPublic)!.Invoke(null, [file]);
                Assert(read?.Theme == "Light", "Startup and service readers must accept the same comments/trailing commas.");
            }),
            ("09 preloaded settings repair null collections", () => {
                var preloaded = JsonSerializer.Deserialize<WindowSettings>("{\"TabPaths\":null,\"LeftPaneTabPaths\":null,\"RightPaneTabPaths\":null,\"QuickAccessRecentFolderPaths\":null,\"QuickAccessFolderUsages\":null}")!;
                var settings = Service(Path.Combine(Root, "preloaded.json"), preloaded).GetSettings();
                Assert(settings.TabPaths != null && settings.LeftPaneTabPaths != null && settings.RightPaneTabPaths != null && settings.QuickAccessRecentFolderPaths != null && settings.QuickAccessFolderUsages != null, "Startup-preloaded settings must pass through the same repair as a disk load.");
            }),
            ("10 corrupt settings survive backup collision or failure", () => {
                string file = Path.Combine(Root, "corrupt.json"); const string original = "{unrecoverable-but-valuable";
                for (int i = -30; i <= 30; i++) File.WriteAllText(file + ".bak." + DateTime.Now.AddSeconds(i).ToString("yyyyMMdd_HHmmss"), "older backup");
                File.WriteAllText(file, original); var service = Service(file);
                Assert(Directory.GetFiles(Root, "corrupt.json.bak.*").Any(p => File.ReadAllText(p) == original), "A same-second backup collision must not delete the only copy of corrupted settings.");
                Assert(Directory.GetFiles(Root, "corrupt.json.bak.*").Any(p => File.ReadAllText(p) == "older backup"), "Older backups must remain untouched.");
                string locked = Path.Combine(Root, "locked.json"); File.WriteAllText(locked, original);
                using (var handle = File.Open(locked, FileMode.Open, FileAccess.Read, FileShare.Read)) {
                    var blocked = Service(locked);
                    Assert(Rejected<IOException>(() => blocked.SaveSettings(blocked.GetSettings())), "If preserving the original failed, saving defaults must be refused.");
                }
                Assert(File.ReadAllText(locked) == original, "Backup failure must leave the unread source intact.");
                service.SaveSettings(service.GetSettings()); Assert(File.Exists(file), "After successful backup, defaults can be saved safely.");
            })
        };
        int failures = 0;
        try {
            foreach (var (name, check) in audits) {
                try { check(); Console.WriteLine("PASS " + name); }
                catch (Exception ex) { failures++; Console.WriteLine("FAIL " + name + ": " + (ex.InnerException ?? ex).Message); }
            }
            Console.WriteLine($"{audits.Length - failures}/{audits.Length} audits passed; {checks} assertions; {failures} failures.");
            return failures == 0 ? 0 : 1;
        } finally {
            if (Path.GetDirectoryName(Root) != Path.TrimEndingDirectorySeparator(Path.GetTempPath())) throw new InvalidOperationException("Unexpected test root.");
            Directory.Delete(Root, true);
        }
    }
}

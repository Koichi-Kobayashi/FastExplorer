using System.IO;
using System.Diagnostics;
using FastExplorer.Helpers;
using Microsoft.Data.Sqlite;

namespace FastExplorer.Services;

/// <summary>Independent from tag data and its schema/migrations.
/// Only explicit width edits are queued; no view ever writes an entire stale snapshot.</summary>
internal sealed class FolderColumnWidthStore
{
    internal const int MaximumFolders = 10000;
    private readonly string _path;
    private readonly object _gate = new();
    private readonly Dictionary<(string Path, string Id), (double Width, long Stamp)> _pending = new();
    private readonly Timer _timer;
    private Task _tail = Task.CompletedTask;
    private long _stamp;
    internal FolderColumnWidthStore(string path)
    {
        _path = path;
        _timer = new Timer(_ => FlushAsync(), null, Timeout.Infinite, Timeout.Infinite);
    }

    internal static string? FolderKey(string? path)
    {
        if (string.IsNullOrWhiteSpace(path)) return null;
        path = Environment.ExpandEnvironmentVariables(path.Trim()).Replace('/', '\\');
        if (path.StartsWith(@"\\?\UNC\", StringComparison.OrdinalIgnoreCase)) path = @"\\" + path[8..];
        else if (path.StartsWith(@"\\?\", StringComparison.OrdinalIgnoreCase)) path = path[4..];
        if (path.StartsWith(@"\\.\", StringComparison.OrdinalIgnoreCase) || !Path.IsPathFullyQualified(path)) return null;
        var key = NavigationPathIdentity.Normalize(path);
        if (NetworkBrowserService.IsServer(key) || key.StartsWith("shell:", StringComparison.OrdinalIgnoreCase)) return null;
        return key.ToUpperInvariant(); // Same ordinal Windows identity, without filesystem IO.
    }

    internal static bool Valid(double width) => double.IsFinite(width) && width > 0 && width <= 10000;

    internal void Set(string path, string id, double width)
    {
        var key = FolderKey(path);
        if (key == null || !Valid(width) || !Models.DetailsColumnSetting.Defaults().Any(c => c.Id == id)) return;
        lock (_gate)
        {
            _stamp = Math.Max(DateTime.UtcNow.Ticks, _stamp + 1);
            _pending[(key, id)] = (width, _stamp);
            _timer.Change(500, Timeout.Infinite);
        }
    }

    internal Task FlushAsync()
    {
        lock (_gate)
        {
            _timer.Change(Timeout.Infinite, Timeout.Infinite);
            if (_pending.Count == 0) return _tail;
            var edits = _pending.ToArray();
            _pending.Clear();
            return _tail = _tail.ContinueWith(_ =>
            {
                try
                {
                    using var db = Open();
                    using var tx = db.BeginTransaction();
                    foreach (var edit in edits)
                    {
                        using var command = db.CreateCommand(); command.Transaction = tx;
                        command.CommandText = """
                            INSERT INTO folder_column_widths(folder, column_id, width, modified, accessed)
                            VALUES($folder, $id, $width, $stamp, $stamp)
                            ON CONFLICT(folder, column_id) DO UPDATE SET width=excluded.width,
                                modified=excluded.modified, accessed=MAX(accessed, excluded.accessed)
                            WHERE excluded.modified >= modified;
                            """;
                        command.Parameters.AddWithValue("$folder", edit.Key.Path);
                        command.Parameters.AddWithValue("$id", edit.Key.Id);
                        command.Parameters.AddWithValue("$width", edit.Value.Width);
                        command.Parameters.AddWithValue("$stamp", edit.Value.Stamp);
                        command.ExecuteNonQuery();
                    }
                    using var prune = db.CreateCommand(); prune.Transaction = tx;
                    prune.CommandText = $"DELETE FROM folder_column_widths WHERE folder IN (SELECT folder FROM folder_column_widths GROUP BY folder ORDER BY MAX(accessed) DESC, folder LIMIT -1 OFFSET {MaximumFolders});";
                    prune.ExecuteNonQuery();
                    tx.Commit();
                }
                catch (Exception ex) when (ex is SqliteException or IOException or UnauthorizedAccessException)
                {
                    Trace.WriteLine($"Folder column widths: {ex.Message}");
                    lock (_gate)
                    {
                        foreach (var edit in edits)
                            if (!_pending.TryGetValue(edit.Key, out var newer) || newer.Stamp < edit.Value.Stamp)
                                _pending[edit.Key] = edit.Value;
                        // Retry a transient lock/IO failure even if the user makes no further edits.
                        _timer.Change(2000, Timeout.Infinite);
                    }
                }
            }, CancellationToken.None, TaskContinuationOptions.None, TaskScheduler.Default);
        }
    }

    internal Task<Dictionary<string, double>> ReadAsync(string path)
    {
        var key = FolderKey(path);
        lock (_gate)
        {
            FlushAsync();
            var read = _tail.ContinueWith(_ =>
            {
                var widths = new Dictionary<string, double>();
                if (key == null) return widths;
                try
                {
                    if (File.Exists(_path))
                    {
                        using var db = Open();
                        using var command = db.CreateCommand();
                        command.CommandText = "SELECT column_id, width FROM folder_column_widths WHERE folder=$folder";
                        command.Parameters.AddWithValue("$folder", key);
                        using (var reader = command.ExecuteReader())
                            while (reader.Read())
                                if (reader.GetValue(0) is string id && reader.GetValue(1) is double or long)
                                {
                                    var width = reader.GetDouble(1);
                                    if (Valid(width)) widths[id] = width;
                                }
                        command.CommandText = "UPDATE folder_column_widths SET accessed=$now WHERE folder=$folder";
                        command.Parameters.AddWithValue("$now", DateTime.UtcNow.Ticks);
                        command.ExecuteNonQuery();
                    }
                }
                catch (Exception ex) when (ex is SqliteException or IOException or UnauthorizedAccessException)
                { Trace.WriteLine($"Folder column widths: {ex.Message}"); }
                lock (_gate)
                    foreach (var edit in _pending.Where(e => e.Key.Path == key)) widths[edit.Key.Id] = edit.Value.Width;
                return widths;
            }, CancellationToken.None, TaskContinuationOptions.None, TaskScheduler.Default);
            _tail = read;
            return read;
        }
    }

    private SqliteConnection Open()
    {
        Directory.CreateDirectory(Path.GetDirectoryName(_path)!);
        var db = new SqliteConnection(new SqliteConnectionStringBuilder { DataSource = _path, DefaultTimeout = 2 }.ToString());
        try
        {
            db.Open();
            using var command = db.CreateCommand();
            command.CommandText = """
                CREATE TABLE IF NOT EXISTS folder_column_widths(
                    folder TEXT NOT NULL, column_id TEXT NOT NULL, width REAL NOT NULL,
                    modified INTEGER NOT NULL, accessed INTEGER NOT NULL,
                    PRIMARY KEY(folder, column_id));
                """;
            command.ExecuteNonQuery();
            return db;
        }
        catch { db.Dispose(); throw; }
    }
}

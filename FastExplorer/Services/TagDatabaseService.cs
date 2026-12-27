using System.IO;
using FastExplorer.Data;
using Microsoft.Data.Sqlite;

namespace FastExplorer.Services;

/// <summary>SQLiteの同期的な読み書き・ロック待機を画面スレッドの外で行う。</summary>
public sealed class TagDatabaseService
{
    private readonly string _path;
    private readonly int _timeout;
    public TagDatabaseService() : this(DbInitializer.GetDbPath(), 30) { }
    internal TagDatabaseService(string path, int timeout = 30) { _path = path; _timeout = timeout; }

    private SqliteConnection Connection(SqliteOpenMode mode) => new(new SqliteConnectionStringBuilder
    {
        DataSource = _path, Mode = mode, DefaultTimeout = _timeout, ForeignKeys = true
    }.ToString());

    public Task<T> ReadAsync<T>(Func<SqliteConnection, CancellationToken, Task<T>> read, T missing,
        CancellationToken ct = default) => Task.Run(async () =>
    {
        ct.ThrowIfCancellationRequested();
        if (!File.Exists(_path)) return missing;
        await using var connection = Connection(SqliteOpenMode.ReadOnly);
        await connection.OpenAsync(ct).ConfigureAwait(false);
        return await read(connection, ct).ConfigureAwait(false);
    }, ct);

    public Task<bool> WriteAsync(Func<SqliteConnection, CancellationToken, Task> write,
        CancellationToken ct = default) => BackgroundFileWork.RunAsync(async () =>
    {
        ct.ThrowIfCancellationRequested();
        if (!File.Exists(_path)) return false;
        await using var connection = Connection(SqliteOpenMode.ReadWrite);
        await connection.OpenAsync(ct).ConfigureAwait(false);
        await write(connection, ct).ConfigureAwait(false);
        return true;
    });

    internal Task<bool> EnsureAsync(CancellationToken ct = default) => BackgroundFileWork.RunAsync(async () =>
    {
        ct.ThrowIfCancellationRequested();
        // 起動処理がファイルだけ作った段階でも、スキーマの準備完了まで待つ。
        Directory.CreateDirectory(Path.GetDirectoryName(Path.GetFullPath(_path))!);
        await using var connection = Connection(SqliteOpenMode.ReadWriteCreate);
        await connection.OpenAsync(ct).ConfigureAwait(false);
        await DbBootstrapper.EnsureDatabaseAsync(connection, "FastExplorer", "1.0.0", ct).ConfigureAwait(false);
        return true;
    });

    public async Task<bool> AssignCreatedTagAsync(string key, IEnumerable<string> targets, CancellationToken ct = default)
    {
        var paths = targets.Where(p => !string.IsNullOrWhiteSpace(p)).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
        try
        {
            bool assigned = await WriteAsync(async (conn, token) =>
            {
                await using var tx = (SqliteTransaction)await conn.BeginTransactionAsync(token);
                foreach (var path in paths) await TagAssignmentsRepository.AssignTagAsync(conn, path, key, tx, token);
                await tx.CommitAsync(token);
            }, ct);
            if (assigned) TagAssignmentsChangeNotifier.NotifyTagAssignmentsChanged(new[] { key }, paths);
            return assigned;
        }
        catch { return false; }
    }
}

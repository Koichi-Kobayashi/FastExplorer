using Microsoft.Data.Sqlite;
using System.Globalization;
using System.IO;

namespace FastExplorer.Data
{
    /// <summary>
    /// アプリ起動時に一度だけ呼ぶ入口（DBパス決定・接続）。
    /// </summary>
    public static class DbInitializer
    {
        public static string GetDbPath()
        {
            return Path.Combine(Services.SharedPersistence.DirectoryPath, "data.db");
        }

        public static async Task EnsureDatabaseAsync(CancellationToken ct = default)
        {
            var dbPath = GetDbPath();
            Directory.CreateDirectory(Path.GetDirectoryName(dbPath)!);

            await using var conn = new SqliteConnection(new SqliteConnectionStringBuilder { DataSource = dbPath }.ToString());
            await conn.OpenAsync(ct).ConfigureAwait(false);

            await DbBootstrapper.EnsureDatabaseAsync(
                conn,
                appName: "FastExplorer",
                appVersion: "1.0.0",
                ct).ConfigureAwait(false);
        }
    }

    /// <summary>
    /// DBの唯一の正：スキーマ作成／初期化／マイグレーション。
    /// </summary>
    internal static class DbBootstrapper
    {
        private const int CurrentSchemaVersion = 1;

        public static async Task EnsureDatabaseAsync(
            SqliteConnection connection,
            string appName,
            string appVersion,
            CancellationToken ct)
        {
            if (connection.State != System.Data.ConnectionState.Open)
                await connection.OpenAsync(ct).ConfigureAwait(false);

            // SQLite 推奨設定
            await ExecuteNonQueryAsync(connection, """
                PRAGMA foreign_keys = ON;
                PRAGMA journal_mode = WAL;
                PRAGMA synchronous = NORMAL;
                """, ct).ConfigureAwait(false);

            await using var tx =
                (SqliteTransaction)await connection.BeginTransactionAsync(ct).ConfigureAwait(false);

            // meta
            await ExecuteNonQueryAsync(connection, """
                CREATE TABLE IF NOT EXISTS meta (
                    key   TEXT NOT NULL PRIMARY KEY,
                    value TEXT NOT NULL
                );
                """, tx, ct).ConfigureAwait(false);

            var schemaVersion =
                await GetMetaIntAsync(connection, "schema_version", tx, ct).ConfigureAwait(false);

            if (schemaVersion is < 0 or > CurrentSchemaVersion)
                throw new InvalidDataException("Unsupported Fast Explorer database version.");
            if (schemaVersion == 0)
            {
                await CreateSchemaV1Async(connection, tx, ct).ConfigureAwait(false);

                await ExecuteNonQueryAsync(connection, """
                    INSERT OR IGNORE INTO meta(key, value) VALUES
                      ('schema_version', $ver),
                      ('created_utc',    $created),
                      ('app_name',       $app),
                      ('app_version',    $app_ver);
                    """,
                    tx, ct,
                    ("$ver", CurrentSchemaVersion),
                    ("$created", DateTime.UtcNow.ToString("O", CultureInfo.InvariantCulture)),
                    ("$app", appName),
                    ("$app_ver", appVersion)
                ).ConfigureAwait(false);

                await SeedInitialTagsAsync(connection, tx, ct).ConfigureAwait(false);
            }

            await tx.CommitAsync(ct).ConfigureAwait(false);
        }

        // ---------------------------
        // schema v1
        // ---------------------------
        private static async Task CreateSchemaV1Async(
            SqliteConnection connection,
            SqliteTransaction tx,
            CancellationToken ct)
        {
            await ExecuteNonQueryAsync(connection, """
                -- ========= tags =========

                CREATE TABLE IF NOT EXISTS tag_keys (
                    tag_key_id   INTEGER PRIMARY KEY,
                    key          TEXT    NOT NULL UNIQUE,
                    display_name TEXT    NOT NULL,
                    color        TEXT    NOT NULL,
                    sort_order   INTEGER NOT NULL,
                    is_system    INTEGER NOT NULL DEFAULT 0,
                    created_utc  TEXT    NOT NULL
                );

                CREATE TABLE IF NOT EXISTS tags (
                    tag_id     INTEGER PRIMARY KEY,
                    tag_key_id INTEGER NOT NULL,
                    owner      TEXT    NULL,
                    FOREIGN KEY (tag_key_id)
                        REFERENCES tag_keys(tag_key_id)
                        ON DELETE CASCADE
                );

                CREATE TABLE IF NOT EXISTS tag_assignments (
                    path         TEXT    NOT NULL,
                    tag_id       INTEGER NOT NULL,
                    assigned_utc TEXT    NOT NULL,
                    PRIMARY KEY (path, tag_id),
                    FOREIGN KEY (tag_id)
                        REFERENCES tags(tag_id)
                        ON DELETE CASCADE
                );

                CREATE INDEX IF NOT EXISTS ix_tags_tag_key_id
                    ON tags(tag_key_id);

                CREATE INDEX IF NOT EXISTS ix_tag_assignments_tag_id
                    ON tag_assignments(tag_id);

                CREATE INDEX IF NOT EXISTS ix_tag_assignments_path
                    ON tag_assignments(path);

                -- ========= stats / rules =========

                CREATE TABLE IF NOT EXISTS folder_stats (
                    path           TEXT    NOT NULL PRIMARY KEY,
                    open_count     INTEGER NOT NULL DEFAULT 0,
                    move_in_count  INTEGER NOT NULL DEFAULT 0,
                    move_out_count INTEGER NOT NULL DEFAULT 0,
                    last_open_utc  TEXT    NULL
                );

                CREATE TABLE IF NOT EXISTS keyword_rules (
                    keyword    TEXT    NOT NULL PRIMARY KEY,
                    tag_key_id INTEGER NOT NULL,
                    weight     INTEGER NOT NULL,
                    FOREIGN KEY (tag_key_id)
                        REFERENCES tag_keys(tag_key_id)
                        ON DELETE CASCADE
                );

                CREATE INDEX IF NOT EXISTS ix_keyword_rules_tag_key_id
                    ON keyword_rules(tag_key_id);

                CREATE TABLE IF NOT EXISTS move_penalties (
                    from_path TEXT    NOT NULL,
                    to_path   TEXT    NOT NULL,
                    penalty   INTEGER NOT NULL,
                    PRIMARY KEY (from_path, to_path)
                );
                """, tx, ct).ConfigureAwait(false);
        }

        private static async Task SeedInitialTagsAsync(
            SqliteConnection connection,
            SqliteTransaction tx,
            CancellationToken ct)
        {
            await ExecuteNonQueryAsync(connection, """
                INSERT OR IGNORE INTO tag_keys
                    (key, display_name, color, sort_order, is_system, created_utc)
                VALUES
                    ('home',      'Home',      '#3B82F6', 1, 1, CURRENT_TIMESTAMP),
                    ('hobby',     'Hobby',     '#8B5CF6', 2, 1, CURRENT_TIMESTAMP),
                    ('work',      'Work',      '#EF4444', 3, 1, CURRENT_TIMESTAMP),
                    ('photos',    'Photos',    '#EAB308', 4, 1, CURRENT_TIMESTAMP),
                    ('important', 'Important', '#22C55E', 5, 1, CURRENT_TIMESTAMP);
                """, tx, ct).ConfigureAwait(false);

            await ExecuteNonQueryAsync(connection, """
                INSERT INTO tags(tag_key_id, owner)
                SELECT k.tag_key_id, NULL
                FROM tag_keys k
                WHERE NOT EXISTS (
                    SELECT 1 FROM tags t
                    WHERE t.tag_key_id = k.tag_key_id AND t.owner IS NULL
                );
                """, tx, ct).ConfigureAwait(false);
        }

        // ---------------------------
        // helpers
        // ---------------------------
        private static async Task<int> GetMetaIntAsync(
            SqliteConnection connection,
            string key,
            SqliteTransaction tx,
            CancellationToken ct)
        {
            await using var cmd = connection.CreateCommand();
            cmd.Transaction = tx;
            cmd.CommandText = "SELECT value FROM meta WHERE key = $key LIMIT 1;";
            cmd.Parameters.AddWithValue("$key", key);

            var obj = await cmd.ExecuteScalarAsync(ct).ConfigureAwait(false);
            return obj is null ? 0 : Convert.ToInt32(obj, CultureInfo.InvariantCulture);
        }

        private static async Task ExecuteNonQueryAsync(
            SqliteConnection connection,
            string sql,
            CancellationToken ct,
            params (string name, object value)[] parameters)
        {
            await using var cmd = connection.CreateCommand();
            cmd.CommandText = sql;

            foreach (var (name, value) in parameters)
                cmd.Parameters.AddWithValue(name, value);

            await cmd.ExecuteNonQueryAsync(ct).ConfigureAwait(false);
        }

        private static async Task ExecuteNonQueryAsync(
            SqliteConnection connection,
            string sql,
            SqliteTransaction tx,
            CancellationToken ct,
            params (string name, object value)[] parameters)
        {
            await using var cmd = connection.CreateCommand();
            cmd.Transaction = tx;
            cmd.CommandText = sql;

            foreach (var (name, value) in parameters)
                cmd.Parameters.AddWithValue(name, value);

            await cmd.ExecuteNonQueryAsync(ct).ConfigureAwait(false);
        }
    }
}

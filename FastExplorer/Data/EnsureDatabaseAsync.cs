using Microsoft.Data.Sqlite;
using System;
using System.IO;
using System.Reflection;
using System.Threading.Tasks;

namespace FastExplorer.Data;

public static class DbInitializer
{
    private const int ExpectedSchemaVersion = 1;

    public static async Task EnsureDatabaseAsync()
    {
        var dbPath = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "FastExplorer",
            "data.db");

        Directory.CreateDirectory(Path.GetDirectoryName(dbPath)!);

        var isNewDb = !File.Exists(dbPath);

        await using var conn = new SqliteConnection($"Data Source={dbPath}");
        await conn.OpenAsync();

        await CreateBaseSchemaAsync(conn);

        var schemaVersion = await GetMetaIntAsync(conn, "schema_version", defaultValue: 0);

        // 新規 or 旧DB（metaが空/無い/未初期化）→ 初期化
        if (isNewDb || schemaVersion == 0)
        {
            await InitializeMetaAsync(conn, appName: "FastExplorer", appVersion: "1.0.0");
            schemaVersion = ExpectedSchemaVersion;
        }

        // created_utc が無い既存DBの救済（FKのため meta_keys の key は必ず存在）
        await EnsureCreatedUtcAsync(conn);

        // 将来用：スキーマ更新
        if (schemaVersion < ExpectedSchemaVersion)
        {
            await MigrateAsync(conn, schemaVersion, ExpectedSchemaVersion);
        }
    }

    // ==================================================
    // Schema (DDL) - meta/meta_keys + app tables
    // ==================================================
    private static async Task CreateBaseSchemaAsync(SqliteConnection conn)
    {
        var sql = """"
        PRAGMA foreign_keys = ON;

        -- -------------------------
        -- meta_keys (dictionary)
        -- -------------------------
        CREATE TABLE IF NOT EXISTS meta_keys (
          key         TEXT PRIMARY KEY,
          description TEXT NOT NULL
        );

        INSERT OR IGNORE INTO meta_keys(key, description) VALUES
        ('schema_version','DBスキーマのバージョン（マイグレーション判定に使用）'),
        ('created_utc','DBファイル初回作成日時（UTC / Unix秒）'),
        ('app_name','このDBを作成したアプリ名'),
        ('app_version','DB作成時点のアプリバージョン'),
        ('app_build_utc','DB作成時点のアプリのビルド日時（UTC / Unix秒）');

        -- -------------------------
        -- meta (values)
        -- -------------------------
        CREATE TABLE IF NOT EXISTS meta (
          key   TEXT PRIMARY KEY,
          value TEXT NOT NULL,
          CONSTRAINT FK_meta_meta_keys_key
            FOREIGN KEY (key) REFERENCES meta_keys(key)
        );

        -- -------------------------
        -- files
        -- -------------------------
        CREATE TABLE IF NOT EXISTS files (
            id              INTEGER PRIMARY KEY,
            volume_serial   INTEGER NOT NULL,
            file_id         BLOB    NOT NULL,
            current_path    TEXT    NOT NULL,
            size_bytes      INTEGER NOT NULL,
            last_write_utc  INTEGER NOT NULL,
            created_utc     INTEGER NOT NULL,
            ext             TEXT    NOT NULL,
            display_name    TEXT,
            is_deleted      INTEGER NOT NULL DEFAULT 0,
            last_seen_utc   INTEGER NOT NULL
        );

        CREATE UNIQUE INDEX IF NOT EXISTS UX_files_identity
        ON files(volume_serial, file_id);

        CREATE UNIQUE INDEX IF NOT EXISTS UX_files_current_path
        ON files(current_path);

        CREATE INDEX IF NOT EXISTS IX_files_ext_last_write_utc
        ON files(ext, last_write_utc DESC);

        CREATE INDEX IF NOT EXISTS IX_files_last_seen_utc
        ON files(last_seen_utc DESC);

        -- -------------------------
        -- file_paths
        -- -------------------------
        CREATE TABLE IF NOT EXISTS file_paths (
            id              INTEGER PRIMARY KEY,
            file_row_id     INTEGER NOT NULL,
            path            TEXT    NOT NULL,
            first_seen_utc  INTEGER NOT NULL,
            last_seen_utc   INTEGER NOT NULL,
            reason          TEXT,
            CONSTRAINT FK_file_paths_files_file_row_id
                FOREIGN KEY(file_row_id) REFERENCES files(id) ON DELETE CASCADE
        );

        CREATE UNIQUE INDEX IF NOT EXISTS UX_file_paths_file_row_id_path
        ON file_paths(file_row_id, path);

        CREATE INDEX IF NOT EXISTS IX_file_paths_path
        ON file_paths(path);

        -- -------------------------
        -- tags
        -- -------------------------
        CREATE TABLE IF NOT EXISTS tags (
            id          INTEGER PRIMARY KEY,
            name        TEXT    NOT NULL UNIQUE,
            color       TEXT,
            sort_order  INTEGER NOT NULL DEFAULT 0,
            is_fixed    INTEGER NOT NULL DEFAULT 1,
            is_hidden   INTEGER NOT NULL DEFAULT 0
        );

        CREATE INDEX IF NOT EXISTS IX_tags_is_fixed_sort_order_name
        ON tags(is_fixed DESC, sort_order, name);

        INSERT OR IGNORE INTO tags (name, color, sort_order, is_fixed, is_hidden) VALUES
        ('Home',      '#3B82F6', 10, 1, 0),
        ('Hobby',     '#8B5CF6', 20, 1, 0),
        ('Work',      '#EF4444', 30, 1, 0),
        ('Photos',    '#FACC15', 40, 1, 0),
        ('Important', '#22C55E', 50, 1, 0);

        -- -------------------------
        -- file_tags
        -- -------------------------
        CREATE TABLE IF NOT EXISTS file_tags (
            file_row_id  INTEGER NOT NULL,
            tag_id       INTEGER NOT NULL,
            assigned_utc INTEGER NOT NULL,
            source       TEXT,
            CONSTRAINT PK_file_tags
                PRIMARY KEY (file_row_id, tag_id),
            CONSTRAINT FK_file_tags_files_file_row_id
                FOREIGN KEY(file_row_id) REFERENCES files(id) ON DELETE CASCADE,
            CONSTRAINT FK_file_tags_tags_tag_id
                FOREIGN KEY(tag_id) REFERENCES tags(id) ON DELETE CASCADE
        );

        CREATE INDEX IF NOT EXISTS IX_file_tags_tag_id_assigned_utc
        ON file_tags(tag_id, assigned_utc DESC);

        -- -------------------------
        -- folder_stats
        -- -------------------------
        CREATE TABLE IF NOT EXISTS folder_stats (
            id              INTEGER PRIMARY KEY,
            folder_path     TEXT    NOT NULL,
            ext             TEXT    NOT NULL,
            save_count_90d  INTEGER NOT NULL DEFAULT 0,
            save_count_30d  INTEGER NOT NULL DEFAULT 0,
            last_saved_utc  INTEGER NOT NULL DEFAULT 0
        );

        CREATE UNIQUE INDEX IF NOT EXISTS UX_folder_stats_folder_path_ext
        ON folder_stats(folder_path, ext);

        -- -------------------------
        -- keyword_rules
        -- -------------------------
        CREATE TABLE IF NOT EXISTS keyword_rules (
            id           INTEGER PRIMARY KEY,
            keyword      TEXT    NOT NULL,
            target_type  TEXT    NOT NULL,
            target_value TEXT    NOT NULL,
            weight       INTEGER NOT NULL DEFAULT 20,
            is_enabled   INTEGER NOT NULL DEFAULT 1
        );

        CREATE INDEX IF NOT EXISTS IX_keyword_rules_is_enabled_keyword
        ON keyword_rules(is_enabled, keyword);

        -- -------------------------
        -- recommendation_logs
        -- -------------------------
        CREATE TABLE IF NOT EXISTS recommendation_logs (
            id               INTEGER PRIMARY KEY,
            file_row_id      INTEGER NOT NULL,
            recommended_utc  INTEGER NOT NULL,
            candidates_json  TEXT    NOT NULL,
            chosen_folder    TEXT,
            chosen_via       TEXT,
            CONSTRAINT FK_recommendation_logs_files_file_row_id
                FOREIGN KEY(file_row_id) REFERENCES files(id) ON DELETE CASCADE
        );

        CREATE INDEX IF NOT EXISTS IX_recommendation_logs_file_row_id_recommended_utc
        ON recommendation_logs(file_row_id, recommended_utc DESC);

        -- -------------------------
        -- move_penalties
        -- -------------------------
        CREATE TABLE IF NOT EXISTS move_penalties (
            id               INTEGER PRIMARY KEY,
            from_folder      TEXT    NOT NULL,
            to_folder        TEXT    NOT NULL,
            ext              TEXT    NOT NULL,
            moved_count_90d  INTEGER NOT NULL DEFAULT 0,
            last_moved_utc   INTEGER NOT NULL DEFAULT 0
        );

        CREATE UNIQUE INDEX IF NOT EXISTS UX_move_penalties_from_to_ext
        ON move_penalties(from_folder, to_folder, ext);
        """";

        await using var cmd = conn.CreateCommand();
        cmd.CommandText = sql;
        await cmd.ExecuteNonQueryAsync();
    }

    // ==================================================
    // meta accessors
    // ==================================================
    private static async Task<int> GetMetaIntAsync(SqliteConnection conn, string key, int defaultValue)
    {
        var s = await GetMetaStringAsync(conn, key);
        return s == null ? defaultValue : int.Parse(s);
    }

    private static async Task<string?> GetMetaStringAsync(SqliteConnection conn, string key)
    {
        await using var cmd = conn.CreateCommand();
        cmd.CommandText = "SELECT value FROM meta WHERE key = $key;";
        cmd.Parameters.AddWithValue("$key", key);
        var v = await cmd.ExecuteScalarAsync();
        return v?.ToString();
    }

    private static async Task InsertMetaIfMissingAsync(SqliteConnection conn, string key, string value)
    {
        // FKのため、meta_keys に key が存在している必要がある（DDLで初期投入済み）
        await using var cmd = conn.CreateCommand();
        cmd.CommandText = """
            INSERT OR IGNORE INTO meta(key, value)
            VALUES ($key, $value);
            """;
        cmd.Parameters.AddWithValue("$key", key);
        cmd.Parameters.AddWithValue("$value", value);
        await cmd.ExecuteNonQueryAsync();
    }

    // ==================================================
    // meta initialization / rescue
    // ==================================================
    private static async Task InitializeMetaAsync(SqliteConnection conn, string appName, string appVersion)
    {
        var nowUtc = DateTimeOffset.UtcNow.ToUnixTimeSeconds();

        // 「ビルド日時」扱い：exe/ dll の最終更新時刻（UTC）
        var buildUtc = File.GetLastWriteTimeUtc(Assembly.GetExecutingAssembly().Location);
        var buildUnix = new DateTimeOffset(buildUtc).ToUnixTimeSeconds();

        await InsertMetaIfMissingAsync(conn, "schema_version", ExpectedSchemaVersion.ToString());
        await InsertMetaIfMissingAsync(conn, "created_utc", nowUtc.ToString());
        await InsertMetaIfMissingAsync(conn, "app_name", appName);
        await InsertMetaIfMissingAsync(conn, "app_version", appVersion);
        await InsertMetaIfMissingAsync(conn, "app_build_utc", buildUnix.ToString());
    }

    private static async Task EnsureCreatedUtcAsync(SqliteConnection conn)
    {
        var created = await GetMetaStringAsync(conn, "created_utc");
        if (string.IsNullOrWhiteSpace(created))
        {
            var nowUtc = DateTimeOffset.UtcNow.ToUnixTimeSeconds();
            await InsertMetaIfMissingAsync(conn, "created_utc", nowUtc.ToString());
        }
    }

    // ==================================================
    // migration
    // ==================================================
    private static async Task MigrateAsync(SqliteConnection conn, int fromVersion, int toVersion)
    {
        // 将来：ここに v1→v2 などを追加
        // if (fromVersion < 2) { ... }

        await using var cmd = conn.CreateCommand();
        cmd.CommandText = """
            UPDATE meta
            SET value = $ver
            WHERE key = 'schema_version';
            """;
        cmd.Parameters.AddWithValue("$ver", toVersion.ToString());
        await cmd.ExecuteNonQueryAsync();
    }
}

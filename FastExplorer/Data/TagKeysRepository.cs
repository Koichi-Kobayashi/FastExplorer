using Microsoft.Data.Sqlite;

using FastExplorer.Helpers.Converter;

namespace FastExplorer.Data
{
    /// <summary>
    /// タグキー（tag_keys）のリポジトリ
    /// </summary>
    public static class TagKeysRepository
    {
        /// <summary>
        /// すべてのタグキーを取得します（表示用：key, display_name, color, sort_order）。
        /// </summary>
        public static async Task<IReadOnlyList<TagKeyDto>> GetAllTagKeysAsync(
            SqliteConnection conn,
            SqliteTransaction? tx = null,
            CancellationToken ct = default)
        {
            if (conn is null) throw new ArgumentNullException(nameof(conn));
            if (conn.State != System.Data.ConnectionState.Open)
                await conn.OpenAsync(ct).ConfigureAwait(false);

            await using var cmd = conn.CreateCommand();
            cmd.Transaction = tx;
            cmd.CommandText = """
                SELECT
                  key,
                  display_name,
                  color,
                  sort_order
                FROM tag_keys
                ORDER BY sort_order, display_name;
                """;

            var list = new List<TagKeyDto>();
            await using var reader = await cmd.ExecuteReaderAsync(ct).ConfigureAwait(false);
            while (await reader.ReadAsync(ct).ConfigureAwait(false))
            {
                list.Add(new TagKeyDto(
                    key: reader.GetString(0),
                    displayName: reader.GetString(1),
                    color: reader.GetString(2),
                    sortOrder: reader.GetInt32(3)
                ));
            }
            return list;
        }

        /// <summary>
        /// すべてのタグキーを取得します（is_systemを含む）。
        /// </summary>
        public static async Task<IReadOnlyList<TagKeyWithSystemDto>> GetAllTagKeysWithSystemAsync(
            SqliteConnection conn,
            SqliteTransaction? tx = null,
            CancellationToken ct = default)
        {
            if (conn is null) throw new ArgumentNullException(nameof(conn));
            if (conn.State != System.Data.ConnectionState.Open)
                await conn.OpenAsync(ct).ConfigureAwait(false);

            await using var cmd = conn.CreateCommand();
            cmd.Transaction = tx;
            cmd.CommandText = """
            SELECT
              key,
              display_name,
              color,
              sort_order,
              is_system
            FROM tag_keys
            ORDER BY sort_order, display_name;
            """;

            var list = new List<TagKeyWithSystemDto>();
            await using var reader = await cmd.ExecuteReaderAsync(ct).ConfigureAwait(false);
            while (await reader.ReadAsync(ct).ConfigureAwait(false))
            {
                list.Add(new TagKeyWithSystemDto(
                    key: reader.GetString(0),
                    displayName: reader.GetString(1),
                    color: reader.GetString(2),
                    sortOrder: reader.GetInt32(3),
                    isSystem: reader.GetInt32(4) != 0
                ));
            }
            return list;
        }

        /// <summary>
        /// タグキーを作成します。
        /// </summary>
        public static async Task<string> CreateTagKeyAsync(
            SqliteConnection conn,
            string displayName,
            string color,
            int sortOrder,
            SqliteTransaction? tx = null,
            CancellationToken ct = default)
        {
            if (conn is null) throw new ArgumentNullException(nameof(conn));
            if (string.IsNullOrWhiteSpace(displayName)) throw new ArgumentException("displayName is required.", nameof(displayName));
            if (string.IsNullOrWhiteSpace(color)) throw new ArgumentException("color is required.", nameof(color));
            if (!FastColorConverter.TryParseHexColor(color, out _)) throw new ArgumentException("Invalid tag color.", nameof(color));

            if (conn.State != System.Data.ConnectionState.Open)
                await conn.OpenAsync(ct).ConfigureAwait(false);

            await using var ownedTx = tx is null
                ? (SqliteTransaction)await conn.BeginTransactionAsync(ct).ConfigureAwait(false) : null;
            tx ??= ownedTx;

            // keyを生成（display_nameから生成、重複チェック）
            var baseKey = displayName.ToLowerInvariant().Replace(" ", "_").Replace("-", "_");
            var key = baseKey;
            int counter = 1;

            while (await TagKeyExistsAsync(conn, key, tx, ct).ConfigureAwait(false))
            {
                key = $"{baseKey}_{counter}";
                counter++;
            }

            await using var cmd = conn.CreateCommand();
            cmd.Transaction = tx;
            cmd.CommandText = """
            INSERT INTO tag_keys (key, display_name, color, sort_order, is_system, created_utc)
            VALUES ($key, $displayName, $color, $sortOrder, 0, CURRENT_TIMESTAMP);
            """;
            cmd.Parameters.AddWithValue("$key", key);
            cmd.Parameters.AddWithValue("$displayName", displayName);
            cmd.Parameters.AddWithValue("$color", color);
            cmd.Parameters.AddWithValue("$sortOrder", sortOrder);

            await cmd.ExecuteNonQueryAsync(ct).ConfigureAwait(false);

            // 共通タグ（owner=NULL）を作成
            await using var cmd2 = conn.CreateCommand();
            cmd2.Transaction = tx;
            cmd2.CommandText = """
            INSERT INTO tags (tag_key_id, owner)
            SELECT tag_key_id, NULL
            FROM tag_keys
            WHERE key = $key;
            """;
            cmd2.Parameters.AddWithValue("$key", key);
            await cmd2.ExecuteNonQueryAsync(ct).ConfigureAwait(false);

            if (ownedTx != null)
                await ownedTx.CommitAsync(ct).ConfigureAwait(false);

            return key;
        }

        /// <summary>
        /// タグキーを更新します。
        /// </summary>
        public static async Task UpdateTagKeyAsync(
            SqliteConnection conn,
            string key,
            string displayName,
            string color,
            int sortOrder,
            SqliteTransaction? tx = null,
            CancellationToken ct = default)
        {
            if (conn is null) throw new ArgumentNullException(nameof(conn));
            if (string.IsNullOrWhiteSpace(key)) throw new ArgumentException("key is required.", nameof(key));
            if (string.IsNullOrWhiteSpace(displayName)) throw new ArgumentException("displayName is required.", nameof(displayName));
            if (string.IsNullOrWhiteSpace(color)) throw new ArgumentException("color is required.", nameof(color));
            if (!FastColorConverter.TryParseHexColor(color, out _)) throw new ArgumentException("Invalid tag color.", nameof(color));

            if (conn.State != System.Data.ConnectionState.Open)
                await conn.OpenAsync(ct).ConfigureAwait(false);

            // システムタグかチェック
            var isSystem = await IsSystemTagAsync(conn, key, tx, ct).ConfigureAwait(false);
            if (isSystem)
            {
                throw new InvalidOperationException("システムタグは編集できません。");
            }

            await using var cmd = conn.CreateCommand();
            cmd.Transaction = tx;
            cmd.CommandText = """
            UPDATE tag_keys
            SET display_name = $displayName,
                color = $color,
                sort_order = $sortOrder
            WHERE key = $key;
            """;
            cmd.Parameters.AddWithValue("$key", key);
            cmd.Parameters.AddWithValue("$displayName", displayName);
            cmd.Parameters.AddWithValue("$color", color);
            cmd.Parameters.AddWithValue("$sortOrder", sortOrder);

            if (await cmd.ExecuteNonQueryAsync(ct).ConfigureAwait(false) == 0)
                throw new InvalidOperationException("対象のタグは削除されています。タグ一覧を更新してください。");
        }

        /// <summary>
        /// タグキーを削除します。
        /// </summary>
        public static async Task DeleteTagKeyAsync(
            SqliteConnection conn,
            string key,
            SqliteTransaction? tx = null,
            CancellationToken ct = default)
        {
            if (conn is null) throw new ArgumentNullException(nameof(conn));
            if (string.IsNullOrWhiteSpace(key)) throw new ArgumentException("key is required.", nameof(key));

            if (conn.State != System.Data.ConnectionState.Open)
                await conn.OpenAsync(ct).ConfigureAwait(false);

            await using var ownedTx = tx is null
                ? (SqliteTransaction)await conn.BeginTransactionAsync(ct).ConfigureAwait(false) : null;
            tx ??= ownedTx;

            // システムタグかチェック
            var isSystem = await IsSystemTagAsync(conn, key, tx, ct).ConfigureAwait(false);
            if (isSystem)
            {
                throw new InvalidOperationException("システムタグは削除できません。");
            }

            // パスに設定されているかチェック
            var hasAssignments = await HasTagAssignmentsAsync(conn, key, tx, ct).ConfigureAwait(false);
            if (hasAssignments)
            {
                throw new InvalidOperationException("このタグはパスに設定されているため削除できません。");
            }

            await using var cmd = conn.CreateCommand();
            cmd.Transaction = tx;
            // Foreign-key enforcement is per connection and may be disabled by the caller.
            cmd.CommandText = """
                DELETE FROM keyword_rules WHERE tag_key_id = (SELECT tag_key_id FROM tag_keys WHERE key = $key);
                DELETE FROM tags WHERE tag_key_id = (SELECT tag_key_id FROM tag_keys WHERE key = $key);
                DELETE FROM tag_keys WHERE key = $key;
                """;
            cmd.Parameters.AddWithValue("$key", key);

            await cmd.ExecuteNonQueryAsync(ct).ConfigureAwait(false);
            if (ownedTx != null)
                await ownedTx.CommitAsync(ct).ConfigureAwait(false);
        }

        /// <summary>
        /// タグキーが存在するかチェックします。
        /// </summary>
        private static async Task<bool> TagKeyExistsAsync(
            SqliteConnection conn,
            string key,
            SqliteTransaction? tx,
            CancellationToken ct)
        {
            await using var cmd = conn.CreateCommand();
            cmd.Transaction = tx;
            cmd.CommandText = "SELECT 1 FROM tag_keys WHERE key = $key LIMIT 1;";
            cmd.Parameters.AddWithValue("$key", key);
            var obj = await cmd.ExecuteScalarAsync(ct).ConfigureAwait(false);
            return obj is not null;
        }

        /// <summary>
        /// システムタグかどうかをチェックします。
        /// </summary>
        private static async Task<bool> IsSystemTagAsync(
            SqliteConnection conn,
            string key,
            SqliteTransaction? tx,
            CancellationToken ct)
        {
            await using var cmd = conn.CreateCommand();
            cmd.Transaction = tx;
            cmd.CommandText = "SELECT is_system FROM tag_keys WHERE key = $key LIMIT 1;";
            cmd.Parameters.AddWithValue("$key", key);
            var obj = await cmd.ExecuteScalarAsync(ct).ConfigureAwait(false);
            return obj is not null && Convert.ToInt32(obj) != 0;
        }

        /// <summary>
        /// タグがパスに設定されているかチェックします。
        /// </summary>
        private static async Task<bool> HasTagAssignmentsAsync(
            SqliteConnection conn,
            string key,
            SqliteTransaction? tx,
            CancellationToken ct)
        {
            await using var cmd = conn.CreateCommand();
            cmd.Transaction = tx;
            cmd.CommandText = """
            SELECT 1
            FROM tag_assignments a
            JOIN tags t ON t.tag_id = a.tag_id
            JOIN tag_keys k ON k.tag_key_id = t.tag_key_id
            WHERE k.key = $key
            LIMIT 1;
            """;
            cmd.Parameters.AddWithValue("$key", key);
            var obj = await cmd.ExecuteScalarAsync(ct).ConfigureAwait(false);
            return obj is not null;
        }

        /// <summary>
        /// タグがパスに設定されているかチェックします（公開メソッド）。
        /// </summary>
        public static async Task<bool> CheckTagHasAssignmentsAsync(
            SqliteConnection conn,
            string key,
            SqliteTransaction? tx = null,
            CancellationToken ct = default)
        {
            if (conn is null) throw new ArgumentNullException(nameof(conn));
            if (string.IsNullOrWhiteSpace(key)) throw new ArgumentException("key is required.", nameof(key));

            if (conn.State != System.Data.ConnectionState.Open)
                await conn.OpenAsync(ct).ConfigureAwait(false);

            return await HasTagAssignmentsAsync(conn, key, tx, ct).ConfigureAwait(false);
        }
    }

    /// <summary>
    /// タグキーのDTO（is_systemを含む）
    /// </summary>
    public sealed record TagKeyWithSystemDto(
        string key,
        string displayName,
        string color,
        int sortOrder,
        bool isSystem
    );

    /// <summary>
    /// タグキーのDTO
    /// </summary>
    public sealed record TagKeyDto(
        string key,
        string displayName,
        string color,
        int sortOrder
    );
}

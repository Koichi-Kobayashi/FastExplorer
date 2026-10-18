using Microsoft.Data.Sqlite;
using System.IO;

namespace FastExplorer.Data
{
    public static class TagAssignmentsRepository
    {
        /// <summary>
        /// 指定パスにタグを付与する（owner=NULL の共通タグ）。
        /// 既に付いている場合は何もしない（INSERT OR IGNORE）。
        /// 
        /// 使い方
        /// await using var conn = new SqliteConnection($"Data Source={DbInitializer.GetDbPath()}");
        /// await conn.OpenAsync(ct);
        /// 
        /// await using var tx = (SqliteTransaction) await conn.BeginTransactionAsync(ct);
        ///
        /// await TagAssignmentsRepository.AssignTagAsync(conn, @"C:\A\B.txt", "important", tx, ct);
        /// await TagAssignmentsRepository.AssignTagAsync(conn, @"C:\A\C.txt", "important", tx, ct);
        /// 
        /// await tx.CommitAsync(ct);
        /// </summary>
        public static async Task AssignTagAsync(
            SqliteConnection conn,
            string path,
            string tagKey,                 // tag_keys.key 例: "important"
            SqliteTransaction? tx = null,
            CancellationToken ct = default)
        {
            if (string.IsNullOrWhiteSpace(path)) throw new ArgumentException("path is required.", nameof(path));
            if (string.IsNullOrWhiteSpace(tagKey)) throw new ArgumentException("tagKey is required.", nameof(tagKey));

            await TagPathIdentity.PrepareAsync(conn, ct).ConfigureAwait(false);

            await using var cmd = conn.CreateCommand();
            cmd.Transaction = tx;

            cmd.CommandText = """
                INSERT OR IGNORE INTO tag_assignments(path, tag_id, assigned_utc)
                SELECT
                  $path,
                  t.tag_id,
                  CURRENT_TIMESTAMP
                FROM tags t
                JOIN tag_keys k ON k.tag_key_id = t.tag_key_id
                WHERE k.key = $tagKey COLLATE ORDINAL_NOCASE
                  AND t.owner IS NULL
                  AND NOT EXISTS (
                    SELECT 1 FROM tag_assignments a
                    WHERE a.tag_id = t.tag_id AND a.path = $path COLLATE WINDOWS_PATH
                  );
                """;

            cmd.Parameters.AddWithValue("$path", path);
            cmd.Parameters.AddWithValue("$tagKey", tagKey);

            var affected = await cmd.ExecuteNonQueryAsync(ct).ConfigureAwait(false);

            // A menu can outlive the tag it displays. Existing assignments are a no-op,
            // but a missing key/shared tag must not be reported as successful assignment.
            if (affected == 0 && !await HasTagAsync(conn, path, tagKey, tx, ct).ConfigureAwait(false))
                throw new InvalidOperationException($"Tag no longer exists: {tagKey}");
        }

        /// <summary>
        /// 指定パスからタグを解除する（owner=NULL の共通タグ）。
        /// 付いていない場合は何もしない。
        /// </summary>
        public static async Task UnassignTagAsync(
            SqliteConnection conn,
            string path,
            string tagKey,
            SqliteTransaction? tx = null,
            CancellationToken ct = default)
        {
            if (string.IsNullOrWhiteSpace(path)) throw new ArgumentException("path is required.", nameof(path));
            if (string.IsNullOrWhiteSpace(tagKey)) throw new ArgumentException("tagKey is required.", nameof(tagKey));

            await TagPathIdentity.PrepareAsync(conn, ct).ConfigureAwait(false);

            await using var cmd = conn.CreateCommand();
            cmd.Transaction = tx;

            cmd.CommandText = """
                DELETE FROM tag_assignments
                WHERE path = $path COLLATE WINDOWS_PATH
                  AND tag_id = (
                    SELECT t.tag_id
                    FROM tags t
                    JOIN tag_keys k ON k.tag_key_id = t.tag_key_id
                    WHERE k.key = $tagKey COLLATE ORDINAL_NOCASE
                      AND t.owner IS NULL
                    LIMIT 1
                  );
                """;

            cmd.Parameters.AddWithValue("$path", path);
            cmd.Parameters.AddWithValue("$tagKey", tagKey);

            await cmd.ExecuteNonQueryAsync(ct).ConfigureAwait(false);
        }

        /// <summary>
        /// 指定パスに付いているタグ一覧を返す（表示用：display_name/color/sort_order）。
        /// </summary>
        public static async Task<IReadOnlyList<TagDto>> GetTagsForPathAsync(
            SqliteConnection conn,
            string path,
            SqliteTransaction? tx = null,
            CancellationToken ct = default)
        {
            if (string.IsNullOrWhiteSpace(path)) throw new ArgumentException("path is required.", nameof(path));

            await TagPathIdentity.PrepareAsync(conn, ct).ConfigureAwait(false);

            await using var cmd = conn.CreateCommand();
            cmd.Transaction = tx;

            cmd.CommandText = """
                SELECT
                  k.key,
                  k.display_name,
                  k.color,
                  k.sort_order,
                  a.assigned_utc
                FROM tag_assignments a
                JOIN tags t      ON t.tag_id = a.tag_id
                JOIN tag_keys k  ON k.tag_key_id = t.tag_key_id
                WHERE a.path = $path COLLATE WINDOWS_PATH
                  AND t.owner IS NULL
                ORDER BY k.sort_order, k.display_name;
                """;

            cmd.Parameters.AddWithValue("$path", path);

            var list = new List<TagDto>();
            await using var reader = await cmd.ExecuteReaderAsync(ct).ConfigureAwait(false);
            while (await reader.ReadAsync(ct).ConfigureAwait(false))
            {
                list.Add(new TagDto(
                    key: reader.GetString(0),
                    displayName: reader.GetString(1),
                    color: reader.GetString(2),
                    sortOrder: reader.GetInt32(3),
                    assignedUtc: reader.GetString(4)
                ));
            }
            return list;
        }

        /// <summary>
        /// 指定パスに特定タグが付いているかを返す。
        /// </summary>
        public static async Task<bool> HasTagAsync(
            SqliteConnection conn,
            string path,
            string tagKey,
            SqliteTransaction? tx = null,
            CancellationToken ct = default)
        {
            if (string.IsNullOrWhiteSpace(path)) throw new ArgumentException("path is required.", nameof(path));
            if (string.IsNullOrWhiteSpace(tagKey)) throw new ArgumentException("tagKey is required.", nameof(tagKey));

            await TagPathIdentity.PrepareAsync(conn, ct).ConfigureAwait(false);

            await using var cmd = conn.CreateCommand();
            cmd.Transaction = tx;

            cmd.CommandText = """
                SELECT 1
                FROM tag_assignments a
                JOIN tags t     ON t.tag_id = a.tag_id
                JOIN tag_keys k ON k.tag_key_id = t.tag_key_id
                WHERE a.path = $path COLLATE WINDOWS_PATH
                  AND k.key = $tagKey COLLATE ORDINAL_NOCASE
                  AND t.owner IS NULL
                LIMIT 1;
                """;

            cmd.Parameters.AddWithValue("$path", path);
            cmd.Parameters.AddWithValue("$tagKey", tagKey);

            var obj = await cmd.ExecuteScalarAsync(ct).ConfigureAwait(false);
            return obj is not null;
        }

        /// <summary>
        /// 指定パスのタグを全解除する（例：右クリック「タグをクリア」用）。
        /// </summary>
        public static async Task ClearTagsAsync(
            SqliteConnection conn,
            string path,
            SqliteTransaction? tx = null,
            CancellationToken ct = default)
        {
            if (string.IsNullOrWhiteSpace(path)) throw new ArgumentException("path is required.", nameof(path));

            await TagPathIdentity.PrepareAsync(conn, ct).ConfigureAwait(false);

            await using var cmd = conn.CreateCommand();
            cmd.Transaction = tx;
            cmd.CommandText = """
                DELETE FROM tag_assignments
                WHERE path = $path COLLATE WINDOWS_PATH
                  AND tag_id IN (SELECT tag_id FROM tags WHERE owner IS NULL);
                """;
            cmd.Parameters.AddWithValue("$path", path);
            await cmd.ExecuteNonQueryAsync(ct).ConfigureAwait(false);
        }

        /// <summary>
        /// パスの変更（リネーム/移動）を tag_assignments に反映します。
        /// - ファイルの場合は oldPath のみ更新
        /// - フォルダーの場合は oldPath 配下もまとめて更新（prefix 置換）
        /// </summary>
        public static async Task UpdatePathAsync(
            SqliteConnection conn,
            string oldPath,
            string newPath,
            SqliteTransaction? tx = null,
            CancellationToken ct = default)
        {
            if (conn is null) throw new ArgumentNullException(nameof(conn));
            if (string.IsNullOrWhiteSpace(oldPath)) throw new ArgumentException("oldPath is required.", nameof(oldPath));
            if (string.IsNullOrWhiteSpace(newPath)) throw new ArgumentException("newPath is required.", nameof(newPath));
            await TagPathIdentity.PrepareAsync(conn, ct).ConfigureAwait(false);

            oldPath = oldPath.Trim().Trim('"');
            newPath = newPath.Trim().Trim('"');

            // フォルダー配下置換用に末尾セパレータを正規化（ルートでも壊れない）
            var oldPrefix = Path.TrimEndingDirectorySeparator(oldPath);
            var newPrefix = Path.TrimEndingDirectorySeparator(newPath);
            var oldChildren = Path.EndsInDirectorySeparator(oldPrefix) ? oldPrefix : oldPrefix + Path.DirectorySeparatorChar;
            var newChildren = Path.EndsInDirectorySeparator(newPrefix) ? newPrefix : newPrefix + Path.DirectorySeparatorChar;

            await using var ownedTx = tx is null
                ? (SqliteTransaction)await conn.BeginTransactionAsync(ct).ConfigureAwait(false) : null;
            tx ??= ownedTx;

            await using var cmd = conn.CreateCommand();
            cmd.Transaction = tx;
            // Snapshot before deleting, so case-only renames and overlapping spellings
            // preserve the original rows. Merge destination identity using Windows rules.
            cmd.CommandText = """
                CREATE TEMP TABLE IF NOT EXISTS temp_tag_path_changes (
                    old_path TEXT NOT NULL, new_path TEXT NOT NULL, tag_id INTEGER NOT NULL, assigned_utc TEXT NOT NULL,
                    PRIMARY KEY (old_path, tag_id)
                );
                DELETE FROM temp_tag_path_changes;
                INSERT INTO temp_tag_path_changes
                SELECT path, CASE WHEN path = $oldPrefix COLLATE WINDOWS_PATH THEN $newPrefix
                    ELSE $newChildren || SUBSTR(path, LENGTH($oldChildren) + 1) END, tag_id, assigned_utc
                FROM tag_assignments
                WHERE path = $oldPrefix COLLATE WINDOWS_PATH
                   OR SUBSTR(path, 1, LENGTH($oldChildren)) = $oldChildren COLLATE WINDOWS_PATH;
                DELETE FROM tag_assignments
                WHERE EXISTS (SELECT 1 FROM temp_tag_path_changes c
                    WHERE c.old_path = tag_assignments.path AND c.tag_id = tag_assignments.tag_id);
                INSERT INTO tag_assignments(path, tag_id, assigned_utc)
                SELECT new_path, tag_id, MIN(assigned_utc) FROM temp_tag_path_changes c
                WHERE NOT EXISTS (SELECT 1 FROM tag_assignments a
                    WHERE a.path = c.new_path COLLATE WINDOWS_PATH AND a.tag_id = c.tag_id)
                GROUP BY new_path COLLATE WINDOWS_PATH, tag_id;
                DROP TABLE temp_tag_path_changes;
                """;
            cmd.Parameters.AddWithValue("$oldPrefix", oldPrefix);
            cmd.Parameters.AddWithValue("$newPrefix", newPrefix);
            cmd.Parameters.AddWithValue("$oldChildren", oldChildren);
            cmd.Parameters.AddWithValue("$newChildren", newChildren);

            await cmd.ExecuteNonQueryAsync(ct).ConfigureAwait(false);
            if (ownedTx != null)
                await ownedTx.CommitAsync(ct).ConfigureAwait(false);
        }

        /// <summary>
        /// 指定パスに付与されているタグセットを「同期」する。
        /// - desiredTagKeys（tag_keys.key）の集合を正とし、差分のみ INSERT/DELETE する
        /// - owner IS NULL（共通タグ）のみ対象
        /// - tx が null の場合はこのメソッド内でトランザクションを張る
        ///
        /// 戻り値: (added, removed)
        /// 
        /// 使い方
        /// var desired = new[] { "home", "important" }; // UIでONになってるタグ
        /// var(added, removed) = await TagAssignmentsRepository.SetTagsAsync(conn, filePath, desired, tx, ct);
        /// </summary>
        public static async Task<(int added, int removed)> SetTagsAsync(
            SqliteConnection conn,
            string path,
            IEnumerable<string> desiredTagKeys,
            SqliteTransaction? tx = null,
            CancellationToken ct = default)
        {
            if (conn is null) throw new ArgumentNullException(nameof(conn));
            if (string.IsNullOrWhiteSpace(path)) throw new ArgumentException("path is required.", nameof(path));
            if (desiredTagKeys is null) throw new ArgumentNullException(nameof(desiredTagKeys));

            await TagPathIdentity.PrepareAsync(conn, ct).ConfigureAwait(false);

            // desired を正規化（null/空白除外、重複除外、小文字化はお好み）
            var desired = new HashSet<string>(
                desiredTagKeys
                    .Where(k => !string.IsNullOrWhiteSpace(k))
                    .Select(k => k.Trim()),
                StringComparer.OrdinalIgnoreCase);

            await using var ownedTx = tx is null
                ? (SqliteTransaction)await conn.BeginTransactionAsync(ct).ConfigureAwait(false) : null;
            tx ??= ownedTx;

            // Another window may have deleted a tag still selected in an open editor.
            // Validate the entire set before applying removals, using stored spelling for SQL.
            var available = await TagKeysRepository.GetAllTagKeysAsync(conn, tx, ct).ConfigureAwait(false);
            var resolved = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var requested in desired)
            {
                var key = available.FirstOrDefault(tag => string.Equals(tag.key, requested, StringComparison.OrdinalIgnoreCase))?.key
                    ?? throw new InvalidOperationException($"Tag no longer exists: {requested}");
                resolved.Add(key);
            }
            desired = resolved;
            var current = await GetCurrentTagKeysAsync(conn, path, tx!, ct).ConfigureAwait(false);
            var toAdd = desired.Except(current, StringComparer.OrdinalIgnoreCase).ToList();
            var toRemove = current.Except(desired, StringComparer.OrdinalIgnoreCase).ToList();

            var added = toAdd.Count > 0
                ? await AddByTagKeysAsync(conn, path, toAdd, tx!, ct).ConfigureAwait(false) : 0;
            var removed = toRemove.Count > 0
                ? await RemoveByTagKeysAsync(conn, path, toRemove, tx!, ct).ConfigureAwait(false) : 0;

            if (ownedTx != null)
                await ownedTx.CommitAsync(ct).ConfigureAwait(false);
            // Disposal rolls back failures even when the caller's cancellation token is canceled.
            return (added, removed);
        }

        /// <summary>
        /// 現在付いているタグキー（tag_keys.key）を取得（owner NULL）。
        /// </summary>
        private static async Task<HashSet<string>> GetCurrentTagKeysAsync(
            SqliteConnection conn,
            string path,
            SqliteTransaction tx,
            CancellationToken ct)
        {
            await using var cmd = conn.CreateCommand();
            cmd.Transaction = tx;
            cmd.CommandText = """
                SELECT k.key
                FROM tag_assignments a
                JOIN tags t      ON t.tag_id = a.tag_id AND t.owner IS NULL
                JOIN tag_keys k  ON k.tag_key_id = t.tag_key_id
                WHERE a.path = $path COLLATE WINDOWS_PATH;
                """;
            cmd.Parameters.AddWithValue("$path", path);

            var set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            await using var reader = await cmd.ExecuteReaderAsync(ct).ConfigureAwait(false);
            while (await reader.ReadAsync(ct).ConfigureAwait(false))
            {
                set.Add(reader.GetString(0));
            }
            return set;
        }

        /// <summary>
        /// tag_keys.key のリストを指定して一括追加（差分分のみ渡される想定）。
        /// 返り値は INSERT された件数（既に存在するものは IGNORE）。
        /// </summary>
        private static async Task<int> AddByTagKeysAsync(
            SqliteConnection conn,
            string path,
            IReadOnlyList<string> tagKeys,
            SqliteTransaction tx,
            CancellationToken ct)
        {
            // 1コマンドでまとめて入れる（VALUES で可変パラメータ生成）
            // INSERT OR IGNORE INTO tag_assignments(path, tag_id, assigned_utc)
            // SELECT $path, t.tag_id, CURRENT_TIMESTAMP FROM tags t JOIN tag_keys k ...
            var paramNames = new string[tagKeys.Count];
            for (int i = 0; i < tagKeys.Count; i++)
                paramNames[i] = $"$k{i}";

            var inClause = string.Join(", ", paramNames);

            await using var cmd = conn.CreateCommand();
            cmd.Transaction = tx;
            cmd.CommandText = $"""
                INSERT OR IGNORE INTO tag_assignments(path, tag_id, assigned_utc)
                SELECT
                  $path,
                  t.tag_id,
                  CURRENT_TIMESTAMP
                FROM tags t
                JOIN tag_keys k ON k.tag_key_id = t.tag_key_id
                WHERE t.owner IS NULL
                  AND k.key IN ({inClause})
                  AND NOT EXISTS (
                    SELECT 1 FROM tag_assignments a
                    WHERE a.tag_id = t.tag_id AND a.path = $path COLLATE WINDOWS_PATH
                  );
                """;

            cmd.Parameters.AddWithValue("$path", path);
            for (int i = 0; i < tagKeys.Count; i++)
                cmd.Parameters.AddWithValue(paramNames[i], tagKeys[i]);

            return await cmd.ExecuteNonQueryAsync(ct).ConfigureAwait(false);
        }

        /// <summary>
        /// tag_keys.key のリストを指定して一括削除（差分分のみ渡される想定）。
        /// 返り値は DELETE された件数。
        /// </summary>
        private static async Task<int> RemoveByTagKeysAsync(
            SqliteConnection conn,
            string path,
            IReadOnlyList<string> tagKeys,
            SqliteTransaction tx,
            CancellationToken ct)
        {
            var paramNames = new string[tagKeys.Count];
            for (int i = 0; i < tagKeys.Count; i++)
                paramNames[i] = $"$k{i}";

            var inClause = string.Join(", ", paramNames);

            await using var cmd = conn.CreateCommand();
            cmd.Transaction = tx;
            cmd.CommandText = $"""
                DELETE FROM tag_assignments
                WHERE path = $path COLLATE WINDOWS_PATH
                  AND tag_id IN (
                    SELECT t.tag_id
                    FROM tags t
                    JOIN tag_keys k ON k.tag_key_id = t.tag_key_id
                    WHERE t.owner IS NULL
                      AND k.key IN ({inClause})
                  );
                """;

            cmd.Parameters.AddWithValue("$path", path);
            for (int i = 0; i < tagKeys.Count; i++)
                cmd.Parameters.AddWithValue(paramNames[i], tagKeys[i]);

            return await cmd.ExecuteNonQueryAsync(ct).ConfigureAwait(false);
        }

        /// <summary>
        /// タグが設定されているすべてのパスとそのタグ一覧を取得します。
        /// </summary>
        public static async Task<IReadOnlyList<TaggedPathDto>> GetAllTaggedPathsAsync(
            SqliteConnection conn,
            SqliteTransaction? tx = null,
            CancellationToken ct = default)
        {
            if (conn is null) throw new ArgumentNullException(nameof(conn));
            await TagPathIdentity.PrepareAsync(conn, ct).ConfigureAwait(false);

            await using var cmd = conn.CreateCommand();
            cmd.Transaction = tx;
            cmd.CommandText = """
                SELECT DISTINCT a.path COLLATE WINDOWS_PATH
                FROM tag_assignments a
                JOIN tags t ON t.tag_id = a.tag_id
                WHERE t.owner IS NULL
                ORDER BY a.path;
                """;

            var paths = new List<string>();
            await using var reader = await cmd.ExecuteReaderAsync(ct).ConfigureAwait(false);
            while (await reader.ReadAsync(ct).ConfigureAwait(false))
            {
                paths.Add(reader.GetString(0));
            }

            var result = new List<TaggedPathDto>();
            foreach (var path in paths)
            {
                var tags = await GetTagsForPathAsync(conn, path, tx, ct).ConfigureAwait(false);
                result.Add(new TaggedPathDto(
                    path: path,
                    tags: tags.ToList()
                ));
            }

            return result;
        }

        /// <summary>
        /// 指定したタグキー（tag_keys.key）が設定されているパスと、そのパスに付いているタグ一覧を取得します。
        /// </summary>
        public static async Task<IReadOnlyList<TaggedPathDto>> GetTaggedPathsByTagKeyAsync(
            SqliteConnection conn,
            string tagKey,
            SqliteTransaction? tx = null,
            CancellationToken ct = default)
        {
            if (conn is null) throw new ArgumentNullException(nameof(conn));
            if (string.IsNullOrWhiteSpace(tagKey)) throw new ArgumentException("tagKey is required.", nameof(tagKey));
            await TagPathIdentity.PrepareAsync(conn, ct).ConfigureAwait(false);

            await using var cmd = conn.CreateCommand();
            cmd.Transaction = tx;
            cmd.CommandText = """
                SELECT DISTINCT a.path COLLATE WINDOWS_PATH
                FROM tag_assignments a
                JOIN tags t ON t.tag_id = a.tag_id AND t.owner IS NULL
                JOIN tag_keys k ON k.tag_key_id = t.tag_key_id
                WHERE k.key = $tagKey COLLATE ORDINAL_NOCASE
                ORDER BY a.path;
                """;
            cmd.Parameters.AddWithValue("$tagKey", tagKey);

            var paths = new List<string>();
            await using var reader = await cmd.ExecuteReaderAsync(ct).ConfigureAwait(false);
            while (await reader.ReadAsync(ct).ConfigureAwait(false))
            {
                paths.Add(reader.GetString(0));
            }

            var result = new List<TaggedPathDto>();
            foreach (var path in paths)
            {
                var tags = await GetTagsForPathAsync(conn, path, tx, ct).ConfigureAwait(false);
                result.Add(new TaggedPathDto(
                    path: path,
                    tags: tags.ToList()
                ));
            }

            return result;
        }

        /// <summary>
        /// 指定したタグキー（tag_keys.key）が設定されているパス一覧を取得します（高速：pathのみ）。
        /// </summary>
        public static async Task<IReadOnlyList<string>> GetPathsByTagKeyAsync(
            SqliteConnection conn,
            string tagKey,
            SqliteTransaction? tx = null,
            CancellationToken ct = default)
        {
            if (conn is null) throw new ArgumentNullException(nameof(conn));
            if (string.IsNullOrWhiteSpace(tagKey)) throw new ArgumentException("tagKey is required.", nameof(tagKey));
            await TagPathIdentity.PrepareAsync(conn, ct).ConfigureAwait(false);

            await using var cmd = conn.CreateCommand();
            cmd.Transaction = tx;
            cmd.CommandText = """
                SELECT DISTINCT a.path COLLATE WINDOWS_PATH
                FROM tag_assignments a
                JOIN tags t ON t.tag_id = a.tag_id AND t.owner IS NULL
                JOIN tag_keys k ON k.tag_key_id = t.tag_key_id
                WHERE k.key = $tagKey COLLATE ORDINAL_NOCASE
                ORDER BY a.path;
                """;
            cmd.Parameters.AddWithValue("$tagKey", tagKey);

            var paths = new List<string>();
            await using var reader = await cmd.ExecuteReaderAsync(ct).ConfigureAwait(false);
            while (await reader.ReadAsync(ct).ConfigureAwait(false))
            {
                paths.Add(reader.GetString(0));
            }

            return paths;
        }
    }

    public sealed record TagDto(
        string key,
        string displayName,
        string color,
        int sortOrder,
        string assignedUtc
    );

    /// <summary>
    /// タグが設定されているパスのDTO
    /// </summary>
    public sealed record TaggedPathDto(
        string path,
        IReadOnlyList<TagDto> tags
    );
}

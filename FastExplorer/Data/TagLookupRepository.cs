using Microsoft.Data.Sqlite;

namespace FastExplorer.Data
{
    public static class TagLookupRepository
    {
        /// <summary>
        /// 指定されたパス一覧に対して、タグ表示文字列（例: "Home, Work"）を一括取得する。
        /// TEMP TABLE 方式（temp_paths）で IN 句を避け、パラメータ数制限にも強い。
        ///
        /// 戻り値: path -> tags_text（タグが無い/存在しない場合は辞書に含まれない or 空文字）
        /// 
        /// 使い方
        /// var dict = await TagLookupRepository.GetTagTextByPathsAsync(conn, fileItems.Select(x => x.FullPath), tx, ct);
        /// 
        /// 各行VMへ反映（例）
        /// foreach (var item in fileItems)
        /// item.TagsText = dict.TryGetValue(item.FullPath, out var s) ? s : "";
        /// </summary>
        public static async Task<Dictionary<string, string>> GetTagTextByPathsAsync(
            SqliteConnection conn,
            IEnumerable<string> paths,
            SqliteTransaction? tx = null,
            CancellationToken ct = default)
        {
            if (conn is null) throw new ArgumentNullException(nameof(conn));
            if (paths is null) throw new ArgumentNullException(nameof(paths));
            if (conn.State != System.Data.ConnectionState.Open)
                await conn.OpenAsync(ct).ConfigureAwait(false);

            // 重複・空を除去（FS側リストは重複しがち）
            var pathList = paths
                .Where(p => !string.IsNullOrWhiteSpace(p))
                .Distinct(StringComparer.OrdinalIgnoreCase) // Windowsパス想定
                .ToList();

            // 0件なら即返す
            if (pathList.Count == 0) return new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

            // TEMP TABLE は接続単位。接続が同じなら残るので IF NOT EXISTS + DELETE で再利用する。
            await ExecuteNonQueryAsync(conn, """
                CREATE TEMP TABLE IF NOT EXISTS temp_paths (
                    path TEXT NOT NULL PRIMARY KEY
                );
                DELETE FROM temp_paths;
                """, tx, ct).ConfigureAwait(false);

            // temp_paths にバルク投入（単純ループでも十分速い。必要なら 500～2000 件単位でOK）
            await BulkInsertPathsAsync(conn, pathList, tx, ct).ConfigureAwait(false);

            // タグ文字列を一括取得
            // - GROUP_CONCAT の順序は保証されにくいので、表示順が重要なら下の「順序保証版」を使ってください。
            var result = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

            await using (var cmd = conn.CreateCommand())
            {
                cmd.Transaction = tx;
                cmd.CommandText = """
                    SELECT
                      p.path,
                      COALESCE(GROUP_CONCAT(k.display_name, ', '), '') AS tags_text
                    FROM temp_paths p
                    LEFT JOIN tag_assignments a ON a.path = p.path
                    LEFT JOIN tags t            ON t.tag_id = a.tag_id AND t.owner IS NULL
                    LEFT JOIN tag_keys k        ON k.tag_key_id = t.tag_key_id
                    GROUP BY p.path;
                    """;

                await using var reader = await cmd.ExecuteReaderAsync(ct).ConfigureAwait(false);
                while (await reader.ReadAsync(ct).ConfigureAwait(false))
                {
                    var path = reader.GetString(0);
                    var tagsText = reader.IsDBNull(1) ? "" : reader.GetString(1);

                    // タグ無しでも空文字で入れておくと UI 側が楽（不要なら tagsText=="" は入れないでもOK）
                    result[path] = tagsText;
                }
            }

            return result;
        }

        /// <summary>
        /// GROUP_CONCAT の順序が気になる場合の「順序保証版」。
        /// sort_order, display_name で並べてから C# 側で結合する。
        /// </summary>
        public static async Task<Dictionary<string, string>> GetTagTextByPathsOrderedAsync(
            SqliteConnection conn,
            IEnumerable<string> paths,
            SqliteTransaction? tx = null,
            CancellationToken ct = default)
        {
            if (conn is null) throw new ArgumentNullException(nameof(conn));
            if (paths is null) throw new ArgumentNullException(nameof(paths));
            if (conn.State != System.Data.ConnectionState.Open)
                await conn.OpenAsync(ct).ConfigureAwait(false);

            var pathList = paths
                .Where(p => !string.IsNullOrWhiteSpace(p))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();

            if (pathList.Count == 0) return new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

            await ExecuteNonQueryAsync(conn, """
                CREATE TEMP TABLE IF NOT EXISTS temp_paths (
                    path TEXT NOT NULL PRIMARY KEY
                );
                DELETE FROM temp_paths;
                """, tx, ct).ConfigureAwait(false);

            await BulkInsertPathsAsync(conn, pathList, tx, ct).ConfigureAwait(false);

            // pathごとに並べたタグを集めて連結
            var buckets = new Dictionary<string, List<string>>(StringComparer.OrdinalIgnoreCase);

            await using (var cmd = conn.CreateCommand())
            {
                cmd.Transaction = tx;
                cmd.CommandText = """
                    SELECT
                      p.path,
                      k.display_name
                    FROM temp_paths p
                    LEFT JOIN tag_assignments a ON a.path = p.path
                    LEFT JOIN tags t            ON t.tag_id = a.tag_id AND t.owner IS NULL
                    LEFT JOIN tag_keys k        ON k.tag_key_id = t.tag_key_id
                    WHERE k.display_name IS NOT NULL
                    ORDER BY p.path, k.sort_order, k.display_name;
                    """;

                await using var reader = await cmd.ExecuteReaderAsync(ct).ConfigureAwait(false);
                while (await reader.ReadAsync(ct).ConfigureAwait(false))
                {
                    var path = reader.GetString(0);
                    var name = reader.GetString(1);

                    if (!buckets.TryGetValue(path, out var list))
                    {
                        list = new List<string>();
                        buckets[path] = list;
                    }
                    list.Add(name);
                }
            }

            // tagsText に整形（タグ無しは空文字）
            var result = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (var p in pathList)
            {
                result[p] = buckets.TryGetValue(p, out var list) ? string.Join(", ", list) : "";
            }
            return result;
        }

        /// <summary>
        /// 指定されたパス一覧に対して、タグ詳細（key/display_name/color/sort_order/assigned_utc）を一括取得する。
        /// TEMP TABLE 方式（temp_paths）で IN 句を避ける。
        /// </summary>
        public static async Task<Dictionary<string, List<TagDto>>> GetTagsByPathsAsync(
            SqliteConnection conn,
            IEnumerable<string> paths,
            SqliteTransaction? tx = null,
            CancellationToken ct = default)
        {
            if (conn is null) throw new ArgumentNullException(nameof(conn));
            if (paths is null) throw new ArgumentNullException(nameof(paths));
            if (conn.State != System.Data.ConnectionState.Open)
                await conn.OpenAsync(ct).ConfigureAwait(false);

            var pathList = paths
                .Where(p => !string.IsNullOrWhiteSpace(p))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();

            if (pathList.Count == 0) return new Dictionary<string, List<TagDto>>(StringComparer.OrdinalIgnoreCase);

            await ExecuteNonQueryAsync(conn, """
                CREATE TEMP TABLE IF NOT EXISTS temp_paths (
                    path TEXT NOT NULL PRIMARY KEY
                );
                DELETE FROM temp_paths;
                """, tx, ct).ConfigureAwait(false);

            await BulkInsertPathsAsync(conn, pathList, tx, ct).ConfigureAwait(false);

            var result = new Dictionary<string, List<TagDto>>(StringComparer.OrdinalIgnoreCase);

            await using (var cmd = conn.CreateCommand())
            {
                cmd.Transaction = tx;
                cmd.CommandText = """
                    SELECT
                      p.path,
                      k.key,
                      k.display_name,
                      k.color,
                      k.sort_order,
                      COALESCE(a.assigned_utc, '') AS assigned_utc
                    FROM temp_paths p
                    LEFT JOIN tag_assignments a ON a.path = p.path
                    LEFT JOIN tags t            ON t.tag_id = a.tag_id AND t.owner IS NULL
                    LEFT JOIN tag_keys k        ON k.tag_key_id = t.tag_key_id
                    WHERE k.key IS NOT NULL
                    ORDER BY p.path, k.sort_order, k.display_name;
                    """;

                await using var reader = await cmd.ExecuteReaderAsync(ct).ConfigureAwait(false);
                while (await reader.ReadAsync(ct).ConfigureAwait(false))
                {
                    var path = reader.GetString(0);
                    var key = reader.GetString(1);
                    var displayName = reader.GetString(2);
                    var color = reader.IsDBNull(3) ? "" : reader.GetString(3);
                    var sortOrder = reader.IsDBNull(4) ? 0 : reader.GetInt32(4);
                    var assignedUtc = reader.IsDBNull(5) ? "" : reader.GetString(5);

                    if (!result.TryGetValue(path, out var list))
                    {
                        list = new List<TagDto>();
                        result[path] = list;
                    }

                    list.Add(new TagDto(key, displayName, color, sortOrder, assignedUtc));
                }
            }

            // タグが無いパスは辞書に含まれない。呼び出し側で TryGetValue して空扱いにする。
            return result;
        }

        private static async Task BulkInsertPathsAsync(
            SqliteConnection conn,
            IReadOnlyList<string> pathList,
            SqliteTransaction? tx,
            CancellationToken ct)
        {
            await using var cmd = conn.CreateCommand();
            cmd.Transaction = tx;
            cmd.CommandText = "INSERT OR IGNORE INTO temp_paths(path) VALUES ($path);";

            var p = cmd.CreateParameter();
            p.ParameterName = "$path";
            cmd.Parameters.Add(p);

            // 少しでも速く：同じコマンドを使い回す
            foreach (var path in pathList)
            {
                p.Value = path;
                await cmd.ExecuteNonQueryAsync(ct).ConfigureAwait(false);
            }
        }

        private static async Task ExecuteNonQueryAsync(
            SqliteConnection conn,
            string sql,
            SqliteTransaction? tx,
            CancellationToken ct)
        {
            await using var cmd = conn.CreateCommand();
            cmd.Transaction = tx;
            cmd.CommandText = sql;
            await cmd.ExecuteNonQueryAsync(ct).ConfigureAwait(false);
        }
    }
}

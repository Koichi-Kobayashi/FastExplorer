using Microsoft.Data.Sqlite;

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
    }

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

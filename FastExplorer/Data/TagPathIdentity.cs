using System.Runtime.CompilerServices;
using Microsoft.Data.Sqlite;

namespace FastExplorer.Data;

internal static class TagPathIdentity
{
    private static readonly ConditionalWeakTable<SqliteConnection, object> PreparedConnections = new();

    internal static async Task PrepareAsync(SqliteConnection conn, CancellationToken ct)
    {
        ArgumentNullException.ThrowIfNull(conn);
        if (conn.State != System.Data.ConnectionState.Open)
            await conn.OpenAsync(ct).ConfigureAwait(false);

        // SQLite's NOCASE only folds ASCII; Windows paths may contain non-ASCII letters.
        PreparedConnections.GetValue(conn, static connection =>
        {
            connection.CreateCollation("WINDOWS_PATH", StringComparer.OrdinalIgnoreCase.Compare);
            connection.CreateCollation("ORDINAL_NOCASE", StringComparer.OrdinalIgnoreCase.Compare);
            return new object();
        });
    }
}

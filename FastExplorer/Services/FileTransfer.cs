using System.IO;
using FastExplorer.Data;
using Microsoft.Data.Sqlite;

namespace FastExplorer.Services;

internal static class FileTransfer
{
    // 完成したコピーだけを公開し、読み取り失敗時は既存のコピー先を保持する。
    internal static void CopyFile(string source, string destination, bool overwrite)
    {
        if (Path.GetFullPath(source).Equals(Path.GetFullPath(destination), StringComparison.OrdinalIgnoreCase))
            throw new IOException("コピー元とコピー先が同じです。");
        var staging = Path.Combine(Path.GetDirectoryName(Path.GetFullPath(destination))!, ".fastexplorer-" + Guid.NewGuid() + ".tmp");
        try
        {
            File.Copy(source, staging, false);
            File.Move(staging, destination, overwrite);
        }
        finally
        {
            if (File.Exists(staging))
            {
                File.SetAttributes(staging, File.GetAttributes(staging) & ~FileAttributes.ReadOnly);
                File.Delete(staging);
            }
        }
    }

    internal static void UpdateTags(string source, string destination)
    {
        try
        {
            var database = DbInitializer.GetDbPath();
            if (!File.Exists(database)) return;
            using var connection = new SqliteConnection($"Data Source={database}");
            connection.Open();
            TagAssignmentsRepository.UpdatePathAsync(connection, Path.GetFullPath(source), Path.GetFullPath(destination)).GetAwaiter().GetResult();
        }
        catch (Exception ex)
        {
            // ファイル操作は完了済みなので、タグDBの障害を移動失敗として報告しない。
            System.Diagnostics.Trace.TraceError($"移動後のタグ更新に失敗: {ex}");
        }
    }
}

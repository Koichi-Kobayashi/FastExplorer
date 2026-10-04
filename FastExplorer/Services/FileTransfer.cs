using System.IO;
using FastExplorer.Data;
using Microsoft.Data.Sqlite;

namespace FastExplorer.Services;

internal static class FileTransfer
{
    // 新しいフォルダーは全体のコピーが完了してから公開する。既存フォルダーには統合しない。
    internal static void CopyNewDirectory(string source, string destination)
    {
        var sourceFullPath = Path.TrimEndingDirectorySeparator(Path.GetFullPath(source));
        var destinationFullPath = Path.GetFullPath(destination);
        var sourcePrefix = Path.EndsInDirectorySeparator(sourceFullPath) ? sourceFullPath : sourceFullPath + Path.DirectorySeparatorChar;
        if (sourceFullPath.Equals(Path.TrimEndingDirectorySeparator(destinationFullPath), StringComparison.OrdinalIgnoreCase) ||
            destinationFullPath.StartsWith(sourcePrefix, StringComparison.OrdinalIgnoreCase))
            throw new IOException("コピー先がコピー元と同じか、その配下にあります。");

        var staging = Path.Combine(Path.GetDirectoryName(destinationFullPath)!, ".fastexplorer-" + Guid.NewGuid() + ".tmp");
        try
        {
            CopyDirectoryTree(sourceFullPath, staging);
            Directory.Move(staging, destinationFullPath);
        }
        finally
        {
            if (Directory.Exists(staging))
            {
                foreach (var file in Directory.EnumerateFiles(staging, "*", SearchOption.AllDirectories))
                    File.SetAttributes(file, File.GetAttributes(file) & ~FileAttributes.ReadOnly);
                Directory.Delete(staging, recursive: true);
            }
        }
    }

    private static void CopyDirectoryTree(string source, string destination)
    {
        if ((File.GetAttributes(source) & FileAttributes.ReparsePoint) != 0)
            throw new IOException("リンクを含むフォルダーはコピーできません。");
        Directory.CreateDirectory(destination);
        foreach (var file in Directory.EnumerateFiles(source))
        {
            if ((File.GetAttributes(file) & FileAttributes.ReparsePoint) != 0)
                throw new IOException("リンクを含むフォルダーはコピーできません。");
            File.Copy(file, Path.Combine(destination, Path.GetFileName(file)), overwrite: false);
        }
        foreach (var directory in Directory.EnumerateDirectories(source))
            CopyDirectoryTree(directory, Path.Combine(destination, Path.GetFileName(directory)));
    }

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

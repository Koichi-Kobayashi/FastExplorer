using System.IO;
using FastExplorer.Data;
using Microsoft.Data.Sqlite;

namespace FastExplorer.Services;

internal static class FileTransfer
{
    internal static void CreateNewFile(string path)
    {
        using var stream = new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.None);
    }

    // 事前検証後も確認ダイアログ等の待機中に木が変わるため、操作直前に再検証する。
    internal static void ValidateDirectoryMergeNode(string source, string destination, bool isMove = false)
    {
        EnsureNoReparseAncestors(source);
        EnsureNoReparseAncestors(destination);
        if (isMove && Directory.Exists(source) && FileContentHash.GetNamedStreams(source).Count != 0)
            throw new IOException("追加データを持つフォルダーは統合移動できません。");
    }

    // 統合を始める前に両方の木を確認する。リンク先のデータを移動・上書きしない。
    internal static void ValidateDirectoryMerge(string source, string destination, bool isMove = false)
    {
        EnsureNoReparseAncestors(destination);
        void Visit(string from, string to)
        {
            if ((File.GetAttributes(from) & FileAttributes.ReparsePoint) != 0)
                throw new IOException("リンクを含むフォルダーは統合できません。");
            EnsureNoReparseAncestors(to);
            if (Directory.Exists(from))
            {
                // 再帰的な統合はフォルダーのストリームを移せない。元を消す前に全体を拒否する。
                if (isMove && FileContentHash.GetNamedStreams(from).Count != 0)
                    throw new IOException("追加データを持つフォルダーは統合移動できません。");
                foreach (var child in Directory.EnumerateFileSystemEntries(from))
                    Visit(child, Path.Combine(to, Path.GetFileName(child)));
            }
        }
        Visit(source, destination);
    }

    internal static void EnsureNoReparseAncestors(string path)
    {
        for (string? current = Path.GetFullPath(path); current != null; current = Path.GetDirectoryName(current))
        {
            try
            {
                if ((File.GetAttributes(current) & FileAttributes.ReparsePoint) != 0)
                    throw new IOException("リンクを経由した書き込みはできません。");
            }
            catch (FileNotFoundException) { }
            catch (DirectoryNotFoundException) { }
        }
    }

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
                DeleteTemporaryDirectory(staging);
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
        CopyDirectoryAttributes(source, destination);
    }

    internal static void CopyDirectoryAttributes(string source, string destination)
    {
        // フォルダーの名前付きストリームも内容の一部としてコピーする。
        // 呼び出し元が所有する新規フォルダーなので、失敗時は一時領域ごと破棄できる。
        foreach (var name in FileContentHash.GetNamedStreams(source))
        {
            using var input = new FileStream(source + name, FileMode.Open, FileAccess.Read, FileShare.Read);
            using var output = new FileStream(destination + name, FileMode.CreateNew, FileAccess.Write, FileShare.None);
            input.CopyTo(output);
        }
        const FileAttributes copyable = FileAttributes.ReadOnly | FileAttributes.Hidden | FileAttributes.System |
                                        FileAttributes.Archive | FileAttributes.NotContentIndexed;
        File.SetAttributes(destination, File.GetAttributes(source) & copyable);
    }

    internal static void DeleteEmptyDirectory(string path)
    {
        var attributes = File.GetAttributes(path);
        bool wasReadOnly = (attributes & FileAttributes.ReadOnly) != 0;
        if (wasReadOnly) File.SetAttributes(path, attributes & ~FileAttributes.ReadOnly);
        try { Directory.Delete(path, recursive: false); }
        catch
        {
            if (wasReadOnly && Directory.Exists(path))
                File.SetAttributes(path, File.GetAttributes(path) | FileAttributes.ReadOnly);
            throw;
        }
    }

    // コピー処理が所有する一時領域専用。読み取り専用の子フォルダーも残さない。
    internal static void DeleteTemporaryDirectory(string path)
    {
        path = Path.TrimEndingDirectorySeparator(Path.GetFullPath(path));
        // 所有する木の外へリンクをたどらない。親がリンクの場合も削除を始めない。
        EnsureNoReparseAncestors(Path.GetDirectoryName(Path.GetFullPath(path))!);
        if ((File.GetAttributes(path) & FileAttributes.ReparsePoint) != 0)
        {
            Directory.Delete(path, recursive: false);
            return;
        }
        foreach (var entry in Directory.EnumerateFileSystemEntries(path))
        {
            var attributes = File.GetAttributes(entry);
            if ((attributes & FileAttributes.Directory) != 0)
            {
                if ((attributes & FileAttributes.ReparsePoint) != 0) Directory.Delete(entry, recursive: false);
                else DeleteTemporaryDirectory(entry);
            }
            else
            {
                if ((attributes & FileAttributes.ReparsePoint) == 0)
                    File.SetAttributes(entry, attributes & ~FileAttributes.ReadOnly);
                File.Delete(entry);
            }
        }
        DeleteEmptyDirectory(path);
    }

    // 完成したコピーだけを公開し、読み取り失敗時は既存のコピー先を保持する。
    internal static void CopyFile(string source, string destination, bool overwrite)
    {
        if (Path.GetFullPath(source).Equals(Path.GetFullPath(destination), StringComparison.OrdinalIgnoreCase))
            throw new IOException("コピー元とコピー先が同じです。");
        var publication = new FilePublication(destination, overwrite);
        var staging = Path.Combine(Path.GetDirectoryName(Path.GetFullPath(destination))!, ".fastexplorer-" + Guid.NewGuid() + ".tmp");
        try
        {
            File.Copy(source, staging, false);
            publication.Publish(staging);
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

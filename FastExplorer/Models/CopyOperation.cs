using System.IO;
using System.Security.Cryptography;
using FastExplorer.Services;

namespace FastExplorer.Models;

/// <summary>コピー直後の内容を記録し、追加・変更されたデータを保護するコピー履歴。</summary>
public sealed class CopyOperation : IUndoableOperation
{
    private readonly string _sourcePath;
    private readonly string _destinationPath;
    private readonly bool _isDirectory;
    private Snapshot? _snapshot;

    public string Description => $"コピー: {Path.GetFileName(_sourcePath)}";

    public CopyOperation(string sourcePath, string destinationPath, bool isDirectory)
    {
        _sourcePath = Path.GetFullPath(sourcePath);
        _destinationPath = Path.GetFullPath(destinationPath);
        _isDirectory = isDirectory;
        try { _snapshot = Capture(_destinationPath, isDirectory); }
        catch { /* 記録できない場合も、確認できないデータをUndoで削除しない。 */ }
    }

    public bool Undo()
    {
        if (_snapshot == null) return false;
        try
        {
            if (!File.Exists(_destinationPath) && !Directory.Exists(_destinationPath)) return true;
            var current = Capture(_destinationPath, _isDirectory);
            // 途中までUndoした後の再試行では、既に消した項目は繰り返し処理しない。
            if (current.Directories.Any(d => !_snapshot.Directories.Contains(d)) ||
                current.Files.Any(f => !_snapshot.Files.TryGetValue(f.Key, out var saved) || saved != f.Value))
                return false;

            if (!_isDirectory) DeleteCopiedFile(_destinationPath);
            else
            {
                foreach (var relative in current.Files.Keys)
                    DeleteCopiedFile(Path.Combine(_destinationPath, relative));
                // 再帰削除は行わず、記録した空フォルダーだけを削除する。
                foreach (var relative in current.Directories.OrderByDescending(d => d.Length))
                    Directory.Delete(Path.Combine(_destinationPath, relative), recursive: false);
            }
            return true;
        }
        catch { return false; }
    }

    private static void DeleteCopiedFile(string path)
    {
        var attributes = File.GetAttributes(path);
        bool wasReadOnly = (attributes & FileAttributes.ReadOnly) != 0;
        if (wasReadOnly) File.SetAttributes(path, attributes & ~FileAttributes.ReadOnly);
        try { File.Delete(path); }
        catch
        {
            // ロック等で削除できなかったコピー先は、読み取り専用の状態も保持する。
            if (wasReadOnly && File.Exists(path))
                File.SetAttributes(path, File.GetAttributes(path) | FileAttributes.ReadOnly);
            throw;
        }
    }

    public bool Redo()
    {
        var staging = _destinationPath + ".redo-" + Guid.NewGuid();
        try
        {
            if (File.Exists(_destinationPath) || Directory.Exists(_destinationPath)) return false;
            if (_isDirectory) CopyDirectory(_sourcePath, staging);
            else File.Copy(_sourcePath, staging, overwrite: false);

            var snapshot = Capture(staging, _isDirectory);
            // コピー完了後に公開する。途中失敗してもコピー先を残さない。
            if (_isDirectory) Directory.Move(staging, _destinationPath);
            else File.Move(staging, _destinationPath);
            _snapshot = snapshot;
            return true;
        }
        catch { return false; }
        finally
        {
            try
            {
                if (Directory.Exists(staging))
                {
                    foreach (var file in Directory.EnumerateFiles(staging, "*", SearchOption.AllDirectories))
                        File.SetAttributes(file, File.GetAttributes(file) & ~FileAttributes.ReadOnly);
                    Directory.Delete(staging, recursive: true);
                }
                else if (File.Exists(staging))
                {
                    File.SetAttributes(staging, File.GetAttributes(staging) & ~FileAttributes.ReadOnly);
                    File.Delete(staging);
                }
            }
            catch { /* 失敗したコピーの一時領域は、利用者のコピー先として公開しない。 */ }
        }
    }

    private sealed record Snapshot(HashSet<string> Directories, Dictionary<string, string> Files);

    private static Snapshot Capture(string root, bool directory)
    {
        var snapshot = new Snapshot(new(StringComparer.OrdinalIgnoreCase), new(StringComparer.OrdinalIgnoreCase));
        void Visit(string path)
        {
            var attributes = File.GetAttributes(path);
            if ((attributes & FileAttributes.ReparsePoint) != 0)
                throw new IOException("リンクを含むコピーの取り消しはできません。");
            var relative = Path.GetRelativePath(root, path);
            if (relative == ".") relative = string.Empty;
            if ((attributes & FileAttributes.Directory) != 0)
            {
                snapshot.Directories.Add(relative);
                foreach (var child in Directory.EnumerateFileSystemEntries(path)) Visit(child);
            }
            else
            {
                using var stream = File.OpenRead(path);
                snapshot.Files.Add(relative, Convert.ToHexString(SHA256.HashData(stream)));
            }
        }
        if (Directory.Exists(root) != directory) throw new IOException("コピー先の種類が変更されています。");
        Visit(root);
        return snapshot;
    }

    private static void CopyDirectory(string source, string destination)
    {
        if ((File.GetAttributes(source) & FileAttributes.ReparsePoint) != 0)
            throw new IOException("リンクを含むフォルダーはRedoできません。");
        Directory.CreateDirectory(destination);
        foreach (var file in Directory.EnumerateFiles(source))
        {
            if ((File.GetAttributes(file) & FileAttributes.ReparsePoint) != 0)
                throw new IOException("リンクを含むフォルダーはRedoできません。");
            FileTransfer.CopyFile(file, Path.Combine(destination, Path.GetFileName(file)), false);
        }
        foreach (var directory in Directory.EnumerateDirectories(source))
            CopyDirectory(directory, Path.Combine(destination, Path.GetFileName(directory)));
    }
}

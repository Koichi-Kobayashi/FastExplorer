using System.IO;
using FastExplorer.Services;

namespace FastExplorer.Models;

/// <summary>コピー直後の内容を記録し、追加・変更されたデータを保護するコピー履歴。</summary>
public sealed class CopyOperation : IUndoableOperation
{
    private readonly string _sourcePath;
    private readonly string _destinationPath;
    private readonly bool _isDirectory;
    private Snapshot? _snapshot;
    private readonly FileLocation? _sourceLocation;
    private readonly FileLocation? _destinationLocation;
#if DEBUG
    private readonly Guid _diagnosticId = Guid.NewGuid();
#endif

    public string Description => $"コピー: {Path.GetFileName(_sourcePath)}";

    public CopyOperation(string sourcePath, string destinationPath, bool isDirectory)
        : this(sourcePath, destinationPath, isDirectory, destinationPath) { }

    // 公開前の一時領域から記録する。公開後の保存を「コピーした内容」として取り込まない。
    internal static CopyOperation FromPreparedCopy(string source, string staging, string destination, bool directory)
        => new(source, destination, directory, staging);

    private CopyOperation(string sourcePath, string destinationPath, bool isDirectory, string snapshotPath)
    {
        _sourcePath = Path.GetFullPath(sourcePath);
        _destinationPath = Path.GetFullPath(destinationPath);
        _isDirectory = isDirectory;
        _sourceLocation = FileLocation.CaptureParents(_sourcePath);
        _destinationLocation = FileLocation.CaptureParents(_destinationPath);
        try { _snapshot = Capture(snapshotPath, isDirectory); }
        catch { /* 記録できない場合も、確認できないデータをUndoで削除しない。 */ }
    }

    public bool Undo()
    {
        if (_snapshot == null || _destinationLocation is not { IsCurrent: true }) return false;
        var leases = new Dictionary<string, CopyDeletionLease>(StringComparer.OrdinalIgnoreCase);
        try
        {
            // コピー後に親フォルダーがリンクへ置き換わった場合、移動先の実体を削除しない。
            FileTransfer.EnsureNoReparseAncestors(_destinationPath);
            if (!File.Exists(_destinationPath) && !Directory.Exists(_destinationPath)) return true;
            void Open(string path)
            {
                var lease = new CopyDeletionLease(path);
                leases.Add(Path.GetFullPath(path), lease);
                if (lease.IsDirectory)
                    foreach (var child in Directory.EnumerateFileSystemEntries(path)) Open(child);
            }
            Open(_destinationPath);
            var current = Capture(_destinationPath, _isDirectory, leases);
            // 途中までUndoした後の再試行では、既に消した項目は繰り返し処理しない。
            if (current.Directories.Any(d => !_snapshot.Directories.Contains(d)) ||
                current.Files.Any(f => !_snapshot.Files.TryGetValue(f.Key, out var saved) || saved != f.Value) ||
                current.DirectoryData.Any(f => !_snapshot.DirectoryData.TryGetValue(f.Key, out var saved) || saved != f.Value) ||
                current.Identities.Any(f => !_snapshot.Identities.TryGetValue(f.Key, out var saved) || saved != f.Value))
                return false;

            foreach (var relative in current.Files.Keys.Concat(current.Directories.OrderByDescending(d => d.Length)))
            {
                var path = Path.GetFullPath(Path.Combine(_destinationPath, relative));
                FileTransfer.EnsureNoReparseAncestors(path);
                // 開いて検証した対象自体を削除する。フォルダーは空の場合だけ削除できる。
                leases[path].Delete();
                leases[path].Dispose();
                leases.Remove(path);
            }
            return true;
        }
        catch { return false; }
        finally
        {
            foreach (var lease in leases.Values) lease.Dispose();
        }
    }

    public bool Redo()
    {
        var staging = _destinationPath + ".redo-" + Guid.NewGuid();
#if DEBUG
        string stage = "guard.parents";
        HistoryDiagnostics.Record(_diagnosticId, "copy.redo.begin", _sourcePath, _destinationPath);
#endif
        try
        {
            if (_sourceLocation is not { IsCurrent: true } || _destinationLocation is not { IsCurrent: true })
            {
#if DEBUG
                HistoryDiagnostics.Record(_diagnosticId, "copy.redo.rejected.parents", _sourcePath, _destinationPath);
#endif
                return false;
            }
            if (File.Exists(_destinationPath) || Directory.Exists(_destinationPath))
            {
#if DEBUG
                HistoryDiagnostics.Record(_diagnosticId, "copy.redo.rejected.exists", _sourcePath, _destinationPath);
#endif
                return false;
            }
#if DEBUG
            stage = "copy.contents";
#endif
            if (_isDirectory) CopyDirectory(_sourcePath, staging);
            else File.Copy(_sourcePath, staging, overwrite: false);

#if DEBUG
            stage = "capture.snapshot";
#endif
            var snapshot = Capture(staging, _isDirectory);
            // コピー完了後に公開する。途中失敗してもコピー先を残さない。
#if DEBUG
            stage = "publish";
#endif
            if (_isDirectory) Directory.Move(staging, _destinationPath);
            else File.Move(staging, _destinationPath);
            _snapshot = snapshot;
            FileOperationChanges.Notify(_destinationPath);
#if DEBUG
            HistoryDiagnostics.Record(_diagnosticId, "copy.redo.success", _sourcePath, _destinationPath);
#endif
            return true;
        }
#if DEBUG
        catch (Exception error)
        { HistoryDiagnostics.Record(_diagnosticId, "copy.redo.failed", _sourcePath, _destinationPath, stage, error); return false; }
#else
        catch { return false; }
#endif
        finally
        {
            try
            {
                if (Directory.Exists(staging))
                    FileTransfer.DeleteTemporaryDirectory(staging);
                else if (File.Exists(staging))
                {
                    File.SetAttributes(staging, File.GetAttributes(staging) & ~FileAttributes.ReadOnly);
                    File.Delete(staging);
                }
            }
            catch { /* 失敗したコピーの一時領域は、利用者のコピー先として公開しない。 */ }
        }
    }

    private sealed record FileSnapshot(string Hash, DateTime Modified, FileAttributes Attributes);
    private sealed record DirectorySnapshot(string Hash, FileAttributes Attributes);
    private sealed record Snapshot(HashSet<string> Directories, Dictionary<string, FileSnapshot> Files,
        Dictionary<string, FileIdentity> Identities, Dictionary<string, DirectorySnapshot> DirectoryData);

    private static Snapshot Capture(string root, bool directory, Dictionary<string, CopyDeletionLease>? leases = null)
    {
        var snapshot = new Snapshot(new(StringComparer.OrdinalIgnoreCase), new(StringComparer.OrdinalIgnoreCase),
            new(StringComparer.OrdinalIgnoreCase), new(StringComparer.OrdinalIgnoreCase));
        void Visit(string path)
        {
            // Both snapshots use handle metadata. Compare every reported attribute;
            // do not mask flags or mix path-query directory bits with handle results.
            var entry = (leases == null ? FileIdentity.CaptureEntry(path) : leases[Path.GetFullPath(path)].Entry)
                ?? throw new IOException("コピー先のファイル識別情報を取得できません。");
            var attributes = entry.Attributes;
            if ((attributes & FileAttributes.ReparsePoint) != 0)
                throw new IOException("リンクを含むコピーの取り消しはできません。");
            var relative = Path.GetRelativePath(root, path);
            if (relative == ".") relative = string.Empty;
            snapshot.Identities.Add(relative, entry.Identity);
            if ((attributes & FileAttributes.Directory) != 0)
            {
                snapshot.Directories.Add(relative);
                snapshot.DirectoryData.Add(relative, new(FileContentHash.Capture(path, Stream.Null,
                    leases == null ? FileShare.Read : FileShare.Read | FileShare.Delete), attributes));
                foreach (var child in Directory.EnumerateFileSystemEntries(path)) Visit(child);
            }
            else
            {
                var stream = leases == null ? File.OpenRead(path) : leases[Path.GetFullPath(path)].Content;
                try
                {
                    snapshot.Files.Add(relative, new(FileContentHash.Capture(path, stream,
                        leases == null ? FileShare.Read : FileShare.Read | FileShare.Delete), File.GetLastWriteTimeUtc(path), attributes));
                }
                finally { if (leases == null) stream.Dispose(); }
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
        FileTransfer.CopyDirectoryAttributes(source, destination);
    }
}

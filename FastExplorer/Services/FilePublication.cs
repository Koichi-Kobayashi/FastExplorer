using System.IO;
using System.ComponentModel;

namespace FastExplorer.Services;

// 一時ファイルの作成中に保存・作成されたデータを、最後の反映で上書きしない。
internal sealed class FilePublication
{
    private readonly string _destination;
    private readonly FileVersion? _version;
    private readonly FileLocation? _location;
    internal Action<Action, string>? RenameOverride { get; set; }
    internal bool ReplacesExisting => _version != null;

    internal FilePublication(string destination, bool overwrite)
    {
        _destination = Path.GetFullPath(destination);
        FileTransfer.EnsureNoReparseAncestors(_destination);
        _location = FileLocation.CaptureExistingParents(_destination);
        _version = overwrite && File.Exists(_destination) ? FileVersion.Capture(_destination) : null;
    }

    private FilePublication(string destination, FileVersion version)
    {
        _destination = Path.GetFullPath(destination);
        FileTransfer.EnsureNoReparseAncestors(_destination);
        _location = FileLocation.CaptureExistingParents(_destination);
        _version = version;
    }

    internal static FilePublication FromConfirmedVersion(string destination, FileVersion version) => new(destination, version);

    internal void EnsureUnchanged()
    {
        // 同じ識別情報でも、移動された親へリンクで到達している場合は上書きしない。
        FileTransfer.EnsureNoReparseAncestors(_destination);
        EnsureLocation();
        if (_version == null ? File.Exists(_destination) || Directory.Exists(_destination) : !_version.Matches(_destination))
            throw new IOException("作業中に保存先が変更されたため、上書きを中止しました。");
    }

    internal void Publish(string staging)
        => PublishCore(staging, null);

    private void EnsureLocation()
    {
        if (_location is not { IsCurrent: true }) throw new IOException("保存先の親フォルダーが変更されたため、中止しました。");
    }

    private void PublishCore(string staging, Action? beforeCommit)
        => PublishGuarded(() => FileTransfer.MoveFileWithoutCopy(staging, _destination), beforeCommit);

    internal void PublishExpectedSource(string source, FileIdentity identity)
        => PublishGuarded(() => FileTransfer.MoveFileExpected(source, _destination, identity), null);

    private void PublishGuarded(Action commit, Action? beforeCommit)
    {
        try { PublishProtected(commit, beforeCommit); }
        catch (Win32Exception ex) { throw new IOException("保存先を保護して反映できませんでした。", ex); }
        finally { FileOperationChanges.Notify(_destination); }
    }

    private void PublishProtected(Action commit, Action? beforeCommit)
    {
        EnsureUnchanged();
        if (_version == null)
        {
            beforeCommit?.Invoke();
            EnsureLocation();
            FileTransfer.EnsureNoReparseAncestors(_destination);
            commit();
            return;
        }
        if (_version.Attributes.HasFlag(FileAttributes.ReadOnly))
            throw new IOException("読み取り専用の保存先は上書きできません。");
        // 最終確認から反映まで書き込み・すり替えを防ぎ、古い内容も反映成功まで保持する。
        using var original = new CopyDeletionLease(_destination);
        if (original.IsDirectory || !_version.MatchesOpenFile(_destination, original.Content))
            throw new IOException("保存先が変更されたため、上書きを中止しました。");
        var backup = Path.Combine(Path.GetDirectoryName(_destination)!, ".fastexplorer-replaced-" + Guid.NewGuid() + ".tmp");
        try
        {
            Rename(original, backup);
            beforeCommit?.Invoke();
            FileTransfer.EnsureNoReparseAncestors(_destination);
            EnsureLocation();
            // この間に別アプリが元の名前へ保存した場合も、その新しい内容を奪わない。
            commit();
            if (!File.Exists(_destination)) throw new IOException("反映後の保存先を確認できませんでした。");
        }
        catch (Exception publicationError)
        {
            try
            {
                EnsureLocation();
                // SMB may apply a rename and then lose its acknowledgement. Check
                // both names even when the first rename itself reported failure.
                if (!_version.Identity.Matches(_destination))
                {
                    try { Rename(original, _destination); }
                    catch
                    {
                        // A disconnected SMB handle cannot be reused for rollback.
                        // Reopen only the same saved file; never replace a new save.
                        original.Dispose();
                        FileTransfer.MoveFileExpected(backup, _destination, _version.Identity);
                    }
                    if (!_version.Identity.Matches(_destination)) throw new IOException("元の保存先を復元できませんでした。");
                }
            }
            catch (Exception restoreError)
            {
                // 元の名前が使われていても、新しい保存も退避済みの旧内容も削除しない。
                var error = new FileRecoveryRequiredException(_destination, backup,
                    new AggregateException(publicationError, restoreError));
                error.Report();
                throw error;
            }
            throw;
        }
        try { original.Delete(); }
        catch (Exception ex)
        {
            // 新しい内容は反映済み。旧内容の削除失敗を反映失敗として扱わず、退避を保持する。
            System.Diagnostics.Trace.TraceWarning($"上書き前の内容を保持しています: {backup}: {ex}");
        }
    }

    private void Rename(CopyDeletionLease lease, string destination)
    {
        if (RenameOverride is { } rename) rename(() => lease.Rename(destination), destination);
        else lease.Rename(destination);
    }
}

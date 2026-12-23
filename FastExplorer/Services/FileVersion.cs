using System.IO;

namespace FastExplorer.Services;

// 上書き確認中の保存も検出する。識別情報だけでは同じファイルへの編集を判別できない。
internal sealed record FileVersion(FileIdentity Identity, string Hash, DateTime Modified, FileAttributes Attributes)
{
    internal static FileVersion Capture(string path) => Capture(path, out _, default);

    internal static FileVersion Capture(string path, out long length, CancellationToken cancellation)
    {
        cancellation.ThrowIfCancellationRequested();
        using var stream = File.OpenRead(path);
        var identity = FileIdentity.Capture(path) ?? throw new IOException("ファイルを識別できません。");
        string hash = FileContentHash.Capture(path, stream, FileShare.Read, cancellation);
        // A fresh metadata query per capture. Never reuse this FileInfo for revalidation.
        var info = new FileInfo(path);
        length = info.Length;
        return new(identity, hash, info.LastWriteTimeUtc, info.Attributes);
    }

    internal bool Matches(string path, CancellationToken cancellation = default)
    {
        try { return this == Capture(path, out _, cancellation); }
        catch (OperationCanceledException) when (cancellation.IsCancellationRequested) { throw; }
        catch { return false; }
    }

    internal bool MatchesOpenFile(string path, Stream content)
    {
        try
        {
            content.Position = 0;
            return FileIdentity.Capture(path) == Identity &&
                FileContentHash.Capture(path, content, FileShare.Read | FileShare.Delete) == Hash &&
                File.GetLastWriteTimeUtc(path) == Modified && File.GetAttributes(path) == Attributes;
        }
        catch { return false; }
    }
}

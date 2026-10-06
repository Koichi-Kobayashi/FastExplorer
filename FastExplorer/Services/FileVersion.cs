using System.IO;

namespace FastExplorer.Services;

// 上書き確認中の保存も検出する。識別情報だけでは同じファイルへの編集を判別できない。
internal sealed record FileVersion(FileIdentity Identity, string Hash, DateTime Modified, FileAttributes Attributes)
{
    internal static FileVersion Capture(string path)
    {
        using var stream = File.OpenRead(path);
        var identity = FileIdentity.Capture(path) ?? throw new IOException("ファイルを識別できません。");
        return new(identity, FileContentHash.Capture(path, stream), File.GetLastWriteTimeUtc(path), File.GetAttributes(path));
    }

    internal bool Matches(string path)
    {
        try { return this == Capture(path); }
        catch { return false; }
    }
}

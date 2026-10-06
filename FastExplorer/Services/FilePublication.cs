using System.IO;

namespace FastExplorer.Services;

// 一時ファイルの作成中に保存・作成されたデータを、最後の反映で上書きしない。
internal sealed class FilePublication
{
    private readonly string _destination;
    private readonly FileVersion? _version;

    internal FilePublication(string destination, bool overwrite)
    {
        _destination = Path.GetFullPath(destination);
        FileTransfer.EnsureNoReparseAncestors(_destination);
        _version = overwrite && File.Exists(_destination) ? FileVersion.Capture(_destination) : null;
    }

    internal void EnsureUnchanged()
    {
        // 同じ識別情報でも、移動された親へリンクで到達している場合は上書きしない。
        FileTransfer.EnsureNoReparseAncestors(_destination);
        if (_version == null ? File.Exists(_destination) || Directory.Exists(_destination) : !_version.Matches(_destination))
            throw new IOException("作業中に保存先が変更されたため、上書きを中止しました。");
    }

    internal void Publish(string staging)
    {
        EnsureUnchanged();
        // 開始時に存在しなかったファイルは、上書き指定でも新規作成として反映する。
        File.Move(staging, _destination, overwrite: _version != null);
    }
}

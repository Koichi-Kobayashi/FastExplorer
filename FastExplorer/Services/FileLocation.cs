using System.IO;

namespace FastExplorer.Services;

// 項目のIDが同じでも、親を移動・再作成・リンク置換した場合は古い操作の対象にしない。
internal sealed class FileLocation
{
    private readonly List<(string Path, FileIdentity Entry, FileIdentity Target)> _parents = new();

    internal static FileLocation? CaptureParents(string path)
        => CaptureCore(path, allowMissing: false);

    internal static FileLocation? CaptureExistingParents(string path)
        => CaptureCore(path, allowMissing: true);

    private static FileLocation? CaptureCore(string path, bool allowMissing)
    {
        try
        {
            var location = new FileLocation();
            for (var parent = Path.GetDirectoryName(Path.TrimEndingDirectorySeparator(Path.GetFullPath(path)));
                 parent != null; parent = Path.GetDirectoryName(parent))
            {
                var entry = FileIdentity.Capture(parent);
                var target = FileIdentity.CaptureTarget(parent);
                if (allowMissing && entry == null && !Directory.Exists(parent) && !File.Exists(parent)) continue;
                if (entry == null || target == null) return null;
                location._parents.Add((parent, entry.Value, target.Value));
            }
            return location._parents.Count == 0 ? null : location;
        }
        catch { return null; }
    }

    internal bool IsCurrent
    {
        get
        {
            try
            {
                // 元から存在するリンクは使えるが、リンク自体とリンク先の双方が同じ必要がある。
                return _parents.All(parent => parent.Entry.Matches(parent.Path) &&
                    FileIdentity.CaptureTarget(parent.Path) == parent.Target);
            }
            catch { return false; }
        }
    }
}

using System.IO;
using Microsoft.Win32.SafeHandles;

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

    internal IDisposable? TryPinParents()
    {
        var pins = new ParentPins();
        try
        {
            // Pin from the root down so each subsequent open uses the verified parent.
            for (int i = _parents.Count - 1; i >= 0; i--)
            {
                var parent = _parents[i];
                bool isLink = parent.Entry != parent.Target;
                if (!pins.Add(parent.Path, parent.Entry, followLinks: false, shareWrite: !isLink) ||
                    (isLink && !pins.Add(parent.Path, parent.Target, followLinks: true, shareWrite: true)))
                {
                    pins.Dispose();
                    return null;
                }
            }
            return pins;
        }
        catch { pins.Dispose(); throw; }
    }

    private sealed class ParentPins : IDisposable
    {
        private readonly List<SafeFileHandle> _handles = new();

        internal bool Add(string path, FileIdentity expected, bool followLinks, bool shareWrite)
        {
            var handle = FileIdentity.OpenPinned(path, followLinks, shareWrite);
            _handles.Add(handle);
            return FileIdentity.CaptureHandle(handle) == expected;
        }

        public void Dispose()
        {
            for (int i = _handles.Count - 1; i >= 0; i--) _handles[i].Dispose();
        }
    }
}

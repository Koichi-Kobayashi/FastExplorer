using System.IO;
using System.ComponentModel;

namespace FastExplorer.Services;

// コマンドを受け付けた時点の木だけを削除する。リンク先は列挙せず、リンク自体を対象にする。
internal sealed class DeletionPlan
{
    private readonly List<(TransferSource Source, bool Directory)> _items = new();
    private readonly string _root;

    private DeletionPlan(string root) => _root = Path.TrimEndingDirectorySeparator(Path.GetFullPath(root));

    internal static DeletionPlan Capture(string path)
    {
        var plan = new DeletionPlan(path);
        foreach (var entry in Enumerate(plan._root))
            plan._items.Add((TransferSource.Capture([entry]).Single(), File.GetAttributes(entry).HasFlag(FileAttributes.Directory)));
        return plan;
    }

    private static IEnumerable<string> Enumerate(string path)
    {
        var attributes = File.GetAttributes(path);
        yield return path;
        if (attributes.HasFlag(FileAttributes.Directory) && !attributes.HasFlag(FileAttributes.ReparsePoint))
            foreach (var child in Directory.EnumerateFileSystemEntries(path))
                foreach (var entry in Enumerate(child)) yield return entry;
    }

    internal void Delete()
    {
        var leases = new Dictionary<string, CopyDeletionLease>(StringComparer.OrdinalIgnoreCase);
        try
        {
            foreach (var (source, directory) in _items)
            {
                if (!source.IsOriginal) throw new IOException("削除対象が変更されました。");
                var lease = CopyDeletionLease.OpenForDeletion(source.FullPath);
                leases.Add(source.FullPath, lease);
                if (lease.Identity != source.Identity || lease.IsDirectory != directory) throw new IOException("削除対象が置き換えられました。");
            }
            if (!Enumerate(_root).ToHashSet(StringComparer.OrdinalIgnoreCase).SetEquals(leases.Keys))
                throw new IOException("フォルダー内の項目が変更されたため、削除を中止しました。");
            foreach (var path in leases.Keys.OrderByDescending(path => path.Length).ToArray())
            {
                leases[path].DeleteSelectedItem();
                leases[path].Dispose();
                leases.Remove(path);
            }
        }
        catch (Win32Exception ex) { throw new IOException("削除対象を安全に処理できません。", ex); }
        finally { foreach (var lease in leases.Values) lease.Dispose(); }
    }
}

using System.IO;
using FastExplorer.Models;

namespace FastExplorer.Services;

internal sealed record PermanentDeleteSelection(List<FileSystemItem> Items);

internal sealed record DeleteTarget(string FullPath, string Name, bool IsDirectory, FileIdentity? Identity, FileLocation? Location)
{
    internal DeleteTarget(string path, string name, bool directory, FileIdentity? identity)
        : this(path, name, directory, identity, FileLocation.CaptureParents(path)) { }

    internal readonly record struct Selection(string FullPath, string Name, bool IsDirectory);

    internal static Selection[] Snapshot(IEnumerable<FileSystemItem> items)
        => items.Select(item => new Selection(item.FullPath, item.Name, item.IsDirectory)).ToArray();

    internal static DeleteTarget[] Capture(IEnumerable<FileSystemItem> items)
        => CaptureSelections(Snapshot(items));

    internal static DeleteTarget[] CaptureSelections(Selection[] selections, bool permanently = false)
    {
        if (!permanently)
            return selections.Select(item => new DeleteTarget(item.FullPath, item.Name, item.IsDirectory,
                FileIdentity.Capture(item.FullPath))).ToArray();

        var locations = new Dictionary<string, FileLocation?>(StringComparer.Ordinal);
        return selections.Select(item =>
        {
            var parent = Path.GetDirectoryName(Path.TrimEndingDirectorySeparator(Path.GetFullPath(item.FullPath)));
            FileLocation? location = null;
            if (parent != null && !locations.TryGetValue(parent, out location))
                locations.Add(parent, location = FileLocation.CaptureParents(item.FullPath));
            return new DeleteTarget(item.FullPath, item.Name, item.IsDirectory, FileIdentity.Capture(item.FullPath), location);
        }).ToArray();
    }

    internal bool IsOriginalItem => Location is { IsCurrent: true } && Identity is { } identity && identity.Matches(FullPath);
}

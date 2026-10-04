using FastExplorer.Models;

namespace FastExplorer.Services;

internal sealed record DeleteTarget(string FullPath, string Name, bool IsDirectory, FileIdentity? Identity)
{
    internal static DeleteTarget[] Capture(IEnumerable<FileSystemItem> items)
        => items.Select(item =>
        {
            var path = item.FullPath;
            return new DeleteTarget(path, item.Name, item.IsDirectory, FileIdentity.Capture(path));
        }).ToArray();

    internal bool IsOriginalItem => Identity is { } identity && identity.Matches(FullPath);
}

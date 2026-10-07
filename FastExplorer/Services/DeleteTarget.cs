using FastExplorer.Models;

namespace FastExplorer.Services;

internal sealed record DeleteTarget(string FullPath, string Name, bool IsDirectory, FileIdentity? Identity, FileLocation? ExpectedLocation = null)
{
    private readonly FileLocation? _location = ExpectedLocation ?? FileLocation.CaptureParents(FullPath);
    internal static DeleteTarget[] Capture(IEnumerable<FileSystemItem> items)
        => items.Select(item =>
        {
            var path = item.FullPath;
            return new DeleteTarget(path, item.Name, item.IsDirectory, FileIdentity.Capture(path));
        }).ToArray();

    internal bool IsOriginalItem => _location is { IsCurrent: true } && Identity is { } identity && identity.Matches(FullPath);
}

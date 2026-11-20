using FastExplorer.Models;

namespace FastExplorer.Services;

internal sealed record DeleteTarget(string FullPath, string Name, bool IsDirectory, FileIdentity? Identity, FileLocation? ExpectedLocation = null)
{
    private readonly FileLocation? _location = ExpectedLocation ?? FileLocation.CaptureParents(FullPath);

    internal readonly record struct Selection(string FullPath, string Name, bool IsDirectory);

    internal static Selection[] Snapshot(IEnumerable<FileSystemItem> items)
        => items.Select(item => new Selection(item.FullPath, item.Name, item.IsDirectory)).ToArray();

    internal static DeleteTarget[] Capture(IEnumerable<FileSystemItem> items)
        => CaptureSelections(Snapshot(items));

    internal static DeleteTarget[] CaptureSelections(Selection[] selections)
        => selections.Select(item => new DeleteTarget(item.FullPath, item.Name, item.IsDirectory,
            FileIdentity.Capture(item.FullPath))).ToArray();

    internal bool IsOriginalItem => _location is { IsCurrent: true } && Identity is { } identity && identity.Matches(FullPath);
}

using System.IO;

namespace FastExplorer.Services;

internal sealed record TransferSource(string FullPath, FileIdentity? Identity)
{
    private readonly FileLocation? _location = FileLocation.CaptureParents(FullPath);
    internal static TransferSource[] Capture(IEnumerable<string> paths)
    {
        var sources = new List<TransferSource>();
        foreach (var rawPath in paths.ToArray())
        {
            try
            {
                var path = Path.TrimEndingDirectorySeparator(Path.GetFullPath(rawPath));
                sources.Add(new(path, FileIdentity.Capture(path)));
            }
            catch { /* 無効な項目は、他の選択対象で代用せず処理しない。 */ }
        }
        return sources.ToArray();
    }

    internal bool IsOriginal => _location is { IsCurrent: true } && Identity is { } identity && identity.Matches(FullPath);
}

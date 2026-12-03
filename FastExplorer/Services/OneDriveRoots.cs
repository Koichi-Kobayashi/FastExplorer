using System.IO;
using FastExplorer.Helpers;

namespace FastExplorer.Services;

/// <summary>One shared read-only discovery for navigation and per-tab eligibility.</summary>
internal static class OneDriveRoots
{
    private static readonly Lazy<Task<IReadOnlyList<(string Name, string Path)>>> Roots =
        new(() => Task.Run(() => OneDriveFolders.GetFolders()));
    internal static Task<IReadOnlyList<(string Name, string Path)>> GetAsync() => Roots.Value;

    internal static bool CanContain(string? path) =>
        !string.IsNullOrWhiteSpace(path) && Path.IsPathFullyQualified(path) &&
        !path.StartsWith(@"\\", StringComparison.Ordinal) && !path.Contains("::", StringComparison.Ordinal);

    internal static bool Contains(string? path, IEnumerable<string> roots)
    {
        if (!CanContain(path)) return false;
        try
        {
            string current = Path.TrimEndingDirectorySeparator(Path.GetFullPath(path!));
            return roots.Any(root =>
            {
                var normalized = Path.TrimEndingDirectorySeparator(Path.GetFullPath(root));
                return current.Equals(normalized, StringComparison.OrdinalIgnoreCase) ||
                    current.StartsWith(Path.EndsInDirectorySeparator(normalized) ? normalized : normalized + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase);
            });
        }
        catch (Exception ex) when (ex is ArgumentException or NotSupportedException or IOException) { return false; }
    }
}

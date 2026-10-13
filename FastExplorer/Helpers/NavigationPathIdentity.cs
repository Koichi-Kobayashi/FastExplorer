using System.IO;

namespace FastExplorer.Helpers;

internal static class NavigationPathIdentity
{
    internal static string Normalize(string? path)
    {
        if (string.IsNullOrWhiteSpace(path)) return string.Empty;
        path = Environment.ExpandEnvironmentVariables(path.Trim());
        if (path.StartsWith("shell:", StringComparison.OrdinalIgnoreCase) ||
            path.StartsWith("tag:", StringComparison.OrdinalIgnoreCase)) return path;
        try { return Path.TrimEndingDirectorySeparator(Path.GetFullPath(path)); }
        catch (Exception ex) when (ex is ArgumentException or NotSupportedException or PathTooLongException)
        { return path.TrimEnd('\\', '/'); }
    }

    internal static bool Equals(string? left, string? right) =>
        string.Equals(Normalize(left), Normalize(right), StringComparison.OrdinalIgnoreCase);
}

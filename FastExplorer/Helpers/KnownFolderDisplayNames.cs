using System.Collections.ObjectModel;
using System.IO;
using System.Runtime.InteropServices;
using Microsoft.WindowsAPICodePack.Shell;

namespace FastExplorer.Helpers;

/// <summary>Matches actual Windows known-folder locations to the application's existing RESW names.</summary>
public static class KnownFolderDisplayNames
{
    // Resolve locations once per process; resolve labels on each use in the application's language.
    // No directory enumeration or existence check is needed, including for redirected locations.
    private static readonly Lazy<IReadOnlyDictionary<string, string>> Locations = new(ResolveLocations);
    public static IReadOnlyDictionary<string, string> Paths => Locations.Value;

    public static string GetPath(string resourceKey) => Paths.TryGetValue(resourceKey, out var path) ? path : string.Empty;

    public static bool TryGetDisplayName(string? path, out string displayName)
    {
        var key = FindResourceKey(path, Paths);
        displayName = key == null ? string.Empty : LocalizationHelper.GetString(key);
        return key != null;
    }

    internal static string? FindResourceKey(string? path, IReadOnlyDictionary<string, string> locations)
    {
        var normalized = Normalize(path);
        if (normalized == null) return null;
        foreach (var pair in locations)
            if (string.Equals(normalized, Normalize(pair.Value), StringComparison.OrdinalIgnoreCase)) return pair.Key;
        return null;
    }

    private static string? Normalize(string? path)
    {
        if (string.IsNullOrWhiteSpace(path) || !Path.IsPathFullyQualified(path)) return null;
        try { return Path.TrimEndingDirectorySeparator(Path.GetFullPath(path)); }
        catch (Exception exception) when (exception is ArgumentException or NotSupportedException or PathTooLongException)
        { return null; }
    }

    private static IReadOnlyDictionary<string, string> ResolveLocations()
    {
        var paths = new Dictionary<string, string>
        {
            ["Desktop"] = Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory, Environment.SpecialFolderOption.DoNotVerify),
            ["Documents"] = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments, Environment.SpecialFolderOption.DoNotVerify),
            ["Pictures"] = Environment.GetFolderPath(Environment.SpecialFolder.MyPictures, Environment.SpecialFolderOption.DoNotVerify),
            ["Music"] = Environment.GetFolderPath(Environment.SpecialFolder.MyMusic, Environment.SpecialFolderOption.DoNotVerify),
            ["Videos"] = Environment.GetFolderPath(Environment.SpecialFolder.MyVideos, Environment.SpecialFolderOption.DoNotVerify)
        };
        try
        {
            // Reuse the Shell API Code Pack already used for redirected Downloads in this app.
            using var downloads = KnownFolders.Downloads;
            paths["Downloads"] = downloads.Path;
        }
        catch (Exception exception) when (exception is COMException or ShellException or InvalidOperationException or IOException or UnauthorizedAccessException)
        {
            // An unresolved folder is not identified by guessing from a directory's name.
            System.Diagnostics.Trace.TraceWarning("Could not resolve Downloads known folder: {0}", exception.Message);
        }
        return new ReadOnlyDictionary<string, string>(paths);
    }
}

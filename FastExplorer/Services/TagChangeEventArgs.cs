namespace FastExplorer.Services;

/// <summary>Null keys mean that an older caller could not identify the changed tags.</summary>
public sealed class TagChangeEventArgs : EventArgs
{
    public IReadOnlyList<string>? Keys { get; }
    public IReadOnlyList<string>? Paths { get; }
    public TagChangeEventArgs(IEnumerable<string>? keys = null, IEnumerable<string>? paths = null)
    {
        Keys = keys?.Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
        Paths = paths?.Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
    }
    public bool AffectsSearch(string path) => path.StartsWith("tag:", StringComparison.OrdinalIgnoreCase) &&
        (Keys == null || Keys.Contains(path[4..].Trim(), StringComparer.OrdinalIgnoreCase));
}

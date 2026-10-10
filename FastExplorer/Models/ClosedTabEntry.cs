namespace FastExplorer.Models;

/// <summary>Runtime-only snapshot; never retains a closed tab's resources or file-operation Undo.</summary>
public sealed record ClosedTabEntry(string Path, string Title, bool WasRightPane, int OriginalIndex,
    string? GroupId, bool IsLocked, ViewMode ViewMode)
{
    public Guid HistoryId { get; } = Guid.NewGuid();
}

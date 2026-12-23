using System.Diagnostics;
using System.IO;

namespace FastExplorer.Services;

internal sealed record ConflictPath(string Source, string Destination);
internal sealed record ConflictChoice(string Answer, FileVersion? SourceVersion, FileVersion? DestinationVersion)
{
    internal static readonly ConflictChoice Skip = new("No", null, null);

    internal void Validate(string source, string destination, CancellationToken cancellation = default)
    {
        if (SourceVersion?.Matches(source, cancellation) != true || DestinationVersion?.Matches(destination, cancellation) != true)
            throw new IOException("比較後にファイルが変更されたため、処理を中止しました。");
    }
}

// Discovery is advisory. Publication always revalidates the actual files independently.
internal sealed class TransferConflicts
{
    internal const int EntryLimit = 512;
    internal const int ComparisonLimit = 32;
    internal List<ConflictPath> Paths { get; } = new();
    internal bool Complete { get; private set; } = true;
    internal bool Contains(ConflictPath path) => Paths.Any(item =>
        item.Source.Equals(path.Source, StringComparison.OrdinalIgnoreCase) &&
        item.Destination.Equals(path.Destination, StringComparison.OrdinalIgnoreCase));
    internal void Observe(ConflictPath path)
    {
        if (Contains(path)) return;
        // A newly appearing conflict invalidates the earlier exact count.
        Complete = false;
        Paths.Add(path);
    }

    internal static TransferConflicts Discover(IEnumerable<TransferItemResult> roots)
    {
        var result = new TransferConflicts();
        var clock = Stopwatch.StartNew();
        int visited = 0;
        bool Budget() => ++visited <= EntryLimit && clock.ElapsedMilliseconds < 150;
        void Visit(string source, string destination)
        {
            if (!Budget()) { result.Complete = false; return; }
            if (source.Equals(destination, StringComparison.OrdinalIgnoreCase)) return;
            try
            {
                var attributes = File.GetAttributes(source);
                if ((attributes & FileAttributes.ReparsePoint) != 0) { result.Complete = false; return; }
                if ((attributes & FileAttributes.Directory) == 0)
                {
                    if (File.Exists(destination)) result.Paths.Add(new(source, destination));
                }
                else if (Directory.Exists(destination))
                {
                    FileTransfer.EnsureNoReparseAncestors(destination);
                    foreach (var path in Directory.EnumerateFileSystemEntries(source))
                    {
                        Visit(path, Path.Combine(destination, Path.GetFileName(path)));
                        if (!result.Complete) break;
                    }
                }
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or ArgumentException)
            { result.Complete = false; }
        }
        foreach (var item in roots)
        {
            Visit(item.SourcePath, item.DestinationPath);
            if (!result.Complete) break;
        }
        return result;
    }
}

internal sealed record ConflictDetails(ConflictPath Path, long SourceSize, long DestinationSize,
    DateTime SourceModified, DateTime DestinationModified, ConflictChoice Snapshot)
{
    internal static ConflictDetails Capture(ConflictPath path) => Capture(path, default);

    internal static ConflictDetails Capture(ConflictPath path, CancellationToken cancellation)
    {
        var source = FileVersion.Capture(path.Source, out var from, cancellation);
        var destination = FileVersion.Capture(path.Destination, out var to, cancellation);
        var details = new ConflictDetails(path, from, to, source.Modified.ToLocalTime(), destination.Modified.ToLocalTime(),
            new("No", source, destination));
        details.Snapshot.Validate(path.Source, path.Destination, cancellation);
        return details;
    }
}

internal sealed class ConflictPrompt(FileTransferContext operation, string source, string destination)
{
    internal FileTransferContext Operation { get; } = operation;
    internal ConflictPath Current { get; } = new(source, destination);
    internal bool Multiple => Operation.Conflicts is { Paths.Count: > 1 };
    internal bool Single => Operation.Conflicts is { Complete: true, Paths.Count: 1 };
    // Constructed by the transfer worker before showing the UI; do not copy/search the entire result list for every row.
    internal IReadOnlyList<ConflictPath> KnownPending { get; } = GetKnownPending(operation, new(source, destination));
    internal IReadOnlyList<ConflictPath> Pending => KnownPending.Take(TransferConflicts.ComparisonLimit).ToArray();

    private static IReadOnlyList<ConflictPath> GetKnownPending(FileTransferContext operation, ConflictPath current)
    {
        var completed = operation.Items.Where(item => item.Status != TransferStatus.NotStarted)
            .Select(item => FileTransferContext.ChoiceKey(item.SourcePath, item.RequestedDestinationPath))
            .ToHashSet(StringComparer.OrdinalIgnoreCase);
        return new[] { current }.Concat(operation.Conflicts?.Paths ?? [])
            .Where(path => !completed.Contains(FileTransferContext.ChoiceKey(path.Source, path.Destination)))
            .DistinctBy(path => FileTransferContext.ChoiceKey(path.Source, path.Destination), StringComparer.OrdinalIgnoreCase)
            .Take(TransferConflicts.EntryLimit).ToArray();
    }
}

internal static class KeepBothName
{
    internal static string Candidate(string destination, int suffix)
    {
        var extension = Path.GetExtension(destination);
        var stem = Path.GetFileNameWithoutExtension(destination);
        var addition = $" ({suffix})";
        int available = 255 - extension.Length - addition.Length;
        if (available < 1) throw new IOException("拡張子が長すぎるため、両方保持の名前を作成できません。");
        if (stem.Length > available)
        {
            stem = stem[..available];
            if (char.IsHighSurrogate(stem[^1])) stem = stem[..^1];
        }
        return Path.Combine(Path.GetDirectoryName(destination)!, stem + addition + extension);
    }
}

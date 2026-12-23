using System.IO;
using FastExplorer.Models;

namespace FastExplorer.Services;

internal enum TransferKind { Copy, Move }
internal enum TransferStatus { NotStarted, Success, Skipped, Failed, Cancelled, RecoveryRequired, PartialSuccess }

internal sealed class TransferItemResult(string source, string destination, TransferKind kind)
{
    internal string SourcePath { get; } = source;
    internal string DestinationPath { get; set; } = destination;
    internal string RequestedDestinationPath { get; set; } = destination;
    internal TransferKind Kind { get; } = kind;
    internal TransferStatus Status { get; set; } = TransferStatus.NotStarted;
    internal Exception? Error { get; set; }
    internal IUndoableOperation? History { get; set; }
    internal List<TransferItemResult> Children { get; } = new();
}

// One instance per paste/drop (or standalone service call). Never shared with a later operation.
internal sealed class FileTransferContext
{
    private int _cancelled;
    private readonly List<TransferItemResult> _items = new();
    private readonly object _gate = new();
    internal Guid OperationId { get; } = Guid.NewGuid();
    internal bool OverwriteAll { get; set; }
    internal bool SkipAll { get; set; }
    internal bool RecordHistory { get; set; }
    internal TransferConflicts? Conflicts { get; private set; }
    internal Dictionary<string, ConflictChoice> Choices { get; } = new(StringComparer.OrdinalIgnoreCase);
    // Full source and destination identify a decision; two sources may share the same destination name.
    internal static string ChoiceKey(string source, string destination) => Path.GetFullPath(source) + "\0" + Path.GetFullPath(destination);
    internal void SetChoice(string source, string destination, ConflictChoice choice) => Choices[ChoiceKey(source, destination)] = choice;
    internal void DiscoverConflicts() => Conflicts ??= TransferConflicts.Discover(Items);
    internal void ObserveConflict(ConflictPath current)
    {
        // Only probe another bounded window when execution reaches an undiscovered conflict.
        // The in-progress parent of a merge is also NotStarted. Start at the actual child.
        if (Conflicts is { Complete: false } previous && !previous.Contains(current))
        {
            string key = ChoiceKey(current.Source, current.Destination);
            var remaining = Items.SkipWhile(item => !StringComparer.OrdinalIgnoreCase.Equals(key,
                ChoiceKey(item.SourcePath, item.RequestedDestinationPath)))
                .Where(item => item.Status == TransferStatus.NotStarted &&
                    !Choices.ContainsKey(ChoiceKey(item.SourcePath, item.RequestedDestinationPath)));
            Conflicts = TransferConflicts.Discover(remaining);
        }
        Conflicts?.Observe(current);
    }
    internal bool IsCancellationRequested => Volatile.Read(ref _cancelled) != 0;
    internal IReadOnlyList<TransferItemResult> Items { get { lock (_gate) return _items.ToArray(); } }
    internal void RequestCancellation() => Interlocked.Exchange(ref _cancelled, 1);
    internal void ThrowIfCancellationRequested()
    {
        if (IsCancellationRequested) throw new TransferCancelledException();
    }

    internal TransferItemResult Plan(string source, string destination, TransferKind kind)
    {
        var item = new TransferItemResult(source, destination, kind);
        lock (_gate) _items.Add(item);
        return item;
    }

    internal async Task<TransferItemResult> ExecuteAsync(TransferItemResult item, Func<Task> work)
    {
        // Pending items remain NotStarted; only an operation interrupted at a boundary is Cancelled.
        if (IsCancellationRequested) return item;
        try
        {
            await work().ConfigureAwait(false);
            item.Status = item.Children.Count == 0 || item.Children.All(child => child.Status == TransferStatus.Success)
                ? TransferStatus.Success
                : item.Children.All(child => child.Status == TransferStatus.Skipped)
                    ? TransferStatus.Skipped : TransferStatus.PartialSuccess;
        }
        catch (TransferSkippedException) { item.Status = TransferStatus.Skipped; }
        catch (TransferCancelledException) { item.Status = TransferStatus.Cancelled; }
        catch (FileRecoveryRequiredException error) { item.Status = TransferStatus.RecoveryRequired; item.Error = error; }
        catch (Exception error) { item.Status = TransferStatus.Failed; item.Error = error; }
        return item;
    }

    internal void AddHistory(UndoRedoService? service, string description)
    {
        var completed = Items.Where(item => item.Status == TransferStatus.Success && item.History != null)
            .Select(item => item.History!).ToArray();
        if (service != null && completed.Length > 0)
            service.AddOperation(completed.Length == 1 ? completed[0] : new BatchOperation(completed, description));
    }
}

internal sealed class TransferCancelledException : OperationCanceledException;
internal sealed class TransferSkippedException : Exception;
internal sealed class TransferIntoSubfolderException()
    : IOException("受け側のフォルダーは、送り側フォルダーのサブフォルダーです。");

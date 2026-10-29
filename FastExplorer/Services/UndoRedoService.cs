using FastExplorer.Models;

namespace FastExplorer.Services;

/// <summary>履歴を予約してからファイル操作を実行し、短いロックで完了を反映する。</summary>
public class UndoRedoService
{
    private readonly Stack<IUndoableOperation> _undoStack = new();
    private readonly Stack<IUndoableOperation> _redoStack = new();
    private readonly List<IUndoableOperation> _pendingAdditions = new();
    private readonly object _gate = new();
    private static readonly StaWorkScheduler Worker = new(1);
    private const int MaxHistorySize = 50;
    private volatile bool _isExecuting;
    private int _clearRevision;
    private TaskCompletionSource? _executionCompleted;

    public bool IsExecuting => _isExecuting;
    public Task CurrentOperation { get { lock (_gate) return _executionCompleted?.Task ?? Task.CompletedTask; } }
    public bool CanUndo { get { lock (_gate) return !_isExecuting && _undoStack.Count > 0; } }
    public bool CanRedo { get { lock (_gate) return !_isExecuting && _redoStack.Count > 0; } }

    public void AddOperation(IUndoableOperation operation)
    {
        if (operation == null) return;
        lock (_gate)
        {
            if (_isExecuting) _pendingAdditions.Add(operation);
            else AddCore(operation);
        }
    }

    private void AddCore(IUndoableOperation operation)
    {
        _undoStack.Push(operation);
        if (_undoStack.Count > MaxHistorySize)
        {
            var retained = _undoStack.Take(MaxHistorySize).Reverse().ToArray();
            _undoStack.Clear();
            foreach (var entry in retained) _undoStack.Push(entry);
        }
        _redoStack.Clear();
    }

    private (IUndoableOperation Operation, int Revision)? Reserve(bool redo)
    {
        lock (_gate)
        {
            var source = redo ? _redoStack : _undoStack;
            if (_isExecuting || source.Count == 0) return null;
            _isExecuting = true;
            _executionCompleted = new(TaskCreationOptions.RunContinuationsAsynchronously);
            return (source.Pop(), _clearRevision);
        }
    }

    private void Complete((IUndoableOperation Operation, int Revision) reserved, bool redo, bool succeeded)
    {
#if DEBUG
        int undoCount, redoCount;
#endif
        lock (_gate)
        {
            if (reserved.Revision == _clearRevision)
                (succeeded ? (redo ? _undoStack : _redoStack) : (redo ? _redoStack : _undoStack)).Push(reserved.Operation);
            // 新しい操作は、予約した操作の完了後に順番を保って積む。
            foreach (var operation in _pendingAdditions) AddCore(operation);
            _pendingAdditions.Clear();
            _isExecuting = false;
            _executionCompleted?.TrySetResult();
#if DEBUG
            undoCount = _undoStack.Count; redoCount = _redoStack.Count;
#endif
        }
#if DEBUG
        if (HistoryDiagnostics.Log.IsEnabled())
            HistoryDiagnostics.Record(Guid.Empty, "history.completed", detail: $"success={succeeded}; undoCount={undoCount}; redoCount={redoCount}; executing=False");
#endif
    }

    public bool Undo() => Execute(false);
    public bool Redo() => Execute(true);
    private bool Execute(bool redo)
    {
#if DEBUG
        using var diagnostic = HistoryDiagnostics.Begin(redo);
#endif
        if (Reserve(redo) is not { } reserved)
        {
#if DEBUG
            HistoryDiagnostics.Record(Guid.Empty, "history.rejected");
#endif
            return false;
        }
#if DEBUG
        HistoryDiagnostics.Record(Guid.Empty, "history.accepted");
#endif
        bool succeeded = false;
        try { return succeeded = redo ? reserved.Operation.Redo() : reserved.Operation.Undo(); }
        catch { return false; }
        finally { Complete(reserved, redo, succeeded); }
    }

    public Task<bool> UndoAsync() => ExecuteAsync(false);
    public Task<bool> RedoAsync() => ExecuteAsync(true);
    private async Task<bool> ExecuteAsync(bool redo)
    {
#if DEBUG
        using var diagnostic = HistoryDiagnostics.Begin(redo);
#endif
        if (Reserve(redo) is not { } reserved)
        {
#if DEBUG
            HistoryDiagnostics.Record(Guid.Empty, "history.rejected");
#endif
            return false;
        }
#if DEBUG
        HistoryDiagnostics.Record(Guid.Empty, "history.accepted");
#endif
        bool succeeded = false;
        // 破壊的な操作の途中ではキャンセルしない。完了まで予約を保持して重複実行を防ぐ。
        try { return succeeded = await Worker.RunAsync(() => redo ? reserved.Operation.Redo() : reserved.Operation.Undo()).ConfigureAwait(false); }
        catch { return false; }
        finally { Complete(reserved, redo, succeeded); }
    }

    public void Clear()
    {
        lock (_gate)
        {
            ++_clearRevision;
            _undoStack.Clear(); _redoStack.Clear(); _pendingAdditions.Clear();
        }
    }
}


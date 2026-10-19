namespace FastExplorer.Services;

/// <summary>Windowsの移動・サイズ変更ループ中は、重い一覧の反映を待機する。</summary>
internal static class UiInteractionGate
{
    private static readonly object Gate = new();
    private static TaskCompletionSource? _interaction;
    internal static bool IsActive { get { lock (Gate) return _interaction != null; } }
    internal static bool ProcessWindowMessage(int message)
    {
        if (message is not (0x0231 or 0x0232)) return false;
        SetActive(message == 0x0231);
        return true;
    }

    internal static void SetActive(bool active)
    {
        TaskCompletionSource? completed = null;
        lock (Gate)
        {
            if (active) _interaction ??= new(TaskCreationOptions.RunContinuationsAsynchronously);
            else { completed = _interaction; _interaction = null; }
        }
        completed?.TrySetResult();
    }

    internal static Task WaitAsync(CancellationToken ct = default)
    {
        lock (Gate) return _interaction?.Task.WaitAsync(ct) ?? Task.CompletedTask;
    }

    internal static Task<bool> TryWaitAsync(CancellationToken ct)
    {
        Task work;
        lock (Gate) work = _interaction?.Task ?? Task.CompletedTask;
        return TaskCancellation.TryWaitAsync(work, ct);
    }
}

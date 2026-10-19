namespace FastExplorer.Services;

/// <summary>Expected UI cancellation is a result, not a thrown exception. Shared work is never cancelled.</summary>
internal static class TaskCancellation
{
    internal static async Task<(bool Completed, T Value)> TryWaitAsync<T>(Task<T> work, CancellationToken token)
    {
        if (!await TryWaitAsync((Task)work, token).ConfigureAwait(false)) return (false, default!);
        return (true, await work.ConfigureAwait(false));
    }

    internal static async Task<bool> TryWaitAsync(Task work, CancellationToken token)
    {
        if (token.IsCancellationRequested) return false;
        if (!work.IsCompleted)
        {
            if (token.CanBeCanceled)
            {
                var cancelled = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
                using var registration = token.Register(static state => ((TaskCompletionSource<bool>)state!).TrySetResult(true), cancelled);
                if (await Task.WhenAny(work, cancelled.Task).ConfigureAwait(false) != work) return false;
            }
            else await Task.WhenAny(work).ConfigureAwait(false);
        }
        if (token.IsCancellationRequested || work.IsCanceled) return false;
        if (work.IsFaulted) await work.ConfigureAwait(false); // Real failures remain observable.
        return true;
    }
}

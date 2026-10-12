namespace FastExplorer.Services;

/// <summary>UIを占有せずシェル処理をSTAで実行し、実行中のスレッド数も制限する。</summary>
internal sealed class StaWorkScheduler(int concurrency)
{
    private readonly SemaphoreSlim slots = new(concurrency);
    internal async Task<T> RunAsync<T>(Func<T> work, CancellationToken ct = default)
    {
        await slots.WaitAsync(ct).ConfigureAwait(false);
        var completion = new TaskCompletionSource<T>(TaskCreationOptions.RunContinuationsAsynchronously);
        var thread = new Thread(() =>
        {
            try { ct.ThrowIfCancellationRequested(); completion.TrySetResult(work()); }
            catch (OperationCanceledException) when (ct.IsCancellationRequested) { completion.TrySetCanceled(ct); }
            catch (Exception ex) { completion.TrySetException(ex); }
            finally { slots.Release(); }
        }) { IsBackground = true, Name = "FastExplorer background shell work" };
        try { thread.SetApartmentState(ApartmentState.STA); thread.Start(); }
        catch { slots.Release(); throw; }
        _ = completion.Task.ContinueWith(t => _ = t.Exception, TaskContinuationOptions.OnlyOnFaulted);
        return await completion.Task.WaitAsync(ct).ConfigureAwait(false);
    }
}

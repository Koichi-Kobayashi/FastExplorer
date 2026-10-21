using FastExplorer.Models;

namespace FastExplorer.Services;

/// <summary>Bounded visible-demand cache. No timers and no enumeration of ItemsSource.</summary>
internal sealed class CloudStatusCache
{
    internal static readonly CloudStatusCache Shared = new();
    internal const int MaxPending = 128, MaxStates = 2048;
    private readonly object _gate = new();
    private readonly Dictionary<string, Entry> _entries = new(StringComparer.Ordinal);
    private readonly LinkedList<Entry> _queue = new();
    private readonly Lazy<StaDispatcherWorker> _worker = new(() => new());
    private readonly Func<string, CloudStatusResult> _read;
    private readonly Func<long> _clock;
    private bool _processing;
    private long _serial, _queries, _hits;
    internal event Action<string?, bool>? Invalidated;
    internal event Action? CapacityAvailable;
    private sealed class Entry(string path, long version)
    {
        internal readonly string Path = path;
        internal readonly long Version = version;
        internal long Expires = long.MaxValue;
        internal int Waiters;
        internal readonly Dictionary<CancellationToken, int> Tokens = new();
        internal LinkedListNode<Entry>? Node;
        internal readonly TaskCompletionSource<CloudStatusResult> Work = new(TaskCreationOptions.RunContinuationsAsynchronously);
    }
    internal readonly record struct Result(CloudStatusResult Status, long Version);
    internal CloudStatusCache(Func<string, CloudStatusResult>? read = null, Func<long>? clock = null)
    { _read = read ?? CloudStatusNative.Read; _clock = clock ?? (() => Environment.TickCount64); }

    internal async Task<Result?> GetAsync(string path, CancellationToken ct)
    {
        if (ct.IsCancellationRequested) return null;
        Entry entry; bool start = false;
        lock (_gate)
        {
            if (_entries.TryGetValue(path, out entry!) && entry.Expires > _clock()) _hits++;
            else
            {
                if (entry != null) _entries.Remove(path);
                if (_queue.Count >= MaxPending) return null;
                if (_entries.Count >= MaxStates)
                    foreach (var old in _entries.Values.Where(e => e.Waiters == 0 && e.Work.Task.IsCompleted).OrderBy(e => e.Expires).Take(64).ToArray())
                        _entries.Remove(old.Path);
                if (_entries.Count >= MaxStates) return null;
                entry = new(path, ++_serial); _entries[path] = entry;
                entry.Node = _queue.AddLast(entry);
                if (!_processing) { _processing = true; start = true; }
            }
            entry.Waiters++;
            entry.Tokens[ct] = entry.Tokens.GetValueOrDefault(ct) + 1;
        }
        if (start) _ = ProcessAsync();
        try
        {
            var pending = await TaskCancellation.TryWaitAsync(entry.Work.Task, ct).ConfigureAwait(false);
            if (!pending.Completed) return null;
            var status = pending.Value;
            return IsCurrent(path, entry.Version) ? new(status, entry.Version) : null;
        }
        finally
        {
            lock (_gate)
            {
                if (--entry.Tokens[ct] == 0) entry.Tokens.Remove(ct);
                if (--entry.Waiters == 0 && entry.Node != null)
                {
                    _queue.Remove(entry.Node); entry.Node = null;
                    if (_entries.TryGetValue(path, out var current) && ReferenceEquals(current, entry)) _entries.Remove(path);
                    entry.Work.TrySetCanceled();
                }
            }
        }
    }
    private async Task ProcessAsync()
    {
        while (true)
        {
            Entry entry;
            lock (_gate)
            {
                if (_queue.First == null) { _processing = false; return; }
                entry = _queue.First.Value; _queue.RemoveFirst(); entry.Node = null;
            }
            CloudStatusResult? result;
            try
            {
                result = await _worker.Value.RunAsync(() =>
                {
                    lock (_gate)
                        if (!entry.Tokens.Keys.Any(token => !token.IsCancellationRequested) || !IsCurrent(entry.Path, entry.Version))
                            return (CloudStatusResult?)null;
                    Interlocked.Increment(ref _queries);
                    return _read(entry.Path);
                }).ConfigureAwait(false);
            }
            catch (Exception ex) { result = CloudStatusResult.FromShell(entry.Path, ex.HResult, 0, 0); }
            if (result == null)
            {
                lock (_gate)
                    if (_entries.TryGetValue(entry.Path, out var current) && ReferenceEquals(current, entry)) _entries.Remove(entry.Path);
                entry.Work.TrySetCanceled();
                CapacityAvailable?.Invoke();
                continue;
            }
            lock (_gate) entry.Expires = _clock() + Lifetime(result);
            entry.Work.TrySetResult(result);
            CapacityAvailable?.Invoke();
        }
    }
    internal static int Lifetime(CloudStatusResult result) => result.Outcome != CloudStatusOutcome.Success ? 5000 :
        result.State is CloudItemState.PendingUpload or CloudItemState.PendingDownload or CloudItemState.Syncing or CloudItemState.Pending ? 2000 : 30000;
    internal bool IsCurrent(string path, long version)
    { lock (_gate) return _entries.TryGetValue(path, out var entry) && entry.Version == version && entry.Expires > _clock(); }
    internal void Invalidate(string? path, bool folder = false)
    {
        lock (_gate)
            foreach (var entry in _entries.Values.Where(e => path == null || (folder ? ShellOverlayCache.IsWithin(e.Path, path) : e.Path.Equals(path, StringComparison.OrdinalIgnoreCase))).ToArray())
            {
                _entries.Remove(entry.Path);
                if (entry.Node != null) { _queue.Remove(entry.Node); entry.Node = null; entry.Work.TrySetCanceled(); }
            }
        Invalidated?.Invoke(path, folder);
    }
    internal (int States, int Pending, long Queries, long Hits) Statistics
    { get { lock (_gate) return (_entries.Count, _queue.Count, _queries, _hits); } }

    internal bool HasCapacity
    {
        get
        {
            lock (_gate) return _queue.Count < MaxPending && (_entries.Count < MaxStates ||
                _entries.Values.Any(entry => entry.Waiters == 0 && entry.Work.Task.IsCompleted));
        }
    }
}

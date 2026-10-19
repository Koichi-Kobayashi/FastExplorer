using FastExplorer.Helpers;
using System.Diagnostics;
using System.Windows.Media.Imaging;
using System.Windows;
using System.Windows.Media;

namespace FastExplorer.Services;

/// <summary>Bounded, path-specific Shell state. Ordinary extension icons remain in AsyncIconCache.</summary>
internal sealed class ShellOverlayCache
{
    internal static readonly ShellOverlayCache Shared = new();
    internal const int MaxPending = 128, MaxStates = 2048;
    private const long MaxImageBytes = 32 * 1024 * 1024;
    private readonly object _gate = new();
    // Preserve spelling: case-sensitive directories may contain two different Shell identities.
    private readonly Dictionary<string, Entry> _states = new(StringComparer.Ordinal);
    private readonly LinkedList<Entry> _queue = new();
    private readonly Dictionary<RenderKey, CachedImage> _images = new();
    private readonly Queue<RenderKey> _imageOrder = new();
    private readonly Lazy<StaDispatcherWorker> _worker = new(() => new StaDispatcherWorker());
    private readonly Func<string, ShellOverlayNative.Descriptor> _query;
    private readonly Func<ShellOverlayNative.Descriptor, int, BitmapSource?> _render;
    private readonly Func<long> _clock;
    private long _sequence, _imageBytes, _calls;
    private bool _processing;
    internal event Action<string?>? Invalidated;

    internal readonly record struct Result(bool Success, int OverlaySlot, BitmapSource? Image, long Version);
    private readonly record struct RenderKey(int Base, int Overlay, int Pixels, int Dpi, string? Provider);
    private sealed record CachedImage(Task<BitmapSource?> Work, long Expires);
    private sealed class Entry(string path, long version)
    {
        internal readonly string Path = path;
        internal readonly long Version = version;
        internal readonly TaskCompletionSource<ShellOverlayNative.Descriptor> Completion = new(TaskCreationOptions.RunContinuationsAsynchronously);
        internal LinkedListNode<Entry>? Node;
        internal int Waiters;
        internal long Expires = long.MaxValue;
    }

    internal ShellOverlayCache(Func<string, ShellOverlayNative.Descriptor>? query = null,
        Func<ShellOverlayNative.Descriptor, int, BitmapSource?>? render = null, Func<long>? clock = null)
    {
        _query = query ?? IsolatedShellOverlay.Query;
        _render = render ?? Render;
        _clock = clock ?? (() => Environment.TickCount64);
    }

    internal async Task<Result> GetAsync(string path, int pixels, int dpi, CancellationToken cancellationToken)
    {
        if (cancellationToken.IsCancellationRequested) return default;
        Entry entry;
        bool start = false;
        lock (_gate)
        {
            if (!_states.TryGetValue(path, out entry!) || entry.Expires <= _clock())
            {
                if (entry != null) _states.Remove(path);
                if (_queue.Count >= MaxPending) return default; // visible clients retry, never an unbounded backlog
                TrimStates();
                if (_states.Count >= MaxStates) return default;
                entry = new(path, ++_sequence);
                _states[path] = entry;
                entry.Node = _queue.AddLast(entry);
                if (!_processing) { _processing = true; start = true; }
            }
            entry.Waiters++;
        }
        if (start) _ = ProcessQueueAsync();
        try
        {
            var pending = await TaskCancellation.TryWaitAsync(entry.Completion.Task, cancellationToken).ConfigureAwait(false);
            if (!pending.Completed) return default;
            var descriptor = pending.Value;
            if (!IsCurrent(path, entry.Version)) return default;
            if (!descriptor.Success || descriptor.OverlaySlot == 0)
                return new(descriptor.Success, descriptor.OverlaySlot, null, entry.Version);
            pixels = Math.Clamp(pixels, 16, 512);
            Task<BitmapSource?> image;
            var key = new RenderKey(descriptor.BaseIndex, descriptor.OverlaySlot, pixels, dpi, descriptor.ProviderKey);
            lock (_gate)
            {
                if (_images.TryGetValue(key, out var cached) && cached.Expires > _clock()) image = cached.Work;
                else
                {
                    if (cached != null) { _images.Remove(key); _imageBytes -= (long)pixels * pixels * 4; }
                    TrimImages((long)pixels * pixels * 4);
                    if (_images.Count >= 512 || _imageBytes + (long)pixels * pixels * 4 > MaxImageBytes) return default;
                    image = RenderAsync(descriptor, pixels);
                    _images[key] = new(image, _clock() + 30000);
                    _imageOrder.Enqueue(key);
                    _imageBytes += (long)pixels * pixels * 4;
                }
            }
            var rendering = await TaskCancellation.TryWaitAsync(image, cancellationToken).ConfigureAwait(false);
            if (!rendering.Completed) return default;
            var rendered = rendering.Value;
            if (rendered == null)
            {
                lock (_gate)
                    if (_images.TryGetValue(key, out var failed) && ReferenceEquals(failed.Work, image))
                    { _images.Remove(key); _imageBytes -= (long)pixels * pixels * 4; }
            }
            return IsCurrent(path, entry.Version) ? new(true, descriptor.OverlaySlot, rendered, entry.Version) : default;
        }
        finally
        {
            lock (_gate)
            {
                entry.Waiters--;
                // Navigated/closed/scrolled away before dispatch: remove the work, not only its UI continuation.
                if (entry.Waiters == 0 && entry.Node != null)
                {
                    _queue.Remove(entry.Node); entry.Node = null;
                    if (_states.TryGetValue(path, out var current) && ReferenceEquals(current, entry)) _states.Remove(path);
                    entry.Completion.TrySetResult(default);
                }
            }
        }
    }

    private async Task ProcessQueueAsync()
    {
        while (true)
        {
            Entry entry;
            lock (_gate)
            {
                if (_queue.First == null) { _processing = false; return; }
                entry = _queue.First.Value;
                _queue.RemoveFirst(); entry.Node = null;
            }
            ShellOverlayNative.Descriptor descriptor = default;
            try
            {
                descriptor = await _worker.Value.RunAsync(() =>
                {
                    lock (_gate)
                        if (entry.Waiters == 0 || !_states.TryGetValue(entry.Path, out var current) || !ReferenceEquals(current, entry)) return default;
                    Interlocked.Increment(ref _calls);
                    return _query(entry.Path);
                }).ConfigureAwait(false);
            }
            catch (Exception ex) { Trace.WriteLine($"Shell overlay query: {ex.Message}"); }
            lock (_gate) entry.Expires = _clock() + (descriptor.Success ? 5000 : 2000);
            entry.Completion.TrySetResult(descriptor);
        }
    }

    private async Task<BitmapSource?> RenderAsync(ShellOverlayNative.Descriptor descriptor, int pixels)
    {
        try
        {
            return await _worker.Value.RunAsync(() => _render(descriptor, pixels) is { } image ? AsyncIconCache.Normalize(image, pixels) : null).ConfigureAwait(false);
        }
        catch (Exception ex) { Trace.WriteLine($"Shell overlay image: {ex.Message}"); return null; }
    }

    private static BitmapSource? Render(ShellOverlayNative.Descriptor descriptor, int pixels)
    {
        if (descriptor.Badge is { } badge)
        {
            // The base is explicitly requested without ADDOVERLAYS. Never paint over a Shell composite.
            int imageList = pixels <= 16 ? 1 : pixels <= 32 ? 0 : pixels <= 48 ? 2 : 4;
            var normal = descriptor.Isolated ? IsolatedShellOverlay.Render(descriptor, pixels)
                : ShellImageList.GetIcon(imageList, descriptor.BaseIndex, pixels) ?? descriptor.Composite;
            if (normal == null) return null;
            var visual = new DrawingVisual();
            using (var drawing = visual.RenderOpen())
            {
                drawing.DrawImage(normal, new Rect(0, 0, pixels, pixels));
                double size = pixels <= 32 ? pixels : 16 + pixels * 5.0 / 16;
                drawing.DrawImage(badge, new Rect(0, pixels - size, size, size));
            }
            var result = new RenderTargetBitmap(pixels, pixels, 96, 96, PixelFormats.Pbgra32);
            result.Render(visual); result.Freeze(); return result;
        }
        // A: Shell-composited HICON. B: for larger sizes, ask Shell's own ImageList to compose
        // the base image and the returned overlay mask. No custom badge positioning or double overlay.
        if (descriptor.Isolated) return IsolatedShellOverlay.Render(descriptor, pixels);
        if (pixels <= 32 && descriptor.Composite != null) return descriptor.Composite;
        int list = pixels <= 16 ? 1 : pixels <= 32 ? 0 : pixels <= 48 ? 2 : 4;
        return ShellImageList.GetIcon(list, descriptor.BaseIndex, pixels, descriptor.OverlaySlot) ?? descriptor.Composite;
    }

    internal bool IsCurrent(string path, long version)
    {
        lock (_gate) return _states.TryGetValue(path, out var entry) && entry.Version == version && entry.Expires > _clock();
    }

    internal static bool IsWithin(string identity, string? folder)
    {
        if (string.IsNullOrEmpty(folder)) return true;
        var prefix = folder.TrimEnd('\\', '/') + "\\";
        return identity.Equals(folder.TrimEnd('\\', '/'), StringComparison.OrdinalIgnoreCase) || identity.StartsWith(prefix, StringComparison.OrdinalIgnoreCase);
    }

    internal void InvalidateFolder(string? folder)
    {
        lock (_gate)
        {
            foreach (var path in _states.Keys.Where(p => IsWithin(p, folder)).ToArray())
            {
                var entry = _states[path];
                _states.Remove(path);
                if (entry.Node != null) { _queue.Remove(entry.Node); entry.Node = null; entry.Completion.TrySetResult(default); }
            }
            // Composite pixels are shared, independent of a file's state. Retain ordinary icon caches.
        }
        Invalidated?.Invoke(folder);
    }

    private void TrimStates()
    {
        if (_states.Count < MaxStates) return;
        foreach (var entry in _states.Values.Where(e => e.Waiters == 0 && e.Completion.Task.IsCompleted).OrderBy(e => e.Expires).Take(64).ToArray())
            _states.Remove(entry.Path);
        // Running requests are bounded by the queue and visible demand, so no active entry is evicted.
    }

    private void TrimImages(long incoming)
    {
        if (_imageOrder.Count > 1024)
        {
            // Expired/failed entries can be reinserted under the same key. Bound that bookkeeping too.
            _imageOrder.Clear();
            foreach (var key in _images.Keys) _imageOrder.Enqueue(key);
        }
        for (int i = _imageOrder.Count; i > 0 && (_imageBytes + incoming > MaxImageBytes || _images.Count >= 512); i--)
        {
            var key = _imageOrder.Dequeue();
            if (!_images.TryGetValue(key, out var cached)) continue;
            if (!cached.Work.IsCompleted) { _imageOrder.Enqueue(key); continue; }
            _images.Remove(key); _imageBytes -= (long)key.Pixels * key.Pixels * 4;
        }
    }

    internal (int States, int Pending, int Images, long ImageBytes, long Queries) Statistics
    { get { lock (_gate) return (_states.Count, _queue.Count, _images.Count, _imageBytes, Interlocked.Read(ref _calls)); } }
}

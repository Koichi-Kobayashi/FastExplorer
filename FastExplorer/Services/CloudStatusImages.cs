using System.Windows.Media.Imaging;
using FastExplorer.Models;

namespace FastExplorer.Services;

internal sealed class CloudStatusImages
{
    internal static readonly CloudStatusImages Shared = new();
    private readonly object _gate = new();
    private readonly Lazy<StaDispatcherWorker> _worker = new(() => new());
    private readonly Dictionary<(string Reference, int Pixels, int Dpi, string Theme), (Task<BitmapSource?> Work, long Expires)> _images = new();
    private readonly Dictionary<(CloudItemState State, string Theme), (Task<string?> Work, long Expires)> _references = new();
    internal async Task<BitmapSource?> GetAsync(CloudItemState state, int pixels, int dpi, string theme)
    {
        if (state is CloudItemState.Unknown or CloudItemState.None) return null;
        pixels = Math.Clamp(pixels, 12, 64);
        try
        {
            Task<string?> referenceWork;
            lock (_gate)
            {
                var key = (state, theme);
                if (!_references.TryGetValue(key, out var entry) || entry.Expires <= Environment.TickCount64)
                {
                    if (_references.Count >= 64)
                        foreach (var old in _references.Where(e => e.Value.Work.IsCompleted).Select(e => e.Key).Take(16).ToArray()) _references.Remove(old);
                    if (_references.Count >= 64) return null;
                    entry = (_worker.Value.RunAsync(() => CloudStatusNative.ImageReference((uint)state)), Environment.TickCount64 + 60000);
                    _references[key] = entry;
                }
                referenceWork = entry.Work;
            }
            var reference = await referenceWork.ConfigureAwait(false);
            if (string.IsNullOrWhiteSpace(reference)) return null;
            Task<BitmapSource?> imageWork;
            lock (_gate)
            {
                var key = (reference, pixels, dpi, theme);
                if (!_images.TryGetValue(key, out var entry) || entry.Expires <= Environment.TickCount64)
                {
                    // At most 128 small, frozen images (~2 MB). Never evict in-flight work.
                    if (_images.Count >= 128)
                        foreach (var old in _images.Where(e => e.Value.Work.IsCompleted).Select(e => e.Key).Take(32).ToArray()) _images.Remove(old);
                    if (_images.Count >= 128) return null;
                    entry = (_worker.Value.RunAsync(() => CloudStatusNative.LoadImage(reference, pixels)), Environment.TickCount64 + 60000);
                    _images[key] = entry;
                }
                imageWork = entry.Work;
            }
            return await imageWork.ConfigureAwait(false);
        }
        catch { return null; }
    }
    internal int Count { get { lock (_gate) return _images.Count; } }
}

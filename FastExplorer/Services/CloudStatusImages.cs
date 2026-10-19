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
        try
        {
            Task<string?> work;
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
                work = entry.Work;
            }
            var reference = await work.ConfigureAwait(false);
            return reference == null ? null : await GetReferenceAsync(reference, pixels, dpi, theme).ConfigureAwait(false);
        }
        catch { return null; }
    }
    internal async Task<BitmapSource?> GetReferenceAsync(string reference, int pixels, int dpi, string theme)
    {
        if (!CloudStatusPresentationNative.ValidReference(reference)) return null;
        pixels = Math.Clamp(pixels, 12, 64);
        try
        {
            Task<BitmapSource?> work;
            lock (_gate)
            {
                var key = (reference, pixels, dpi, theme);
                if (!_images.TryGetValue(key, out var entry) || entry.Expires <= Environment.TickCount64)
                {
                    // Bound memory and pending image work; never evict an in-flight request.
                    if (_images.Count >= 128)
                        foreach (var old in _images.Where(e => e.Value.Work.IsCompleted).Select(e => e.Key).Take(32).ToArray()) _images.Remove(old);
                    if (_images.Count >= 128) return null;
                    entry = (_worker.Value.RunAsync(() => CloudStatusNative.LoadImage(reference, pixels)), Environment.TickCount64 + 60000);
                    _images[key] = entry;
                }
                work = entry.Work;
            }
            return await work.ConfigureAwait(false);
        }
        catch { return null; }
    }
    internal Task<BitmapSource[]?> GetPresentationAsync(CloudStatusPresentation? presentation, int pixels, int dpi, string theme) =>
        LoadPresentationAsync(presentation, reference => GetReferenceAsync(reference, pixels, dpi, theme));

    internal static async Task<BitmapSource[]?> LoadPresentationAsync(CloudStatusPresentation? presentation, Func<string, Task<BitmapSource?>> load)
    {
        if (presentation is not { Outcome: CloudPresentationOutcome.Success, Badges.Count: > 0 and <= 33 }) return null;
        try
        {
            var images = new List<BitmapSource>();
            foreach (var badge in presentation.Badges)
            {
                if (!CloudStatusPresentationNative.ValidReference(badge.ImageReference) ||
                    await load(badge.ImageReference).ConfigureAwait(false) is not { IsFrozen: true } image) return null;
                images.Add(image);
            }
            return images.ToArray(); // Commit the entire ordered composition, never a partial/custom-only strip.
        }
        catch { return null; }
    }
    internal int Count { get { lock (_gate) return _images.Count; } }
}

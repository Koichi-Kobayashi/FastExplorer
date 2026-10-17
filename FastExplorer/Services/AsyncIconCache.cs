using System.Collections.Concurrent;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;

namespace FastExplorer.Services;

/// <summary>先に代替画像を返し、STAで取得した画像を表示中の画像へ反映する。</summary>
internal static class AsyncIconCache
{
    private static readonly StaDispatcherWorker Worker = new();
    private static readonly ConcurrentDictionary<string, Entry> Entries = new(StringComparer.OrdinalIgnoreCase);
    private static readonly ConcurrentDictionary<int, BitmapSource> Placeholders = new();
    private static readonly ConcurrentQueue<string> Order = new();
    private static long _reservedBytes;
    internal static Func<string, int, ImageSource?>? DecoderOverride { get; set; }

    private sealed class Entry(Func<ImageSource?> decode, int size)
    {
        internal readonly Lazy<Task<BitmapSource>> Image = new(() => LoadAsync(decode, size));
        internal readonly object Gate = new();
        internal readonly Dictionary<Dispatcher, WeakReference<WriteableBitmap>> Displays = new();
        internal readonly int Weight = size * size * 4;
    }

    internal static ImageSource Get(string key, int size, Func<ImageSource?> decode)
    {
        var hook = DecoderOverride;
        if (!Entries.TryGetValue(key, out var entry))
        {
            var candidate = new Entry(hook == null ? decode : () => hook(key, size), size);
            entry = Entries.GetOrAdd(key, candidate);
            if (ReferenceEquals(entry, candidate))
            {
                Interlocked.Add(ref _reservedBytes, entry.Weight);
                Order.Enqueue(key);
                TrimCache();
            }
        }
        var work = entry.Image.Value;
        if (work.IsCompletedSuccessfully) return work.Result;
        var placeholder = Placeholder(size);
        var dispatcher = Dispatcher.FromThread(Thread.CurrentThread);
        if (dispatcher == null || dispatcher.HasShutdownStarted) return placeholder;
        lock (entry.Gate)
        {
            if (entry.Displays.TryGetValue(dispatcher, out var reference) && reference.TryGetTarget(out var existing)) return existing;
            var display = new WriteableBitmap(placeholder);
            var weak = new WeakReference<WriteableBitmap>(display);
            entry.Displays[dispatcher] = weak;
            _ = PublishAsync(work, weak, dispatcher, size);
            return display;
        }
    }

    private static async Task<BitmapSource> LoadAsync(Func<ImageSource?> decode, int size)
    {
        try
        {
            return await Worker.RunAsync(() =>
            {
                if (decode() is not BitmapSource image) return Placeholder(size);
                return Normalize(image, size);
            }).ConfigureAwait(false);
        }
        catch { return Placeholder(size); }
    }

    private static async Task PublishAsync(Task<BitmapSource> work, WeakReference<WriteableBitmap> weak, Dispatcher dispatcher, int size)
    {
        try
        {
            var image = await work.ConfigureAwait(false);
            if (dispatcher.HasShutdownStarted || !weak.TryGetTarget(out _)) return;
            var pixels = new byte[size * size * 4];
            image.CopyPixels(pixels, size * 4, 0);
            bool published;
            do
            {
                await UiInteractionGate.WaitAsync().ConfigureAwait(false);
                if (dispatcher.HasShutdownStarted) return;
                published = await dispatcher.InvokeAsync(() =>
                {
                    if (UiInteractionGate.IsActive) return false;
                    if (weak.TryGetTarget(out var display) && !display.IsFrozen)
                        display.WritePixels(new Int32Rect(0, 0, size, size), pixels, size * 4, 0);
                    return true;
                }, DispatcherPriority.Background);
            } while (!published);
        }
        catch (OperationCanceledException) { }
        catch (InvalidOperationException) when (dispatcher.HasShutdownStarted) { }
    }

    private static BitmapSource Placeholder(int size) => Placeholders.GetOrAdd(size, dimension =>
    {
        var pixels = new byte[dimension * dimension * 4];
        for (int y = dimension / 8; y < dimension * 7 / 8; y++)
            for (int x = dimension / 4; x < dimension * 3 / 4; x++)
            {
                int offset = (y * dimension + x) * 4;
                pixels[offset] = 190; pixels[offset + 1] = 190; pixels[offset + 2] = 190; pixels[offset + 3] = 255;
            }
        var bitmap = BitmapSource.Create(dimension, dimension, 96, 96, PixelFormats.Pbgra32, null, pixels, dimension * 4);
        bitmap.Freeze(); return bitmap;
    });

    internal static Task WaitForIdleAsync() => Task.WhenAll(Entries.Values.Where(e => e.Image.IsValueCreated).Select(e => e.Image.Value));
    internal static BitmapSource Fallback(int size) => Placeholder(size);

    internal static BitmapSource Normalize(BitmapSource image, int size)
    {
        if (image.PixelWidth != size || image.PixelHeight != size)
            image = new TransformedBitmap(image, new ScaleTransform((double)size / image.PixelWidth, (double)size / image.PixelHeight));
        if (image.Format != PixelFormats.Pbgra32) image = new FormatConvertedBitmap(image, PixelFormats.Pbgra32, null, 0);
        image.Freeze();
        return image;
    }

    private static void TrimCache()
    {
        // 初回表示に長い掃除を混ぜず、取得済みの古いキャッシュだけを少しずつ捨てる。
        for (int i = 0; i < 8 && (Entries.Count > 2048 || Volatile.Read(ref _reservedBytes) > 64 * 1024 * 1024); i++)
        {
            if (!Order.TryDequeue(out var key)) break;
            if (!Entries.TryGetValue(key, out var entry)) continue;
            if (!entry.Image.IsValueCreated || !entry.Image.Value.IsCompleted) { Order.Enqueue(key); continue; }
            if (Entries.TryRemove(key, out var removed)) Interlocked.Add(ref _reservedBytes, -removed.Weight);
        }
    }
}

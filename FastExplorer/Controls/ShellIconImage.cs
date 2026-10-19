using FastExplorer.Models;
using FastExplorer.Services;
using System.ComponentModel;
using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Threading;

namespace FastExplorer.Controls;

/// <summary>A normal icon binding with a viewport-limited, asynchronously replaced Shell composite.</summary>
public sealed class ShellIconImage : FrameworkElement
{
    // Image.Source has AffectsMeasure metadata. Replacing 100 visible sources can otherwise
    // repeatedly measure an entire non-virtualized 10,000-item WrapPanel. These fixed-size
    // icons only need a repaint; both the ordinary bitmap and the composite use this surface.
    private static readonly DependencyProperty SourceProperty = DependencyProperty.Register(nameof(Source), typeof(ImageSource), typeof(ShellIconImage), new FrameworkPropertyMetadata(null, FrameworkPropertyMetadataOptions.AffectsRender));
    public ImageSource? Source { get => (ImageSource?)GetValue(SourceProperty); private set => SetValue(SourceProperty, value); }
    public static readonly DependencyProperty ItemProperty = DependencyProperty.Register(nameof(Item), typeof(FileSystemItem), typeof(ShellIconImage), new PropertyMetadata(null, ItemChanged));
    public static readonly DependencyProperty FallbackSourceProperty = DependencyProperty.Register(nameof(FallbackSource), typeof(ImageSource), typeof(ShellIconImage), new PropertyMetadata(null, FallbackChanged));
    public FileSystemItem? Item { get => (FileSystemItem?)GetValue(ItemProperty); set => SetValue(ItemProperty, value); }
    public ImageSource? FallbackSource { get => (ImageSource?)GetValue(FallbackSourceProperty); set => SetValue(FallbackSourceProperty, value); }

    private readonly ShellOverlayCache _cache;
    private Viewport? _viewport;
    private FileSystemItem? _observed;
    private CancellationTokenSource? _request;
    private long _revision, _version, _retryAt;
    private int _pixels, _dpi;
    private bool _composite;
    private string? _displayedPath;

    public ShellIconImage() : this(ShellOverlayCache.Shared) { }
    internal ShellIconImage(ShellOverlayCache cache)
    {
        _cache = cache;
        Loaded += (_, _) => Attach();
        Unloaded += (_, _) => { _viewport?.Remove(this); _viewport = null; Observe(null); Reset(); };
        IsVisibleChanged += (_, _) => { if (!IsVisible) Reset(); _viewport?.Dirty(); };
        SizeChanged += (_, _) => { Reset(keepImage: true); _viewport?.Dirty(); };
    }

    protected override Size MeasureOverride(Size availableSize) => new(double.IsNaN(Width) ? 32 : Width, double.IsNaN(Height) ? 32 : Height);
    protected override void OnRender(DrawingContext drawingContext)
    {
        base.OnRender(drawingContext);
        if (Source is not { } source || source.Width <= 0 || source.Height <= 0) return;
        double scale = Math.Min(RenderSize.Width / source.Width, RenderSize.Height / source.Height);
        var size = new Size(source.Width * scale, source.Height * scale);
        drawingContext.DrawImage(source, new Rect(new Point((RenderSize.Width - size.Width) / 2, (RenderSize.Height - size.Height) / 2), size));
    }

    private static void ItemChanged(DependencyObject sender, DependencyPropertyChangedEventArgs e)
    {
        var image = (ShellIconImage)sender;
        image.Observe(image.IsLoaded ? image.Item : null);
        image.Reset(keepImage: true); image._viewport?.Dirty();
    }
    private static void FallbackChanged(DependencyObject sender, DependencyPropertyChangedEventArgs e)
    {
        var image = (ShellIconImage)sender;
        if (!image._composite) image.Source = image.FallbackSource;
    }
    protected override void OnDpiChanged(DpiScale oldDpi, DpiScale newDpi)
    { base.OnDpiChanged(oldDpi, newDpi); Reset(keepImage: true); _viewport?.Dirty(); }

    private void Attach()
    {
        Observe(Item);
        FrameworkElement host = this;
        for (DependencyObject? parent = VisualTreeHelper.GetParent(this); parent != null; parent = VisualTreeHelper.GetParent(parent))
        {
            if (parent is FrameworkElement element) host = element;
            if (parent is ScrollContentPresenter) break;
        }
        _viewport = Viewport.For(host);
        _viewport.Add(this);
    }
    private void Observe(FileSystemItem? item)
    {
        if (ReferenceEquals(item, _observed)) return;
        if (_observed != null) _observed.PropertyChanged -= ItemUpdated;
        _observed = item;
        if (_observed != null) _observed.PropertyChanged += ItemUpdated;
    }
    private void ItemUpdated(object? sender, PropertyChangedEventArgs e)
    {
        if (string.IsNullOrEmpty(e.PropertyName) || e.PropertyName is nameof(FileSystemItem.FullPath) or nameof(FileSystemItem.IconItem))
        { Reset(keepImage: true); _viewport?.Dirty(); }
    }

    internal void Reset(bool keepImage = false)
    {
        _revision++; _version = 0; _retryAt = 0;
        var request = _request; _request = null; request?.Cancel();
        // Refresh the same row without flashing its ordinary icon between Shell results.
        // Recycled/renamed rows must still discard another path's image immediately.
        if (keepImage && _displayedPath != null && string.Equals(_displayedPath, Item?.FullPath, StringComparison.Ordinal)) return;
        _composite = false;
        _displayedPath = null;
        if (!ReferenceEquals(Source, FallbackSource)) Source = FallbackSource;
    }

    internal void UpdateViewport(bool visible)
    {
        if (!visible || !IsLoaded || !IsVisible) { if (_request != null || _composite) Reset(); return; }
        var item = Item;
        // Discovery devices have their own Shell image factory. Actual UNC file/folder rows still participate.
        if (item == null || item.IsNetworkResource || string.IsNullOrWhiteSpace(item.FullPath)) return;
        string path = item.FullPath;
        var scale = VisualTreeHelper.GetDpi(this);
        int pixels = Math.Clamp((int)Math.Ceiling(Math.Max(ActualWidth * scale.DpiScaleX, ActualHeight * scale.DpiScaleY)), 16, 512);
        int dpi = (int)Math.Round(scale.PixelsPerInchX);
        if (_pixels != pixels || _dpi != dpi) { Reset(keepImage: true); _pixels = pixels; _dpi = dpi; }
        if (_request != null || Environment.TickCount64 < _retryAt || (_version != 0 && _cache.IsCurrent(path, _version))) return;
        Reset(keepImage: true);
        var cancellation = new CancellationTokenSource(TimeSpan.FromSeconds(3));
        _request = cancellation;
        _ = FetchAsync(path, pixels, dpi, _revision, cancellation);
    }

    private async Task FetchAsync(string path, int pixels, int dpi, long revision, CancellationTokenSource cancellation)
    {
        try
        {
            var result = await _cache.GetAsync(path, pixels, dpi, cancellation.Token);
            if (!await UiInteractionGate.TryWaitAsync(cancellation.Token))
            { if (revision == _revision) ShowFallbackAfterFailure(); return; }
            if (cancellation.IsCancellationRequested || revision != _revision || !IsLoaded || !IsVisible || Item?.FullPath != path) return;
            if (result.Success && _cache.IsCurrent(path, result.Version))
            {
                _version = result.Version;
                _composite = result.Image != null;
                _displayedPath = path;
                Source = result.Image ?? FallbackSource;
            }
            else ShowFallbackAfterFailure();
        }
        catch (OperationCanceledException) { if (revision == _revision) ShowFallbackAfterFailure(); }
        catch (Exception ex) { System.Diagnostics.Trace.WriteLine($"Shell icon display: {ex.Message}"); if (revision == _revision) ShowFallbackAfterFailure(); }
        finally
        {
            if (ReferenceEquals(_request, cancellation)) _request = null;
            cancellation.Dispose();
        }
    }

    private void ShowFallbackAfterFailure()
    {
        _retryAt = Environment.TickCount64 + 2000;
        _composite = false; _displayedPath = null;
        Source = FallbackSource;
    }

    /// <summary>One observer per viewport, not 10,000 LayoutUpdated/timer subscriptions.</summary>
    private sealed class Viewport
    {
        private static readonly ConditionalWeakTable<FrameworkElement, Viewport> Viewports = new();
        private readonly FrameworkElement _host;
        private readonly HashSet<ShellIconImage> _images = new();
        private readonly HashSet<ShellIconImage> _visible = new();
        private readonly Dictionary<ShellOverlayCache, int> _caches = new();
        private readonly DispatcherTimer _timer;
        private bool _dirty = true;
        private ShellIconImage[]? _scan;
        private int _scanIndex;
        internal static Viewport For(FrameworkElement host) => Viewports.GetValue(host, h => new(h));
        private Viewport(FrameworkElement host)
        {
            _host = host;
            _timer = new DispatcherTimer(DispatcherPriority.Background, host.Dispatcher) { Interval = TimeSpan.FromMilliseconds(250) };
            _timer.Tick += (_, _) => Update();
        }
        internal void Add(ShellIconImage image)
        {
            if (_images.Count == 0)
            {
                _host.LayoutUpdated += LayoutChanged;
                _timer.Start();
            }
            if (_images.Add(image))
            {
                if (!_caches.TryGetValue(image._cache, out int count)) image._cache.Invalidated += Invalidated;
                _caches[image._cache] = count + 1;
            }
            Dirty();
        }
        internal void Remove(ShellIconImage image)
        {
            if (_images.Remove(image) && _caches.TryGetValue(image._cache, out int count))
            {
                if (count == 1) { image._cache.Invalidated -= Invalidated; _caches.Remove(image._cache); }
                else _caches[image._cache] = count - 1;
            }
            _visible.Remove(image);
            if (_images.Count != 0) return;
            _timer.Stop(); _host.LayoutUpdated -= LayoutChanged;
        }
        internal void Dirty() => _dirty = true;
        private void LayoutChanged(object? sender, EventArgs e) => Dirty();
        private void Invalidated(string? folder)
        {
            if (!_host.Dispatcher.CheckAccess()) { _host.Dispatcher.BeginInvoke(DispatcherPriority.Background, new Action(() => Invalidated(folder))); return; }
            foreach (var image in _images)
                if (image.Item is { } item && ShellOverlayCache.IsWithin(item.FullPath, folder)) image.Reset(keepImage: true);
            Dirty();
        }
        private void Update()
        {
            if (!_host.IsVisible)
            {
                foreach (var image in _visible) image.UpdateViewport(false);
                _visible.Clear(); _dirty = true; return;
            }
            if (_dirty)
            {
                if (_scan == null)
                { _dirty = false; _scan = _images.ToArray(); _scanIndex = 0; ScanSlice(); }
            }
            // TTL refresh only for intersecting pixels, including non-virtualized WrapPanel modes.
            foreach (var image in _visible) image.UpdateViewport(true);
        }

        private void ScanSlice()
        {
            if (_scan == null) return;
            if (!_host.IsVisible || _images.Count == 0) { _scan = null; return; }
            var viewport = new Rect(_host.RenderSize);
            var watch = System.Diagnostics.Stopwatch.StartNew();
            // A normal WrapPanel can realize 10,000 images. Even geometry checks must yield to
            // input; never perform a complete TransformToAncestor pass in a single UI callback.
            do
            {
                var image = _scan[_scanIndex++];
                if (!_images.Contains(image)) continue;
                bool visible = false;
                if (image.IsVisible && image.ActualWidth > 0 && image.ActualHeight > 0)
                {
                    try { visible = image.TransformToAncestor(_host).TransformBounds(new Rect(image.RenderSize)).IntersectsWith(viewport); }
                    catch (InvalidOperationException) { }
                }
                if (visible) { _visible.Add(image); image.UpdateViewport(true); }
                else { _visible.Remove(image); image.UpdateViewport(false); }
            } while (_scanIndex < _scan.Length && watch.ElapsedMilliseconds < 8);
            if (_scanIndex == _scan.Length) _scan = null;
            else _host.Dispatcher.BeginInvoke(DispatcherPriority.Background, new Action(ScanSlice));
        }
    }
}

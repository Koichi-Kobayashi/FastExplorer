using System.ComponentModel;
using System.Globalization;
using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using FastExplorer.Helpers;
using FastExplorer.Models;
using FastExplorer.Services;

namespace FastExplorer.Controls;

/// <summary>A fixed-height badge strip; requests originate only from intersecting realized cells.</summary>
public sealed class CloudStatusImage : FrameworkElement
{
    public static readonly DependencyProperty ItemProperty = DependencyProperty.Register(nameof(Item), typeof(FileSystemItem), typeof(CloudStatusImage), new PropertyMetadata(null, BindingChanged));
    public static readonly DependencyProperty SessionProperty = DependencyProperty.Register(nameof(Session), typeof(CloudStatusSession), typeof(CloudStatusImage), new PropertyMetadata(null, BindingChanged));
    public static readonly DependencyProperty NeutralBrushProperty = DependencyProperty.Register(nameof(NeutralBrush), typeof(Brush), typeof(CloudStatusImage), new FrameworkPropertyMetadata(Brushes.Gray, FrameworkPropertyMetadataOptions.AffectsRender, ThemeChanged));
    public FileSystemItem? Item { get => (FileSystemItem?)GetValue(ItemProperty); set => SetValue(ItemProperty, value); }
    public CloudStatusSession? Session { get => (CloudStatusSession?)GetValue(SessionProperty); set => SetValue(SessionProperty, value); }
    public Brush NeutralBrush { get => (Brush)GetValue(NeutralBrushProperty); set => SetValue(NeutralBrushProperty, value); }
    private readonly CloudStatusCache _cache;
    private Viewport? _viewport;
    private FileSystemItem? _observedItem;
    private CloudStatusSession? _observedSession;
    private CancellationTokenSource? _request;
    private ImageSource? _image;
    private ImageSource[]? _images;
    private CloudStatusResult? _status;
    private long _revision, _version;
    private bool _inViewport, _deferred;
    private string? _themeKey;
    private string CurrentThemeKey => Wpf.Ui.Appearance.ApplicationThemeManager.GetAppTheme() + "/" + NeutralBrush;
    internal CloudStatusResult? DisplayedStatus => _status;
    internal ImageSource? DisplayedImage => _image;
    internal IReadOnlyList<ImageSource> DisplayedImages => _images ?? (_image == null ? Array.Empty<ImageSource>() : [_image]);
    internal bool UsesPresentation => _images != null;
    internal bool IsPresentationReady { get; private set; }
    internal event EventHandler? PresentationReadyChanged;
    public CloudStatusImage() : this(CloudStatusCache.Shared) { }
    internal CloudStatusImage(CloudStatusCache cache)
    {
        _cache = cache;
        ClipToBounds = true;
        SetResourceReference(NeutralBrushProperty, "TextFillColorSecondaryBrush");
        Loaded += (_, _) => Attach();
        Unloaded += (_, _) => { _viewport?.Remove(this); _viewport = null; Observe(false); Reset(); };
        IsVisibleChanged += (_, _) => { if (!IsVisible) Reset(); _viewport?.Dirty(); };
        SizeChanged += (_, e) => { if (e.HeightChanged) Reset(); _viewport?.Dirty(); };
    }
    protected override Size MeasureOverride(Size availableSize)
    {
        double size = double.IsNaN(Height) ? 16 : Height;
        int count = _images?.Length ?? 1;
        return new(double.IsNaN(Width) ? count * size + Math.Max(0, count - 1) * 2 : Width, size);
    }
    private static void BindingChanged(DependencyObject sender, DependencyPropertyChangedEventArgs e)
    { var view = (CloudStatusImage)sender; view.Observe(view.IsLoaded); view.Reset(); view._viewport?.Dirty(); }
    private static void ThemeChanged(DependencyObject sender, DependencyPropertyChangedEventArgs e)
    { var view = (CloudStatusImage)sender; view.Reset(); view._viewport?.Dirty(); }
    protected override void OnDpiChanged(DpiScale oldDpi, DpiScale newDpi)
    { base.OnDpiChanged(oldDpi, newDpi); Reset(); _viewport?.Dirty(); }
    private void Attach()
    {
        Observe(true);
        FrameworkElement host = this;
        for (DependencyObject? parent = VisualTreeHelper.GetParent(this); parent != null; parent = VisualTreeHelper.GetParent(parent))
        { if (parent is FrameworkElement element) host = element; if (parent is ScrollContentPresenter) break; }
        _viewport = Viewport.For(host); _viewport.Add(this);
    }
    private void Observe(bool loaded)
    {
        if (_observedItem != null) _observedItem.PropertyChanged -= ItemUpdated;
        if (_observedSession != null) _observedSession.PropertyChanged -= SessionUpdated;
        if (_observedItem != null || _observedSession != null) LocalizationHelper.LanguageChanged -= LanguageChanged;
        _observedItem = loaded ? Item : null; _observedSession = loaded ? Session : null;
        if (_observedItem != null) _observedItem.PropertyChanged += ItemUpdated;
        if (_observedSession != null) _observedSession.PropertyChanged += SessionUpdated;
        if (_observedItem != null || _observedSession != null) LocalizationHelper.LanguageChanged += LanguageChanged;
    }
    private void ItemUpdated(object? sender, PropertyChangedEventArgs e)
    {
        if (string.IsNullOrEmpty(e.PropertyName) || e.PropertyName is nameof(FileSystemItem.FullPath) or nameof(FileSystemItem.IconItem))
        { Reset(); _viewport?.Dirty(); }
    }
    private void SessionUpdated(object? sender, PropertyChangedEventArgs e) { Reset(); _viewport?.Dirty(); }
    private void LanguageChanged(object? sender, string language) => UpdateTooltip();
    private void UpdateTooltip()
    {
        if (_status == null) { ToolTip = null; return; }
        var labels = new List<string> { LocalizationHelper.GetString(_status.TooltipKey) };
        if (_images != null && _status.Presentation is { } presentation)
            labels.AddRange(presentation.Badges.Select(b => b.DisplayValue).OfType<string>().Where(s => !string.IsNullOrWhiteSpace(s)));
        ToolTip = string.Join(" / ", labels.Distinct(StringComparer.Ordinal));
    }
    private void Reset()
    {
        _revision++; _version = 0; _deferred = false;
        _request?.Cancel(); _request = null;
        _status = null; _image = null; _images = null; ToolTip = null; InvalidateMeasure(); InvalidateVisual();
        _themeKey = null;
        SetPresentationReady(false);
    }
    private void SetPresentationReady(bool ready)
    {
        if (IsPresentationReady == ready) return;
        IsPresentationReady = ready;
        PresentationReadyChanged?.Invoke(this, EventArgs.Empty);
    }
    internal void UpdateViewport(bool visible)
    {
        if (!visible || !IsLoaded || !IsVisible || Session is not { IsEligible: true, IsActive: true } session)
        { if (_inViewport || _request != null) Reset(); _inViewport = false; return; }
        _inViewport = true;
        string themeKey = CurrentThemeKey;
        if (_themeKey != null && _themeKey != themeKey) Reset();
        _themeKey = themeKey;
        if (_request != null || _deferred || Item is not { IsNetworkResource: false } item ||
            !session.Accepts(item.FullPath, session.Generation) || (_status != null && _cache.IsCurrent(item.FullPath, _version))) return;
        var ct = CancellationTokenSource.CreateLinkedTokenSource(session.Token);
        ct.CancelAfter(TimeSpan.FromSeconds(10)); _request = ct;
        _ = FetchAsync(item, item.FullPath, session, session.Generation, _revision, ct);
    }
    private async Task FetchAsync(FileSystemItem item, string path, CloudStatusSession session, long generation, long revision, CancellationTokenSource cancellation)
    {
        try
        {
            var result = await _cache.GetAsync(path, cancellation.Token);
            if (!Accepts()) return;
            if (result is not { } found) { Defer(); return; }
            if (!_cache.IsCurrent(path, found.Version)) { Defer(); return; }
            _version = found.Version; _status = found.Status with { Generation = generation };
            item.CloudStatus = _status; UpdateTooltip(); InvalidateVisual();
            var dpi = VisualTreeHelper.GetDpi(this);
            int pixels = Math.Clamp((int)Math.Ceiling(ActualHeight * Math.Max(dpi.DpiScaleX, dpi.DpiScaleY)), 12, 64);
            int resolution = (int)Math.Round(dpi.PixelsPerInchX);
            var presentation = await TaskCancellation.TryWaitAsync(CloudStatusImages.Shared.GetPresentationAsync(_status.Presentation, pixels, resolution, CurrentThemeKey), cancellation.Token);
            if (!presentation.Completed || !Accepts()) return;
            var images = presentation.Value;
            ImageSource? image;
            if (images == null)
            {
                var fallback = await TaskCancellation.TryWaitAsync(CloudStatusImages.Shared.GetAsync(_status.State, pixels, resolution, CurrentThemeKey), cancellation.Token);
                if (!fallback.Completed) return;
                image = fallback.Value;
            }
            else image = images[0];
            if (Accepts() && _cache.IsCurrent(path, found.Version))
            { _images = images; _image = image; UpdateTooltip(); InvalidateMeasure(); InvalidateVisual(); }
        }
        catch (OperationCanceledException)
        {
            // Invalidation can cancel shared queued work without cancelling this particular row.
            if (Accepts()) { _deferred = false; _viewport?.Dirty(); }
        }
        catch (Exception ex)
        {
            if (Accepts() && _status == null) { _status = CloudStatusResult.FromShell(path, ex.HResult, 0, 0) with { Generation = generation }; item.CloudStatus = _status; UpdateTooltip(); InvalidateVisual(); }
        }
        finally
        {
            if (ReferenceEquals(_request, cancellation)) _request = null;
            cancellation.Dispose();
            // 画像に時間がかかっても、現在の同期状態を取得済みなら代替アイコンを表示できる。
            if (IsCurrent() && _status != null && (_version == 0 || _cache.IsCurrent(path, _version)))
                SetPresentationReady(true);
        }
        bool Accepts() => !cancellation.IsCancellationRequested && IsCurrent();
        bool IsCurrent() => revision == _revision && IsLoaded && IsVisible &&
            ReferenceEquals(Item, item) && item.FullPath == path && ReferenceEquals(Session, session) && session.Accepts(path, generation);
        void Defer()
        {
            _deferred = true;
            // CapacityAvailable can arrive before this await resumes. Recheck after
            // setting the flag so a cancelled/stale shared demand cannot lose its wakeup.
            if (_cache.HasCapacity) { _deferred = false; _viewport?.Dirty(); }
        }
    }
    protected override void OnRender(DrawingContext dc)
    {
        base.OnRender(dc);
        // Transparent surface keeps neutral/empty status tooltips hit-testable.
        dc.DrawRectangle(Brushes.Transparent, null, new Rect(RenderSize));
        if (_status == null) return;
        if (_images != null)
        {
            double side = ActualHeight;
            double width = _images.Length * side + (_images.Length - 1) * 2;
            double start = Math.Max(0, (ActualWidth - width) / 2);
            for (int i = 0; i < _images.Length; i++) dc.DrawImage(_images[i], new Rect(start + i * (side + 2), 0, side, side));
            return;
        }
        if (_status.State == CloudItemState.None) return;
        if (_image != null) { double side = Math.Min(ActualWidth, ActualHeight); dc.DrawImage(_image, new Rect((ActualWidth - side) / 2, (ActualHeight - side) / 2, side, side)); return; }
        double size = Math.Min(ActualWidth, ActualHeight);
        if (size <= 0) return;
        dc.PushTransform(new TranslateTransform((ActualWidth - size) / 2, (ActualHeight - size) / 2));
        dc.PushTransform(new ScaleTransform(size / 16, size / 16));
        DrawFallback(dc, _status.State, NeutralBrush);
        dc.Pop(); dc.Pop();
    }
    internal static void DrawFallback(DrawingContext dc, CloudItemState state, Brush neutral)
    {
        Brush color = state switch
        {
            CloudItemState.AvailableLocally or CloudItemState.AlwaysAvailable => Brushes.ForestGreen,
            CloudItemState.OnlineOnly or CloudItemState.Syncing => Brushes.DodgerBlue,
            CloudItemState.SyncError => Brushes.IndianRed, CloudItemState.Warning => Brushes.DarkOrange, _ => neutral
        };
        var pen = new Pen(color, 1.3);
        if (state == CloudItemState.OnlineOnly)
            dc.DrawGeometry(null, pen, Geometry.Parse("M4,12 C0,12 0,7 3,7 C3,2 10,2 11,6 C16,5 17,12 12,12 Z"));
        else if (state is CloudItemState.AvailableLocally or CloudItemState.AlwaysAvailable)
        {
            dc.DrawEllipse(state == CloudItemState.AlwaysAvailable ? color : null, pen, new(8, 8), 6, 6);
            dc.DrawGeometry(null, new Pen(state == CloudItemState.AlwaysAvailable ? Brushes.White : color, 1.5), Geometry.Parse("M4,8 L7,11 L12,5"));
        }
        else if (state == CloudItemState.Syncing)
            dc.DrawGeometry(null, pen, Geometry.Parse("M3,7 A5,5 0 0 1 12,4 L12,1 M12,4 L9,4 M13,9 A5,5 0 0 1 4,12 L4,15 M4,12 L7,12"));
        else
        {
            dc.DrawEllipse(null, pen, new(8, 8), 6, 6);
            if (state is CloudItemState.Pending or CloudItemState.PendingUpload or CloudItemState.PendingDownload)
                dc.DrawGeometry(null, pen, Geometry.Parse("M8,4 L8,8 L11,10"));
            else if (state == CloudItemState.SyncError) dc.DrawGeometry(null, pen, Geometry.Parse("M5,5 L11,11 M11,5 L5,11"));
            else if (state == CloudItemState.Excluded) dc.DrawLine(pen, new(4, 8), new(12, 8));
            else dc.DrawText(new FormattedText(state == CloudItemState.Warning ? "!" : "?", CultureInfo.InvariantCulture,
                FlowDirection.LeftToRight, new Typeface("Segoe UI"), 12, color, 1), new(5, 0));
        }
    }

    private sealed class Viewport
    {
        private static readonly ConditionalWeakTable<FrameworkElement, Viewport> Instances = new();
        private readonly FrameworkElement _host;
        private readonly HashSet<CloudStatusImage> _views = new();
        private readonly Dictionary<CloudStatusCache, int> _caches = new();
        private bool _queued;
        internal static Viewport For(FrameworkElement host) => Instances.GetValue(host, h => new(h));
        private Viewport(FrameworkElement host) => _host = host;
        internal void Add(CloudStatusImage view)
        {
            if (!_views.Add(view)) return;
            if (_views.Count == 1) { _host.LayoutUpdated += Layout; _host.IsVisibleChanged += Visibility; }
            if (!_caches.TryGetValue(view._cache, out int count))
            { view._cache.Invalidated += Invalidated; view._cache.CapacityAvailable += Capacity; }
            _caches[view._cache] = count + 1; Dirty();
        }
        internal void Remove(CloudStatusImage view)
        {
            if (!_views.Remove(view)) return;
            int count = _caches[view._cache];
            if (count == 1) { view._cache.Invalidated -= Invalidated; view._cache.CapacityAvailable -= Capacity; _caches.Remove(view._cache); }
            else _caches[view._cache] = count - 1;
            if (_views.Count == 0) { _host.LayoutUpdated -= Layout; _host.IsVisibleChanged -= Visibility; }
        }
        private void Layout(object? sender, EventArgs e) => Dirty();
        private void Visibility(object sender, DependencyPropertyChangedEventArgs e) => Dirty();
        internal void Dirty()
        {
            if (_queued || _views.Count == 0 || _host.Dispatcher.HasShutdownStarted) return;
            _queued = true;
            _host.Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Background, new Action(() =>
            {
                _queued = false;
                var visibleRows = new List<(CloudStatusImage View, Rect Bounds)>();
                foreach (var view in _views.ToArray())
                {
                    bool visible = false;
                    Rect bounds = Rect.Empty;
                    if (_host.IsVisible && view.IsVisible && view.ActualWidth > 0 && view.ActualHeight > 0)
                        try
                        {
                            bounds = view.TransformToAncestor(_host).TransformBounds(new Rect(view.RenderSize));
                            var intersection = Rect.Intersect(bounds, new Rect(_host.RenderSize));
                            visible = !intersection.IsEmpty && intersection.Width > 0 && intersection.Height > 0;
                        }
                        catch (InvalidOperationException) { }
                    if (visible) visibleRows.Add((view, bounds));
                    else view.UpdateViewport(false);
                }
                // Cancel obsolete requests before adding the new viewport. WPF
                // may register/recycle cells bottom-first; HashSet order is not
                // visual row order. Enqueue all visible demands without awaiting
                // individual results or serializing image completion.
                foreach (var (view, _) in visibleRows.OrderBy(row => row.Bounds.Top).ThenBy(row => row.Bounds.Left))
                    view.UpdateViewport(true);
            }));
        }
        private void Capacity()
        {
            if (_host.Dispatcher.HasShutdownStarted) return;
            _host.Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Background, new Action(() =>
            { foreach (var view in _views.Where(v => v._deferred).ToArray()) view._deferred = false; Dirty(); }));
        }
        private void Invalidated(string? path, bool folder)
        {
            if (_host.Dispatcher.HasShutdownStarted) return;
            _host.Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Background, new Action(() =>
            {
                foreach (var view in _views)
                    if (view.Item is { } item && (path == null || (folder ? ShellOverlayCache.IsWithin(item.FullPath, path) : item.FullPath.Equals(path, StringComparison.OrdinalIgnoreCase))))
                        view.Reset();
                Dirty();
            }));
        }
    }
}

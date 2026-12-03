using System.ComponentModel;
using FastExplorer.Helpers;

namespace FastExplorer.Services;

/// <summary>UI-thread-owned tab lifetime. Shared cache, independent path and cancellation.</summary>
public sealed class CloudStatusSession : INotifyPropertyChanged, IDisposable
{
    private readonly Func<Task<IReadOnlyList<(string Name, string Path)>>> _roots;
    private readonly CloudStatusCache _cache;
    private CancellationTokenSource _scope = new();
    private bool _disposed, _active = true;
    private long _pathVersion;
    private IDisposable? _notifications;
    public string Path { get; private set; } = "";
    public bool IsEligible { get; private set; }
    internal bool IsResolvingEligibility { get; private set; }
    public bool IsActive => _active && !_disposed;
    public long Generation { get; private set; }
    public CancellationToken Token => _scope.Token;
    internal CloudStatusCache Cache => _cache;
    public event PropertyChangedEventHandler? PropertyChanged;
    public CloudStatusSession() : this(OneDriveRoots.GetAsync) { }
    internal CloudStatusSession(Func<Task<IReadOnlyList<(string Name, string Path)>>> roots, CloudStatusCache? cache = null)
    { _roots = roots; _cache = cache ?? CloudStatusCache.Shared; }
    public async void SetPath(string path)
    {
        if (_disposed || path == Path) return;
        long pathVersion = ++_pathVersion;
        Path = path;
        IsEligible = false;
        IsResolvingEligibility = false;
        bool renewed = false;
        bool eligible = false;
        try
        {
            if (OneDriveRoots.CanContain(path))
            {
                var discovery = _roots();
                // ルートが判明済みなら、中間状態を通知せず新しいパスの判定をまとめて反映する。
                if (!discovery.IsCompleted)
                {
                    IsResolvingEligibility = true;
                    Renew();
                    renewed = true;
                }
                var roots = await discovery;
                eligible = OneDriveRoots.Contains(path, roots.Select(root => root.Path));
            }
        }
        catch { /* 検出に失敗しても、フォルダーの一覧は表示する。 */ }

        if (_disposed || _pathVersion != pathVersion) return;
        IsEligible = eligible;
        IsResolvingEligibility = false;
        if (renewed)
        {
            UpdateNotifications();
            Notify();
        }
        else Renew();
    }
    public void SetActive(bool active)
    {
        if (_disposed || _active == active) return;
        _active = active;
        Renew();
    }
    public void Refresh(bool force = true)
    {
        if (_disposed) return;
        if (!string.IsNullOrEmpty(Path))
        {
            if (force) CloudStatusNative.ResetBackoff();
            _cache.Invalidate(Path, folder: true);
        }
        Renew();
    }
    private void Renew()
    {
        Generation++; _scope.Cancel(); _scope.Dispose(); _scope = new();
        UpdateNotifications(); Notify();
    }
    private void UpdateNotifications()
    {
        if (IsEligible && IsActive) _notifications ??= CloudShellNotifications.Acquire();
        else { _notifications?.Dispose(); _notifications = null; }
    }
    private void Notify() => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(string.Empty));
    internal bool Accepts(string path, long generation) => IsEligible && IsActive && Generation == generation && ShellOverlayCache.IsWithin(path, Path);
    public void Dispose()
    {
        if (_disposed) return;
        _disposed = true; Generation++; _scope.Cancel(); _scope.Dispose();
        _notifications?.Dispose(); _notifications = null; Notify();
    }
}

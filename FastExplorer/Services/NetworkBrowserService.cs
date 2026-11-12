using System.IO;
using FastExplorer.Models;
using Vanara.Windows.Shell;
using static Vanara.PInvoke.Shell32;

namespace FastExplorer.Services;

/// <summary>Network namespace and server containers only; share contents belong to FileSystemService.</summary>
public sealed class NetworkBrowserService
{
    public const string RootPath = "shell:NetworkPlacesFolder";
    public static readonly TimeSpan EnumerationTimeout = TimeSpan.FromSeconds(45);
    public static NetworkBrowserService Shared { get; } = new();
    // A cancelled native call may still be running. Bound the number of outstanding STA workers.
    private static readonly SemaphoreSlim Workers = new(2);
    private readonly Func<string, CancellationToken, Action<FileSystemItem>, IReadOnlyList<FileSystemItem>> _enumerate;
    private readonly TimeSpan _timeout;
    private readonly object _gate = new();
    private readonly Dictionary<string, Task<IReadOnlyList<FileSystemItem>>> _pending = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, (DateTime Time, IReadOnlyList<FileSystemItem> Items)> _cache = new(StringComparer.OrdinalIgnoreCase);

    public NetworkBrowserService() : this(Enumerate, EnumerationTimeout) { }
    internal NetworkBrowserService(Func<string, CancellationToken, IReadOnlyList<FileSystemItem>> enumerate, TimeSpan timeout)
        : this((path, token, _) => enumerate(path, token), timeout) { }
    internal NetworkBrowserService(Func<string, CancellationToken, Action<FileSystemItem>, IReadOnlyList<FileSystemItem>> enumerate, TimeSpan timeout)
    {
        _enumerate = enumerate;
        _timeout = timeout;
    }

    public static bool IsRoot(string? path) => string.Equals(path, RootPath, StringComparison.OrdinalIgnoreCase);
    public static bool IsServer(string? path) => TryGetUncParts(path, out var parts) && parts.Length == 1;
    public static bool IsNetworkContainer(string? path) => IsRoot(path) || IsServer(path);
    public static bool IsUnc(string? path) => TryGetUncParts(path, out _);

    internal static bool IsRemoteFileSystemPath(string path)
    {
        if (IsUnc(path) || path.StartsWith(@"\\?\UNC\", StringComparison.OrdinalIgnoreCase)) return true;
        if (!Path.IsPathFullyQualified(path)) return false;
        var root = Path.GetPathRoot(path);
        return root is { Length: 3 } && char.IsAsciiLetter(root[0]) && root[1] == ':' &&
            new DriveInfo(root).DriveType == DriveType.Network;
    }

    public static bool TryGetUncParts(string? path, out string[] parts)
    {
        parts = Array.Empty<string>();
        path = path?.Replace('/', '\\');
        if (string.IsNullOrWhiteSpace(path) || !path.StartsWith(@"\\") ||
            path.StartsWith(@"\\?\") || path.StartsWith(@"\\.\")) return false;
        parts = path[2..].TrimEnd('\\').Split('\\');
        return parts.Length > 0 && parts.All(p => p.Length > 0 && p is not "." and not "..");
    }

    public static string? GetParent(string path)
    {
        if (!TryGetUncParts(path, out var parts)) return null;
        return parts.Length == 1 ? RootPath : @"\\" + string.Join("\\", parts[..^1]);
    }

    public Task<IReadOnlyList<FileSystemItem>> GetItemsAsync(string path, CancellationToken cancellationToken) =>
        GetItemsAsync(path, cancellationToken, forceRefresh: false);

    public async Task<IReadOnlyList<FileSystemItem>> GetItemsAsync(string path, CancellationToken cancellationToken, bool forceRefresh)
    {
        cancellationToken.ThrowIfCancellationRequested();
        path = IsRoot(path) ? RootPath : path.Replace('/', '\\').TrimEnd('\\');
        Task<IReadOnlyList<FileSystemItem>> request;
        lock (_gate)
        {
            // 別タブのF5が進行中でも、有効な結果があれば通常の再表示を待たせない。
            if (!forceRefresh && _cache.TryGetValue(path, out var saved) && DateTime.UtcNow - saved.Time < TimeSpan.FromSeconds(15))
                return CopyItems(saved.Items);
            else if (_pending.TryGetValue(path, out var active) && !active.IsCompleted) request = active;
            else
            {
                _pending[path] = request = EnumerateAsync(path);
                _ = request.ContinueWith(t =>
                {
                    if (t.IsFaulted) _ = t.Exception;
                    lock (_gate)
                    {
                        if (_pending.TryGetValue(path, out var current) && ReferenceEquals(current, t)) _pending.Remove(path);
                    }
                }, CancellationToken.None, TaskContinuationOptions.None, TaskScheduler.Default);
            }
        }
        // A tab owns its wait, not the shared discovery. Closing it must not cancel another pane.
        return CopyItems(await request.WaitAsync(cancellationToken).ConfigureAwait(false));
    }

    // ViewModels update item metadata in place. Each caller owns its display objects.
    private static IReadOnlyList<FileSystemItem> CopyItems(IReadOnlyList<FileSystemItem> items) =>
        items.Select(source =>
        {
            var item = new FileSystemItem();
            item.RefreshFrom(source);
            return item;
        }).ToArray();

    private async Task<IReadOnlyList<FileSystemItem>> EnumerateAsync(string path)
    {
#if DEBUG
        var elapsed = System.Diagnostics.Stopwatch.StartNew();
#endif
        var partial = new System.Collections.Concurrent.ConcurrentDictionary<string, FileSystemItem>(StringComparer.OrdinalIgnoreCase);
        using var timeout = new CancellationTokenSource();
        timeout.CancelAfter(_timeout);
        try
        {
            await Workers.WaitAsync(timeout.Token).ConfigureAwait(false);
#if DEBUG
            System.Diagnostics.Trace.WriteLine($"Network discovery: worker acquired; {elapsed.ElapsedMilliseconds} ms");
#endif
            var completion = new TaskCompletionSource<IReadOnlyList<FileSystemItem>>(TaskCreationOptions.RunContinuationsAsynchronously);
            var token = timeout.Token;
            var thread = new Thread(() =>
            {
                try { completion.TrySetResult(_enumerate(path, token, item => partial.TryAdd(item.FullPath, item))); }
                catch (OperationCanceledException) { completion.TrySetCanceled(token); }
                catch (System.Runtime.InteropServices.COMException ex) when (IsRoot(path) &&
                    ex.HResult is unchecked((int)0x800704C6) or unchecked((int)0x800704CF))
                {
                    // No network / network unreachable is a normal empty discovery state.
                    completion.TrySetResult(Array.Empty<FileSystemItem>());
                }
                catch (Exception ex) { completion.TrySetException(ex); }
                finally { Workers.Release(); }
            }) { IsBackground = true, Name = "Fast Explorer network enumeration" };
            try
            {
                thread.SetApartmentState(ApartmentState.STA);
                thread.Start();
            }
            catch { Workers.Release(); throw; }
            // Observe faults even when the caller has already cancelled/timed out.
            _ = completion.Task.ContinueWith(t => _ = t.Exception, TaskContinuationOptions.OnlyOnFaulted);
            var result = await completion.Task.WaitAsync(token).ConfigureAwait(false);
            lock (_gate)
            {
                if (_cache.Count >= 64) _cache.Clear();
                _cache[path] = (DateTime.UtcNow, result);
            }
#if DEBUG
            System.Diagnostics.Trace.WriteLine($"Network discovery: complete; {elapsed.ElapsedMilliseconds} ms; {result.Count} items");
#endif
            return result;
        }
        catch (OperationCanceledException)
        {
#if DEBUG
            System.Diagnostics.Trace.WriteLine($"Network discovery: timeout; {elapsed.ElapsedMilliseconds} ms");
#endif
            throw new NetworkEnumerationTimeoutException(partial.Values.ToArray());
        }
    }

    private static IReadOnlyList<FileSystemItem> Enumerate(string path, CancellationToken token, Action<FileSystemItem> report)
    {
        token.ThrowIfCancellationRequested();
        bool root = IsRoot(path);
        // NetworkFolder is the virtual Explorer namespace, not the physical NetHood shortcuts folder.
        using var folder = root ? new ShellFolder(KNOWNFOLDERID.FOLDERID_NetworkFolder) : new ShellFolder(path.TrimEnd('\\'));
        var items = new Dictionary<string, FileSystemItem>(StringComparer.OrdinalIgnoreCase);
        // Do not enable async enumeration: it requires Shell change notifications to receive remaining results.
        foreach (var child in folder.EnumerateChildren(root ? FolderItemFilter.Folders | FolderItemFilter.NonFolders : FolderItemFilter.Folders))
        {
            using (child)
            {
                token.ThrowIfCancellationRequested();
                string? target;
                try { target = child.ParsingName; }
                catch (System.Runtime.InteropServices.COMException) { continue; }
                if (string.IsNullOrWhiteSpace(target)) continue;
                bool unc = TryGetUncParts(target, out var parts);
                if (!root && (!unc || parts.Length != 2 || !string.Equals(@"\\" + parts[0], path.TrimEnd('\\'), StringComparison.OrdinalIgnoreCase))) continue;
                bool server = root && unc && parts.Length == 1;
                if (unc) target = @"\\" + string.Join("\\", parts);
                string[] categories = Array.Empty<string>();
                if (root)
                {
                    try
                    {
                        var value = child.Properties["System.Devices.CategoryIds"];
                        categories = value is string[] values ? values : value is string text ? new[] { text } : categories;
                        if (categories.Length == 0)
                        {
                            value = child.Properties[new Vanara.PInvoke.Ole32.PROPERTYKEY(new Guid("656A3BB3-ECC0-43FD-8477-4AE0404A96CD"), 0x3004)];
                            categories = value is string[] fallback ? fallback : value is string raw ? new[] { raw } : categories;
                        }
                    }
                    catch (System.Runtime.InteropServices.COMException) { }
                }
                var item = new FileSystemItem
                {
                    Name = child.Name ?? (unc ? parts[^1] : target), FullPath = target, IsDirectory = !root || server,
                    Kind = !root ? FileSystemItemKind.NetworkShare : server ? FileSystemItemKind.NetworkComputer : FileSystemItemKind.NetworkDevice,
                    NetworkCategory = NetworkDeviceCategories.Classify(categories, server), ShellParsingName = target,
                    Attributes = !root || server ? System.IO.FileAttributes.Directory : 0
                };
                // Parsing identity includes function-specific Shell identity; names alone are not keys.
                items.TryAdd(target, item);
                report(item);
            }
        }
        token.ThrowIfCancellationRequested();
        return items.Values.ToList();
    }
}

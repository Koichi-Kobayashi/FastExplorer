using FastExplorer.Models;
using Vanara.Windows.Shell;
using static Vanara.PInvoke.Shell32;

namespace FastExplorer.Services;

/// <summary>Network namespace and server containers only; share contents belong to FileSystemService.</summary>
public sealed class NetworkBrowserService
{
    public const string RootPath = "shell:NetworkPlacesFolder";
    public static readonly TimeSpan EnumerationTimeout = TimeSpan.FromSeconds(45);
    // A cancelled native call may still be running. Bound the number of outstanding STA workers.
    private static readonly SemaphoreSlim Workers = new(2);
    private readonly Func<string, CancellationToken, IReadOnlyList<FileSystemItem>> _enumerate;
    private readonly TimeSpan _timeout;

    public NetworkBrowserService() : this(Enumerate, EnumerationTimeout) { }
    internal NetworkBrowserService(Func<string, CancellationToken, IReadOnlyList<FileSystemItem>> enumerate, TimeSpan timeout)
    {
        _enumerate = enumerate;
        _timeout = timeout;
    }

    public static bool IsRoot(string? path) => string.Equals(path, RootPath, StringComparison.OrdinalIgnoreCase);
    public static bool IsServer(string? path) => TryGetUncParts(path, out var parts) && parts.Length == 1;
    public static bool IsNetworkContainer(string? path) => IsRoot(path) || IsServer(path);
    public static bool IsUnc(string? path) => TryGetUncParts(path, out _);

    public static bool TryGetUncParts(string? path, out string[] parts)
    {
        parts = Array.Empty<string>();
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

    public async Task<IReadOnlyList<FileSystemItem>> GetItemsAsync(string path, CancellationToken cancellationToken)
    {
        using var timeout = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        timeout.CancelAfter(_timeout);
        try
        {
            await Workers.WaitAsync(timeout.Token).ConfigureAwait(false);
            var completion = new TaskCompletionSource<IReadOnlyList<FileSystemItem>>(TaskCreationOptions.RunContinuationsAsynchronously);
            var token = timeout.Token;
            var thread = new Thread(() =>
            {
                try { completion.TrySetResult(_enumerate(path, token)); }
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
            return await completion.Task.WaitAsync(token).ConfigureAwait(false);
        }
        catch (OperationCanceledException) when (!cancellationToken.IsCancellationRequested)
        {
            throw new TimeoutException("ネットワークの検索がタイムアウトしました。最新の情報に更新して再試行してください。");
        }
    }

    private static IReadOnlyList<FileSystemItem> Enumerate(string path, CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        bool root = IsRoot(path);
        // NetworkFolder is the virtual Explorer namespace, not the physical NetHood shortcuts folder.
        using var folder = root ? new ShellFolder(KNOWNFOLDERID.FOLDERID_NetworkFolder) : new ShellFolder(path.TrimEnd('\\'));
        var items = new Dictionary<string, FileSystemItem>(StringComparer.OrdinalIgnoreCase);
        // Do not enable async enumeration: it requires Shell change notifications to receive remaining results.
        foreach (var child in folder.EnumerateChildren(FolderItemFilter.Folders))
        {
            using (child)
            {
                token.ThrowIfCancellationRequested();
                string? target;
                try { target = child.ParsingName; }
                catch (System.Runtime.InteropServices.COMException) { continue; }
                if (!TryGetUncParts(target, out var parts)) continue;
                if (root ? parts.Length != 1 : parts.Length != 2) continue;
                target = @"\\" + string.Join("\\", parts);
                if (!root && !string.Equals(@"\\" + parts[0], path.TrimEnd('\\'), StringComparison.OrdinalIgnoreCase)) continue;
                items.TryAdd(target, new FileSystemItem
                {
                    Name = parts[^1], FullPath = target, IsDirectory = true,
                    Kind = root ? FileSystemItemKind.NetworkComputer : FileSystemItemKind.NetworkShare,
                    Attributes = System.IO.FileAttributes.Directory
                });
            }
        }
        token.ThrowIfCancellationRequested();
        return items.Values.ToList();
    }
}

using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Media;
using FastExplorer.Helpers;
using Vanara.Windows.Shell;
using static Vanara.PInvoke.Shell32;

namespace FastExplorer.Services;

internal sealed record OpenWithCandidate(int Id, string Name, string DisplayName, string IconPath, int IconIndex, bool Recommended);

/// <summary>関連付けハンドラーの取得・実行・解放を同じSTAで行う。</summary>
internal sealed class OpenWithSession : IAsyncDisposable
{
    private static readonly StaDispatcherWorker Worker = new();
    private readonly Dictionary<int, IAssocHandler> handlers = new();
    internal static Action<IAssocHandler, System.Runtime.InteropServices.ComTypes.IDataObject>? InvocationOverride { get; set; }
    internal static Func<string, IntPtr, Task>? ChooserOverride { get; set; }
    internal IReadOnlyList<OpenWithCandidate> Candidates { get; private set; } = Array.Empty<OpenWithCandidate>();

    internal static Task<OpenWithSession> LoadAsync(string path, CancellationToken cancellationToken = default, bool recommendedOnly = false) => Worker.RunAsync(() =>
    {
        var session = new OpenWithSession();
        IEnumAssocHandlers? enumeration = null;
        try
        {
            cancellationToken.ThrowIfCancellationRequested();
            var extension = Path.GetExtension(path);
            if (string.IsNullOrEmpty(extension)) return session;
            SHAssocEnumHandlers(extension, recommendedOnly ? ASSOC_FILTER.ASSOC_FILTER_RECOMMENDED : ASSOC_FILTER.ASSOC_FILTER_NONE, out enumeration).ThrowIfFailed();
            var candidates = new List<OpenWithCandidate>();
            var identities = new HashSet<IntPtr>();
            var identityRefs = new List<IntPtr>();
            try
            {
                while (true)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    var next = new IAssocHandler[1];
                    enumeration.Next(1, next, out var count).ThrowIfFailed();
                    if (count == 0) break;
                    var handler = next[0];
                    bool retained = false;
                    try
                    {
                        // 名前や実行ファイルが同じでも別ハンドラーなら残す。
                        var identity = Marshal.GetIUnknownForObject(handler);
                        identityRefs.Add(identity);
                        if (!identities.Add(identity)) continue;
                        handler.GetName(out var name).ThrowIfFailed();
                        handler.GetUIName(out var displayName);
                        handler.GetIconLocation(out var iconPath, out var iconIndex);
                        var id = candidates.Count;
                        candidates.Add(new(id, name, string.IsNullOrWhiteSpace(displayName) ? Path.GetFileName(name) : displayName,
                            string.IsNullOrWhiteSpace(iconPath) ? name : iconPath, iconIndex, handler.IsRecommended() == 0));
                        session.handlers.Add(id, handler);
                        retained = true;
                    }
                    catch (COMException ex) { System.Diagnostics.Trace.WriteLine($"Open With handler metadata: {ex.Message}"); }
                    finally { if (!retained) Marshal.ReleaseComObject(handler); }
                }
            }
            finally { foreach (var identity in identityRefs) Marshal.Release(identity); }
            // 推奨候補を優先し、同順位はShellの列挙順を保つ。
            session.Candidates = candidates.OrderByDescending(c => c.Recommended).ToArray();
            return session;
        }
        catch { session.Release(); throw; }
        finally { if (enumeration != null) Marshal.ReleaseComObject(enumeration); }
    });

    internal Task InvokeAsync(int id, string path) => Worker.RunAsync(() =>
    {
        if (!handlers.TryGetValue(id, out var handler)) throw new ObjectDisposedException(nameof(OpenWithSession));
        using var item = new ShellItem(path);
        // 個別IShellItemのBHID_DataObjectは対応していないShell実装がある。
        // 選択アイテムを表すIShellItemArrayからデータオブジェクトを取得する。
        using var selection = new ShellItemArray(new[] { item });
        var data = selection.ToDataObject() ?? throw new InvalidOperationException("Shell did not return a selection data object.");
        try
        {
            if (InvocationOverride is { } invoke) invoke(handler, data);
            else
            {
                var candidate = Candidates.Single(c => c.Id == id);
                var command = OpenWithApplicationCommand.Resolve(candidate.Name, path);
                if (command != null)
                {
                    using var process = System.Diagnostics.Process.Start(command)
                        ?? throw new InvalidOperationException("The registered application did not start.");
                }
                else handler.Invoke(data).ThrowIfFailed();
            }
        }
        catch (Exception ex)
        {
            var candidate = Candidates.Single(c => c.Id == id);
            throw new InvalidOperationException($"{candidate.DisplayName}\n{candidate.Name}\n{path}\nHRESULT: 0x{ex.HResult:X8}\n{ex.Message}", ex);
        }
        finally { if (data != null && Marshal.IsComObject(data)) Marshal.ReleaseComObject(data); }
        return true;
    });

    internal static Task ChooseAsync(string path, IntPtr owner) => ChooserOverride?.Invoke(path, owner) ?? Worker.RunAsync(() =>
    {
        var info = new OPENASINFO { pcszFile = path, oaifInFlags = OPEN_AS_INFO_FLAGS.OAIF_EXEC | OPEN_AS_INFO_FLAGS.OAIF_HIDE_REGISTRATION };
        var result = SHOpenWithDialog(owner, in info);
        // ユーザーによるキャンセルはエラーにしない。
        if ((int)result != unchecked((int)0x800704C7)) result.ThrowIfFailed();
        return true;
    });

    internal static ImageSource GetIcon(OpenWithCandidate candidate, int size = 16) =>
        AsyncIconCache.Get($"open-with:{size}:{candidate.IconPath}:{candidate.IconIndex}", size, () =>
        {
            var index = Shell_GetCachedImageIndex(candidate.IconPath, candidate.IconIndex, 0);
            return index < 0 ? AsyncIconCache.Fallback(size) : Helpers.ShellImageList.GetIcon(1 /* SHIL_SMALL */, index, size) ?? AsyncIconCache.Fallback(size);
        });

    private void Release()
    {
        foreach (var handler in handlers.Values) Marshal.ReleaseComObject(handler);
        handlers.Clear();
    }
    public async ValueTask DisposeAsync() => await Worker.RunAsync(() => { Release(); return true; }).ConfigureAwait(false);
}

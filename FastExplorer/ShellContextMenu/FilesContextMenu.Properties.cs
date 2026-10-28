using System.Runtime.InteropServices;
using FastExplorer.Services;
using Vanara.InteropServices;
using Vanara.PInvoke;
using Vanara.Windows.Shell;
using static Vanara.PInvoke.Shell32;

namespace FastExplorer.ShellContextMenu;

public partial class FilesContextMenu
{
    // Property sheets may outlive InvokeCommand. Keep their OLE STA/message pump alive
    // for the process lifetime, independently of the WPF menu's Closed event.
    private static readonly Lazy<StaDispatcherWorker> PropertiesWorker = new(() => new StaDispatcherWorker());
    internal static Func<IContextMenu, CMINVOKECOMMANDINFOEX, HRESULT>? PropertiesInvocationOverride { get; set; }

    public static Task ShowPropertiesAsync(string[] paths, IntPtr owner)
    {
        ArgumentNullException.ThrowIfNull(paths);
        if (paths.Length == 0 || paths.Any(string.IsNullOrWhiteSpace))
            throw new ArgumentException("プロパティの対象が指定されていません。", nameof(paths));
        if (owner == IntPtr.Zero || !User32.IsWindow(owner))
            throw new ArgumentException("プロパティの所有者ウィンドウが無効です。", nameof(owner));
        var selection = paths.ToArray();
        return PropertiesWorker.Value.RunAsync(() =>
        {
            var items = new List<ShellItem>();
            IContextMenu? nativeMenu = null;
            try
            {
                foreach (var path in selection) items.Add(new ShellItem(path));
                using var parent = items[0].Parent
                    ?? throw new InvalidOperationException("対象のShellフォルダーを取得できませんでした。");
                // GetUIObjectOf takes child PIDLs relative to ONE parent. Never pass
                // search results from another parent as if they belonged to the first.
                foreach (var item in items.Skip(1))
                {
                    using var otherParent = item.Parent;
                    if (otherParent == null || !parent.Equals(otherParent))
                        throw new NotSupportedException("異なるフォルダーにある項目の一括プロパティ表示には対応していません。");
                }
                nativeMenu = parent.GetChildrenUIObjects<IContextMenu>(owner, items.ToArray());
                using var menu = User32.CreatePopupMenu();
                Marshal.ThrowExceptionForHR((int)nativeMenu.QueryContextMenu(menu, 0, 1, 0x7FFF, CMF.CMF_OPTIMIZEFORINVOKE));
                using var verb = new SafeResourceId("properties", CharSet.Ansi);
                var info = CreatePropertiesCommand(owner, verb);
                var result = PropertiesInvocationOverride is { } invoke
                    ? invoke(nativeMenu, info) : nativeMenu.InvokeCommand(info);
                Marshal.ThrowExceptionForHR((int)result);
                return true;
            }
            finally
            {
                if (nativeMenu != null) Marshal.ReleaseComObject(nativeMenu);
                foreach (var item in items) item.Dispose();
            }
        });
    }

    internal static CMINVOKECOMMANDINFOEX CreatePropertiesCommand(IntPtr owner, ResourceId verb) => new()
    {
        cbSize = (uint)Marshal.SizeOf<CMINVOKECOMMANDINFOEX>(),
        hwnd = owner,
        fMask = CMIC.CMIC_MASK_UNICODE,
        lpVerb = verb,
        lpVerbW = "properties",
        nShow = ShowWindowCommand.SW_SHOWNORMAL
    };
}
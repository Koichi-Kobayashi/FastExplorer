using System.Runtime.InteropServices;
using System.Text;
using ContextMenuLibrary;
using NativeContextMenu = ContextMenuLibrary.ContextMenu;

namespace FastExplorer.ShellContextMenu;

/// <summary>Supplies the folder item's sharing submenu to an otherwise empty native background menu.</summary>
internal sealed class NativeBackgroundSharingMenu : IDisposable
{
    internal const uint FirstCommand = 0x4000;
    private NativeContextMenu? _folder;
    private IntPtr _folderMenu, _sharingMenu, _oldMenu, _detachedMenu;

    internal static NativeBackgroundSharingMenu? TryCreate(string path, IntPtr hwnd,
        NativeContextMenu background, IntPtr backgroundMenu)
    {
        var result = new NativeBackgroundSharingMenu();
        try
        {
            if (result.Initialize(path, hwnd, background, backgroundMenu)) return result;
        }
        catch (Exception ex) { System.Diagnostics.Debug.WriteLine(ex); }
        result.Dispose();
        return null;
    }

    private bool Initialize(string path, IntPtr hwnd, NativeContextMenu background, IntPtr backgroundMenu)
    {
        int backgroundIndex = FindSharing(background, backgroundMenu, 1);
        if (backgroundIndex < 0) return false;
        var oldMenu = GetSubMenu(backgroundMenu, backgroundIndex);
        if (oldMenu == IntPtr.Zero || HasVisibleItems(oldMenu)) return false;
        background.HandleMenuMsg(0x117, oldMenu, new IntPtr(backgroundIndex));
        if (HasVisibleItems(oldMenu)) return false;

        IntPtr pidl = IntPtr.Zero;
        IShellFolder? parent = null;
        try
        {
            if (SHParseDisplayName(path, IntPtr.Zero, out pidl, 0, out _) != 0 || pidl == IntPtr.Zero) return false;
            var iid = typeof(IShellFolder).GUID;
            if (SHBindToParent(pidl, ref iid, out parent, out var child) != 0 || child == IntPtr.Zero) return false;
            _folder = NativeContextMenu.CreateFromShellItems(hwnd, parent, [child]);
        }
        finally
        {
            if (parent != null) Marshal.ReleaseComObject(parent);
            if (pidl != IntPtr.Zero) Marshal.FreeCoTaskMem(pidl);
        }
        if (_folder == null) return false;
        _folderMenu = CreatePopupMenu();
        if (_folderMenu == IntPtr.Zero || _folder.QueryContextMenu(_folderMenu, 0, FirstCommand, 0x7FFF,
            CMF.CMF_NORMAL | CMF.CMF_EXPLORE) < 0) return false;
        int folderIndex = FindSharing(_folder, _folderMenu, FirstCommand);
        if (folderIndex < 0) return false;
        var sharing = GetSubMenu(_folderMenu, folderIndex);
        if (sharing == IntPtr.Zero) return false;
        _folder.HandleMenuMsg(0x117, sharing, new IntPtr(folderIndex));
        if (GetMenuItemCount(sharing) <= 0) return false;

        // Move the native submenu, preserving icons, states and owner-drawn items.
        // RemoveMenu detaches it without destroying it; the background root owns it after replacement.
        if (!RemoveMenu(_folderMenu, (uint)folderIndex, 0x400)) return false;
        _detachedMenu = sharing;
        var info = new MenuItemInfo { Size = (uint)Marshal.SizeOf<MenuItemInfo>(), Mask = 4, SubMenu = sharing };
        if (!SetMenuItemInfo(backgroundMenu, (uint)backgroundIndex, true, ref info)) return false;
        _detachedMenu = IntPtr.Zero;
        _sharingMenu = sharing;
        _oldMenu = oldMenu;
        return true;
    }

    private static int FindSharing(NativeContextMenu session, IntPtr menu, uint first)
    {
        for (int i = 0; i < GetMenuItemCount(menu); i++)
        {
            var info = new MenuItemInfo { Size = (uint)Marshal.SizeOf<MenuItemInfo>(), Mask = 2 };
            if (!GetMenuItemInfo(menu, (uint)i, true, ref info)) continue;
            uint id = info.Id;
            if (id == uint.MaxValue || id < first) continue;
            var verb = session.GetCommandString(id - first, GCS.GCS_VERBW);
            if (string.Equals(verb, "Windows.Share", StringComparison.OrdinalIgnoreCase)) return i;
        }
        return -1;
    }

    private static bool HasVisibleItems(IntPtr menu)
    {
        for (int i = 0; i < GetMenuItemCount(menu); i++)
        {
            var info = new MenuItemInfo { Size = (uint)Marshal.SizeOf<MenuItemInfo>(), Mask = 0x100 };
            if (!GetMenuItemInfo(menu, (uint)i, true, ref info) || (info.Type & 0x800) != 0) continue;
            if ((info.Type & 0x100) != 0) return true;
            var text = new StringBuilder(512);
            GetMenuString(menu, (uint)i, text, text.Capacity, 0x400);
            if (!string.IsNullOrWhiteSpace(text.ToString())) return true;
        }
        return false;
    }

    internal bool OwnsCommand(uint command) => command >= FirstCommand && command <= 0x7FFF;

    internal int InvokeCommand(IntPtr hwnd, uint command) => _folder!.InvokeCommand(hwnd,
        (command - FirstCommand).ToString(), null, null, CMIC.CMIC_MASK_PTINVOKE);

    internal bool OwnsMessage(int message, IntPtr wParam, IntPtr lParam)
    {
        if (message == 0x117) return ContainsMenu(_sharingMenu, wParam); // WM_INITMENUPOPUP
        if (message == 0x120) return ContainsMenu(_sharingMenu, lParam); // WM_MENUCHAR
        // DRAWITEMSTRUCT and MEASUREITEMSTRUCT begin with CtlType, CtlID, itemID.
        if ((message == 0x2B || message == 0x2C) && lParam != IntPtr.Zero && Marshal.ReadInt32(lParam) == 1)
            return OwnsCommand(unchecked((uint)Marshal.ReadInt32(lParam, 8)));
        return false;
    }

    internal IntPtr HandleMenuMsg(uint message, IntPtr wParam, IntPtr lParam) =>
        _folder!.HandleMenuMsg(message, wParam, lParam);

    private static bool ContainsMenu(IntPtr root, IntPtr candidate)
    {
        if (root == IntPtr.Zero) return false;
        if (root == candidate) return true;
        for (int i = 0; i < GetMenuItemCount(root); i++)
            if (ContainsMenu(GetSubMenu(root, i), candidate)) return true;
        return false;
    }

    public void Dispose()
    {
        _folder?.Dispose(); _folder = null;
        if (_folderMenu != IntPtr.Zero) { DestroyMenu(_folderMenu); _folderMenu = IntPtr.Zero; }
        if (_oldMenu != IntPtr.Zero) { DestroyMenu(_oldMenu); _oldMenu = IntPtr.Zero; }
        if (_detachedMenu != IntPtr.Zero) { DestroyMenu(_detachedMenu); _detachedMenu = IntPtr.Zero; }
        _sharingMenu = IntPtr.Zero;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct MenuItemInfo
    {
        public uint Size, Mask, Type, State, Id;
        public IntPtr SubMenu, CheckedBitmap, UncheckedBitmap, Data, Text;
        public uint TextLength;
        public IntPtr Bitmap;
    }

    [DllImport("shell32.dll", CharSet = CharSet.Unicode)]
    private static extern int SHParseDisplayName(string name, IntPtr bindContext, out IntPtr pidl, uint attributes, out uint result);
    [DllImport("shell32.dll")]
    private static extern int SHBindToParent(IntPtr pidl, ref Guid iid, out IShellFolder folder, out IntPtr child);
    [DllImport("user32.dll")] private static extern IntPtr CreatePopupMenu();
    [DllImport("user32.dll")] private static extern bool DestroyMenu(IntPtr menu);
    [DllImport("user32.dll")] private static extern IntPtr GetSubMenu(IntPtr menu, int index);
    [DllImport("user32.dll")] private static extern int GetMenuItemCount(IntPtr menu);
    [DllImport("user32.dll")] private static extern bool RemoveMenu(IntPtr menu, uint position, uint flags);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern bool SetMenuItemInfo(IntPtr menu, uint item, bool byPosition, ref MenuItemInfo info);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern bool GetMenuItemInfo(IntPtr menu, uint item, bool byPosition, ref MenuItemInfo info);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern int GetMenuString(IntPtr menu, uint item, StringBuilder text, int capacity, uint flags);
}

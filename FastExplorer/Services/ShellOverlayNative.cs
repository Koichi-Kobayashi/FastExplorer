using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Interop;
using System.Windows.Media.Imaging;

namespace FastExplorer.Services;

/// <summary>Asks Shell to choose the overlay. No provider DLLs or status engines are called directly.</summary>
internal static class ShellOverlayNative
{
    internal readonly record struct Descriptor(bool Success, int BaseIndex, int OverlaySlot, BitmapSource? Composite,
        string? ProviderKey = null, BitmapSource? Badge = null, bool Isolated = false);

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    private struct FileInfo
    {
        public IntPtr Icon;
        public int Index;
        public uint Attributes;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 260)] public string DisplayName;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 80)] public string TypeName;
    }

    [DllImport("shell32.dll", CharSet = CharSet.Unicode, EntryPoint = "SHGetFileInfoW")]
    private static extern IntPtr GetFileInfo(string path, uint attributes, ref FileInfo info, uint size, uint flags);
    [DllImport("shell32.dll", CharSet = CharSet.Unicode, EntryPoint = "SHGetFileInfoW")]
    private static extern IntPtr GetFileInfo(IntPtr pidl, uint attributes, ref FileInfo info, uint size, uint flags);
    [DllImport("shell32.dll", CharSet = CharSet.Unicode)]
    private static extern int SHParseDisplayName(string name, IntPtr context, out IntPtr pidl, uint mask, out uint attributes);
    [DllImport("user32.dll")] private static extern bool DestroyIcon(IntPtr icon);

    internal static (int BaseIndex, int OverlaySlot) Unpack(int index)
        => ((int)(unchecked((uint)index) & 0x00ffffff), (int)(unchecked((uint)index) >> 24));

    internal static Descriptor Query(string identity, bool overlays = true)
    {
        var info = new FileInfo();
        IntPtr pidl = IntPtr.Zero;
        try
        {
            // ICON is required by both ADDOVERLAYS and OVERLAYINDEX. SYSICONINDEX changes
            // the function return value to an image-list handle; it is NOT the returned HICON.
            uint flags = 0x100 | 0x4000 | (overlays ? 0x20u | 0x40u : 0);
            IntPtr result;
            if (identity.Length >= 260 || identity.StartsWith("shell:", StringComparison.OrdinalIgnoreCase) || identity.StartsWith("::{", StringComparison.Ordinal))
            {
                if (SHParseDisplayName(identity, IntPtr.Zero, out pidl, 0, out _) < 0 || pidl == IntPtr.Zero) return default;
                result = GetFileInfo(pidl, 0, ref info, (uint)Marshal.SizeOf<FileInfo>(), flags | 0x8 /* PIDL */);
            }
            else result = GetFileInfo(identity, 0, ref info, (uint)Marshal.SizeOf<FileInfo>(), flags);
            if (result == IntPtr.Zero) return default;
            var (index, slot) = Unpack(info.Index);
            if (slot > 15) return default;
            BitmapSource? composite = null;
            if (slot != 0 && info.Icon != IntPtr.Zero)
            {
                composite = Imaging.CreateBitmapSourceFromHIcon(info.Icon, Int32Rect.Empty, BitmapSizeOptions.FromEmptyOptions());
                composite.Freeze();
            }
            // Success with slot 0 is a real negative result, distinct from API failure.
            return new(true, index, slot, composite);
        }
        finally
        {
            if (info.Icon != IntPtr.Zero) DestroyIcon(info.Icon);
            if (pidl != IntPtr.Zero) Marshal.FreeCoTaskMem(pidl);
        }
    }
}

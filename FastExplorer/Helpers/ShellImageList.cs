using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Interop;
using System.Windows.Media.Imaging;

namespace FastExplorer.Helpers;

internal static class ShellImageList
{
    [DllImport("shell32.dll", EntryPoint = "#727")]
    private static extern int SHGetImageList(int list, ref Guid iid, out IntPtr imageList);
    [DllImport("user32.dll")]
    private static extern bool DestroyIcon(IntPtr icon);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)]
    private delegate int GetIconCall(IntPtr self, int index, int flags, out IntPtr icon);

    internal static BitmapSource? GetIcon(int list, int index, int size, int overlaySlot = 0)
    {
        if (index < 0 || overlaySlot is < 0 or > 15) return null;
        var iid = new Guid("46EB5926-582E-4017-9FDF-E8998DAA0950");
        IntPtr imageList = IntPtr.Zero, icon = IntPtr.Zero;
        try
        {
            if (SHGetImageList(list, ref iid, out imageList) < 0 || imageList == IntPtr.Zero) return null;
            // IUnknownの3メソッドとGetIconより前の7メソッドに続くスロット。
            // RCWを共有せず、取得したインターフェイス参照だけをこの呼び出しで所有する。
            var vtable = Marshal.ReadIntPtr(imageList);
            var call = Marshal.GetDelegateForFunctionPointer<GetIconCall>(Marshal.ReadIntPtr(vtable, 10 * IntPtr.Size));
            // Shell supplied slot, not an image index. Never modify the shared image list.
            int flags = 1 /* ILD_TRANSPARENT */ | (overlaySlot << 8 /* INDEXTOOVERLAYMASK */);
            if (call(imageList, index, flags, out icon) < 0 || icon == IntPtr.Zero) return null;
            var image = Imaging.CreateBitmapSourceFromHIcon(icon, Int32Rect.Empty, BitmapSizeOptions.FromWidthAndHeight(size, size));
            image.Freeze(); return image;
        }
        finally
        {
            if (icon != IntPtr.Zero) DestroyIcon(icon);
            if (imageList != IntPtr.Zero) Marshal.Release(imageList);
        }
    }
}

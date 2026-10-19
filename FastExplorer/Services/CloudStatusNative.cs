using System.IO;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Interop;
using System.Windows.Media.Imaging;
using FastExplorer.Models;
using Microsoft.Win32.SafeHandles;

namespace FastExplorer.Services;

/// <summary>Public Shell/CFAPI metadata only. Called exclusively on the cache's STA.</summary>
internal static class CloudStatusNative
{
    [StructLayout(LayoutKind.Sequential)] private struct PropertyKey { internal Guid Id; internal uint Pid; }
    private static readonly PropertyKey StateKey = new() { Id = new("E77E90DF-6271-4F5B-834F-2DD1F245DDA4"), Pid = 3 };
    // Native PROPVARIANT is 16 bytes on x86, 24 on x64/ARM64. A zeroed 24-byte buffer works on all three.
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int GetProperty(IntPtr self, ref PropertyKey key, IntPtr value);
    [DllImport("shell32.dll", CharSet = CharSet.Unicode)] private static extern int SHCreateItemFromParsingName(string path, IntPtr bindContext, ref Guid iid, out IntPtr item);
    [DllImport("ole32.dll")] private static extern int PropVariantClear(IntPtr value);
    [DllImport("propsys.dll")] private static extern int PSGetImageReferenceForValue(ref PropertyKey key, IntPtr value, out IntPtr reference);
    [DllImport("shlwapi.dll", CharSet = CharSet.Unicode)] private static extern int PathParseIconLocationW(System.Text.StringBuilder location);
    [DllImport("shell32.dll", CharSet = CharSet.Unicode)] private static extern int SHDefExtractIconW(string file, int index, uint flags, out IntPtr large, IntPtr small, uint size);
    [DllImport("user32.dll")] private static extern bool DestroyIcon(IntPtr icon);
    [DllImport("kernel32.dll")] private static extern IntPtr GetCurrentProcess();
    [DllImport("advapi32.dll", SetLastError = true)] private static extern bool OpenProcessToken(IntPtr process, uint access, out SafeFileHandle token);
    [DllImport("advapi32.dll", SetLastError = true)] private static extern bool GetTokenInformation(SafeFileHandle token, int informationClass, out int value, uint length, out uint returned);
    private static long _unavailableUntil;
    internal static void ResetBackoff() => Interlocked.Exchange(ref _unavailableUntil, 0);
    internal static readonly bool? IsAppContainer = ReadContainer();
    private static bool? ReadContainer()
    {
        try
        {
            if (!OpenProcessToken(GetCurrentProcess(), 8, out var token)) return null;
            using (token) return GetTokenInformation(token, 29, out int value, 4, out _) ? value != 0 : null;
        }
        catch { return null; }
    }
    internal static CloudStatusResult Read(string path) => Read(path, true);
    internal static CloudStatusResult Read(string path, bool includePresentation)
    {
        if (Environment.TickCount64 < Interlocked.Read(ref _unavailableUntil))
            return new CloudStatusResult(path, CloudItemState.Unknown, CloudStatusOutcome.NotProvided,
                null, null, "Shell/AppContainer backoff (not queried)", null, DateTimeOffset.UtcNow);
        IntPtr item = IntPtr.Zero, value = Marshal.AllocHGlobal(24);
        for (int i = 0; i < 24; i++) Marshal.WriteByte(value, i, 0);
        try
        {
            var iid = new Guid("7E9FB0D3-919F-4307-AB2E-9B1860310C93");
            int hr = SHCreateItemFromParsingName(path, IntPtr.Zero, ref iid, out item);
            if (hr < 0 || item == IntPtr.Zero) return CloudStatusResult.FromShell(path, hr < 0 ? hr : unchecked((int)0x80004005), 0, 0);
            var call = Marshal.GetDelegateForFunctionPointer<GetProperty>(Marshal.ReadIntPtr(Marshal.ReadIntPtr(item), 13 * IntPtr.Size));
            var key = StateKey; hr = call(item, ref key, value);
            ushort type = unchecked((ushort)Marshal.ReadInt16(value));
            uint raw = type == 19 ? unchecked((uint)Marshal.ReadInt32(value, 8)) : 0;
            var result = CloudStatusResult.FromShell(path, hr, type, raw);
            if (includePresentation && IsAppContainer != true)
                result = result with { Presentation = CloudStatusPresentationNative.Read(item) };
            if (result.Outcome == CloudStatusOutcome.Success) return result;
            if (IsAppContainer == true)
            {
                Interlocked.Exchange(ref _unavailableUntil, Environment.TickCount64 + 30000);
                return result; // Do not repeatedly call inaccessible CFAPI from this environment.
            }
            // Supplement unknown results with facts only. Never infer a status icon from these facts.
            try { return result with { Facts = ReadFacts(path) }; }
            catch { return result; } // Supplemental metadata cannot discard valid UIStatus.
        }
        catch (Exception ex) { return CloudStatusResult.FromShell(path, ex.HResult, 0, 0); }
        finally
        {
            PropVariantClear(value); Marshal.FreeHGlobal(value);
            if (item != IntPtr.Zero) Marshal.Release(item);
        }
    }

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    private struct FindData
    {
        internal uint Attributes;
        internal System.Runtime.InteropServices.ComTypes.FILETIME Creation, Access, Write;
        internal uint High, Low, Tag, Reserved;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 260)] internal string Name;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 14)] internal string Alternate;
    }
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)] private static extern IntPtr FindFirstFileW(string path, out FindData data);
    [DllImport("kernel32.dll")] private static extern bool FindClose(IntPtr handle);
    [DllImport("cldapi.dll")] private static extern uint CfGetPlaceholderStateFromAttributeTag(uint attributes, uint tag);
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)] private static extern SafeFileHandle CreateFileW(string path, uint access, uint share, IntPtr security, uint creation, uint flags, IntPtr template);
    [DllImport("cldapi.dll")] private static extern int CfGetPlaceholderInfo(SafeFileHandle file, int infoClass, IntPtr buffer, uint length, out uint returned);
    private static CloudFileFacts? ReadFacts(string path)
    {
        var find = FindFirstFileW(path, out var data);
        if (find == new IntPtr(-1)) return null;
        FindClose(find);
        uint state = CfGetPlaceholderStateFromAttributeTag(data.Attributes, data.Tag);
        var facts = new CloudFileFacts(state, data.Attributes, data.Tag);
        if ((state & 1) == 0 || state == uint.MaxValue) return facts;
        using var file = CreateFileW(path, 0x80 /* READ_ATTRIBUTES */, 7, IntPtr.Zero, 3,
            0x02300000 /* BACKUP_SEMANTICS | OPEN_REPARSE_POINT | OPEN_NO_RECALL */, IntPtr.Zero);
        if (file.IsInvalid) return facts with { HResult = Marshal.GetHRForLastWin32Error() };
        var buffer = Marshal.AllocHGlobal(4096);
        try
        {
            int hr = CfGetPlaceholderInfo(file, 1 /* STANDARD */, buffer, 4096, out uint returned);
            return hr >= 0 && returned >= 40 ? facts with { OnDiskBytes = Marshal.ReadInt64(buffer),
                PinState = Marshal.ReadInt32(buffer, 32), InSyncState = Marshal.ReadInt32(buffer, 36), HResult = hr } : facts with { HResult = hr };
        }
        finally { Marshal.FreeHGlobal(buffer); }
    }

    internal static string? ImageReference(uint state)
    {
        var value = Marshal.AllocHGlobal(24); IntPtr reference = IntPtr.Zero;
        for (int i = 0; i < 24; i++) Marshal.WriteByte(value, i, 0);
        try
        {
            Marshal.WriteInt16(value, 19); Marshal.WriteInt32(value, 8, unchecked((int)state));
            var key = StateKey;
            return PSGetImageReferenceForValue(ref key, value, out reference) >= 0 && reference != IntPtr.Zero ? Marshal.PtrToStringUni(reference) : null;
        }
        finally { if (reference != IntPtr.Zero) Marshal.FreeCoTaskMem(reference); Marshal.FreeHGlobal(value); }
    }
    internal static BitmapSource? LoadImage(string reference, int pixels)
    {
        if (!CloudStatusPresentationNative.ValidReference(reference)) return null;
        var location = new System.Text.StringBuilder(Environment.ExpandEnvironmentVariables(reference), 32768);
        int index = PathParseIconLocationW(location);
        string path = location.ToString();
        // Resource loading must not reach a network or hydrate a cloud placeholder.
        if (!Path.IsPathFullyQualified(path) || path.StartsWith(@"\\") ||
            !new[] { ".dll", ".exe", ".ico" }.Contains(Path.GetExtension(path), StringComparer.OrdinalIgnoreCase)) return null;
        var attributes = File.GetAttributes(path);
        if (((uint)attributes & (0x1000u | 0x40000u | 0x400000u | 0x400u)) != 0) return null;
        IntPtr icon = IntPtr.Zero;
        try
        {
            if (SHDefExtractIconW(location.ToString(), index, 0, out icon, IntPtr.Zero, (uint)pixels) != 0 || icon == IntPtr.Zero) return null;
            var image = Imaging.CreateBitmapSourceFromHIcon(icon, Int32Rect.Empty, BitmapSizeOptions.FromWidthAndHeight(pixels, pixels));
            image.Freeze(); return image;
        }
        finally { if (icon != IntPtr.Zero) DestroyIcon(icon); }
    }
}

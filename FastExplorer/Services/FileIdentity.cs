using System.IO;
using System.Runtime.InteropServices;
using Microsoft.Win32.SafeHandles;

namespace FastExplorer.Services;

// パスが再利用されても、履歴が記録したファイルそのものかを判別する。
internal readonly record struct FileIdentity(uint Volume, ulong Index)
{
    internal static FileIdentity? Capture(string path) => CaptureCore(path, followLinks: false);

    internal static FileIdentity? CaptureTarget(string path) => CaptureCore(path, followLinks: true);

    internal static FileIdentity CaptureRequired(string path)
    {
#if DEBUG
        using var timing = RenameDiagnostics.Measure("identity.capture");
#endif
        using var handle = CreateFile(NativePath(path), 0x80, 7, IntPtr.Zero, 3, 0x02000000 | 0x00200000, IntPtr.Zero);
        if (handle.IsInvalid) throw new System.ComponentModel.Win32Exception(Marshal.GetLastWin32Error());
        return CaptureHandle(handle) ?? throw new IOException("The rename source identity could not be read.");
    }

    private static FileIdentity? CaptureCore(string path, bool followLinks)
    {
        const uint readAttributes = 0x80, shareReadWriteDelete = 7, openExisting = 3;
        const uint backupSemantics = 0x02000000, openReparsePoint = 0x00200000;
        using var handle = CreateFile(NativePath(path), readAttributes, shareReadWriteDelete, IntPtr.Zero,
            openExisting, backupSemantics | (followLinks ? 0u : openReparsePoint), IntPtr.Zero);
        return CaptureHandle(handle);
    }

    internal static FileIdentity? CaptureHandle(SafeFileHandle handle)
        => CaptureEntry(handle)?.Identity;

    // Read identity and attributes from the same opened entry. Path/namespace queries
    // can expose extra directory bits that are absent from handle file information.
    internal static (FileIdentity Identity, FileAttributes Attributes)? CaptureEntry(string path)
    {
        using var handle = CreateFile(NativePath(path), 0x80, 7, IntPtr.Zero, 3, 0x02000000 | 0x00200000, IntPtr.Zero);
        return CaptureEntry(handle);
    }

    internal static (FileIdentity Identity, FileAttributes Attributes)? CaptureEntry(SafeFileHandle handle)
    {
        if (handle.IsInvalid || !GetFileInformationByHandle(handle, out var info) ||
            (info.IndexHigh == 0 && info.IndexLow == 0)) return null;
        return (new(info.VolumeSerial, ((ulong)info.IndexHigh << 32) | info.IndexLow), (FileAttributes)info.Attributes);
    }

    internal bool Matches(string path) => Capture(path) is { } current && current == this;

    internal static SafeFileHandle OpenPinned(string path, bool followLinks, bool shareWrite)
    {
        const uint readAttributes = 0x80, shareReadWrite = 3, openExisting = 3;
        const uint backupSemantics = 0x02000000, openReparsePoint = 0x00200000;
        return CreateFile(NativePath(path), readAttributes, shareWrite ? shareReadWrite : 1u, IntPtr.Zero,
            openExisting, backupSemantics | (followLinks ? 0u : openReparsePoint), IntPtr.Zero);
    }

    internal static bool CanAddChildren(string directory, bool files, bool folders)
    {
        const uint addFile = 2, addSubdirectory = 4, backupSemantics = 0x02000000;
        uint access = (files ? addFile : 0) | (folders ? addSubdirectory : 0);
        using var handle = CreateFile(NativePath(directory), access, 7, IntPtr.Zero, 3, backupSemantics, IntPtr.Zero);
        return !handle.IsInvalid;
    }

    internal static string NativePath(string path)
    {
        var full = Path.GetFullPath(path);
        if (full.StartsWith(@"\\?\", StringComparison.Ordinal)) return full;
        return full.StartsWith(@"\\", StringComparison.Ordinal) ? @"\\?\UNC\" + full[2..] : @"\\?\" + full;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct Information
    {
        public uint Attributes, CreationLow, CreationHigh, AccessLow, AccessHigh, WriteLow, WriteHigh;
        public uint VolumeSerial, SizeHigh, SizeLow, Links, IndexHigh, IndexLow;
    }

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern SafeFileHandle CreateFile(string name, uint access, uint share, IntPtr security, uint creation, uint flags, IntPtr template);
    [DllImport("kernel32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool GetFileInformationByHandle(SafeFileHandle handle, out Information information);
}

using System.ComponentModel;
using System.IO;
using System.Runtime.InteropServices;
using Microsoft.Win32.SafeHandles;

namespace FastExplorer.Services;

// 確認から削除まで同じ対象を開いたまま保持する。パスを再利用した別ファイルを削除しない。
internal sealed class CopyDeletionLease : IDisposable
{
    private readonly SafeFileHandle _handle;
    private readonly List<FileStream> _streams = new();
    internal Stream Content { get; } = Stream.Null;
    internal bool IsDirectory { get; }

    internal CopyDeletionLease(string path)
    {
        var attributes = File.GetAttributes(path);
        IsDirectory = attributes.HasFlag(FileAttributes.Directory);
        _handle = CreateFile(FileIdentity.NativePath(path),
            (IsDirectory ? 0u : 0x80000000u) | 0x10000u | 0x180u, 1, IntPtr.Zero, 3,
            0x02000000 | 0x00200000, IntPtr.Zero);
        try
        {
            if (_handle.IsInvalid) throw new Win32Exception(Marshal.GetLastWin32Error());
            if (File.GetAttributes(path).HasFlag(FileAttributes.ReparsePoint))
                throw new IOException("リンクを含むコピーは取り消せません。");
            if (!IsDirectory) Content = new FileStream(_handle, FileAccess.Read);
            foreach (var name in FileContentHash.GetNamedStreams(path))
                _streams.Add(new FileStream(path + name, FileMode.Open, FileAccess.Read, FileShare.Read | FileShare.Delete));
        }
        catch { Dispose(); throw; }
    }

    internal void Delete()
    {
        if (!GetFileInformationByHandleEx(_handle, 0, out var original, (uint)Marshal.SizeOf<BasicInformation>()))
            throw new Win32Exception(Marshal.GetLastWin32Error());
        bool readOnly = (original.Attributes & (uint)FileAttributes.ReadOnly) != 0;
        if (readOnly) SetAttributes(original.Attributes & ~(uint)FileAttributes.ReadOnly);
        byte delete = 1; // FILE_DISPOSITION_INFO.DeleteFile は1バイトのBOOLEAN。
        if (!SetFileInformationByHandle(_handle, 4, ref delete, 1))
        {
            var error = Marshal.GetLastWin32Error();
            if (readOnly) SetAttributes(original.Attributes);
            throw new Win32Exception(error);
        }
    }

    private void SetAttributes(uint attributes)
    {
        var info = new BasicInformation { Attributes = attributes == 0 ? (uint)FileAttributes.Normal : attributes };
        if (!SetFileInformationByHandle(_handle, 0, ref info, (uint)Marshal.SizeOf<BasicInformation>()))
            throw new Win32Exception(Marshal.GetLastWin32Error());
    }

    public void Dispose()
    {
        foreach (var stream in _streams) stream.Dispose();
        if (Content != Stream.Null) Content.Dispose();
        _handle.Dispose();
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct BasicInformation
    {
        public long Creation, Access, Write, Change;
        public uint Attributes;
    }
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern SafeFileHandle CreateFile(string name, uint access, uint share, IntPtr security, uint creation, uint flags, IntPtr template);
    [DllImport("kernel32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool GetFileInformationByHandleEx(SafeFileHandle handle, int kind, out BasicInformation info, uint size);
    [DllImport("kernel32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool SetFileInformationByHandle(SafeFileHandle handle, int kind, ref BasicInformation info, uint size);
    [DllImport("kernel32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool SetFileInformationByHandle(SafeFileHandle handle, int kind, ref byte info, uint size);
}

using System.ComponentModel;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using Microsoft.Win32.SafeHandles;

namespace FastExplorer.Services;

// 確認から削除まで同じ対象を開いたまま保持する。パスを再利用した別ファイルを削除しない。
internal sealed class CopyDeletionLease : IDisposable
{
    private readonly SafeFileHandle _handle;
    private readonly List<FileStream> _streams = new();
    private string _path;
    private bool _deleted;
    private IReadOnlyList<string> _streamNames = Array.Empty<string>();
    internal Stream Content { get; } = Stream.Null;
    internal bool IsDirectory { get; }
    internal FileIdentity? Identity => FileIdentity.CaptureHandle(_handle);
    internal (FileIdentity Identity, FileAttributes Attributes)? Entry => FileIdentity.CaptureEntry(_handle);

    internal CopyDeletionLease(string path)
        : this(path, renameOnly: false) { }

    internal static CopyDeletionLease OpenForRename(string path)
    {
#if DEBUG
        using var timing = RenameDiagnostics.Measure("native.open.rename-handle");
#endif
        try { return new(path, renameOnly: true); }
        catch (Win32Exception ex) { throw new IOException("移動する対象を保護できませんでした。", ex); }
    }

    internal static CopyDeletionLease OpenForDeletion(string path)
    {
        try { return new(path, renameOnly: true, deleteDirectory: true); }
        catch (Win32Exception ex) { throw new IOException("削除する対象を保護できませんでした。", ex); }
    }

    internal static CopyDeletionLease OpenForPermanentDeletion(string path)
        => new(path, renameOnly: true, permanent: true);

    private CopyDeletionLease(string path, bool renameOnly, bool deleteDirectory = false, bool permanent = false)
    {
        _path = Path.GetFullPath(path);
        var attributes = File.GetAttributes(path);
        IsDirectory = attributes.HasFlag(FileAttributes.Directory);
        if (deleteDirectory && !IsDirectory && attributes.HasFlag(FileAttributes.ReadOnly))
            throw new IOException("読み取り専用ファイルは削除できません。");
        _handle = CreateFile(FileIdentity.NativePath(path),
            (IsDirectory || renameOnly ? 0u : 0x80000000u) | 0x10000u |
            (renameOnly && !((deleteDirectory || permanent) && attributes.HasFlag(FileAttributes.ReadOnly)) ? 0x80u : 0x180u),
            renameOnly && !permanent ? 3u : 1u, IntPtr.Zero, 3,
            0x02000000 | 0x00200000, IntPtr.Zero);
        try
        {
            if (_handle.IsInvalid) throw new Win32Exception(Marshal.GetLastWin32Error());
            if (!renameOnly && File.GetAttributes(path).HasFlag(FileAttributes.ReparsePoint))
                throw new IOException("リンクを含むコピーは取り消せません。");
            if (renameOnly) return;
            if (!IsDirectory) Content = new FileStream(_handle, FileAccess.Read);
            _streamNames = FileContentHash.GetNamedStreams(path);
            foreach (var name in _streamNames)
                _streams.Add(new FileStream(path + name, FileMode.Open, FileAccess.Read, FileShare.Read | FileShare.Delete));
        }
        catch { Dispose(); throw; }
    }

    internal void Delete() => DeleteCore(protectNewStreams: true);

    internal void DeleteSelectedItem() => DeleteCore(protectNewStreams: false);

    internal void DeletePermanently() => DeleteCore(protectNewStreams: false, notify: false);

    private void DeleteCore(bool protectNewStreams, bool notify = true)
    {
        // 既存ストリームのロックだけでは、新しい名前のストリーム作成を禁止できない。
        if (protectNewStreams && !_streamNames.Order(StringComparer.Ordinal).SequenceEqual(FileContentHash.GetNamedStreams(_path).Order(StringComparer.Ordinal)))
            throw new IOException("追加データが変更されたため、削除を中止しました。");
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
        _deleted = notify;
    }

    // パスを開き直さず、検証した実体を移す。既存の保存先は置き換えない。
    internal void Rename(string destination)
    {
#if DEBUG
        using var timing = RenameDiagnostics.Measure("native.rename.provider-ack");
#endif
        var name = Encoding.Unicode.GetBytes(FileIdentity.NativePath(destination));
        var nameOffset = Marshal.OffsetOf<RenameInformation>(nameof(RenameInformation.Name)).ToInt32();
        var size = nameOffset + name.Length + 2;
        var info = Marshal.AllocHGlobal(size);
        try
        {
            Marshal.Copy(new byte[size], 0, info, size);
            Marshal.WriteInt32(info, Marshal.OffsetOf<RenameInformation>(nameof(RenameInformation.NameLength)).ToInt32(), name.Length);
            Marshal.Copy(name, 0, IntPtr.Add(info, nameOffset), name.Length);
            if (!SetFileInformationByHandle(_handle, 3, info, (uint)size))
                throw new Win32Exception(Marshal.GetLastWin32Error());
            _path = Path.GetFullPath(destination);
        }
        finally { Marshal.FreeHGlobal(info); }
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
        if (_deleted) { _deleted = false; FileOperationChanges.Notify(_path); }
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct BasicInformation
    {
        public long Creation, Access, Write, Change;
        public uint Attributes;
    }
    // https://learn.microsoft.com/windows/win32/api/winbase/ns-winbase-file_rename_info
    [StructLayout(LayoutKind.Sequential)]
    private struct RenameInformation
    {
        public uint Flags;
        public IntPtr Root;
        public uint NameLength;
        public ushort Name;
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
    [DllImport("kernel32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool SetFileInformationByHandle(SafeFileHandle handle, int kind, IntPtr info, uint size);
}

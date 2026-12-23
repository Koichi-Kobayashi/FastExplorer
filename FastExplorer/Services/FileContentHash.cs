using System.Buffers;
using System.ComponentModel;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using Microsoft.Win32.SafeHandles;

namespace FastExplorer.Services;

internal static class FileContentHash
{
    // 本体だけでなくNTFSの名前付きストリームも確認し、追加したデータをUndoで消さない。
    internal static string Capture(string path, Stream mainStream, FileShare share = FileShare.Read)
        => Capture(path, mainStream, share, default);

    internal static string Capture(string path, Stream mainStream, FileShare share, CancellationToken cancellation)
    {
        cancellation.ThrowIfCancellationRequested();
        var names = GetNamedStreams(path);
        using var hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        hash.AppendData(Digest(mainStream, cancellation));
        foreach (var name in names.Order(StringComparer.Ordinal))
        {
            cancellation.ThrowIfCancellationRequested();
            hash.AppendData(Encoding.Unicode.GetBytes(name));
            hash.AppendData(new byte[2]);
            using var stream = new FileStream(path + name, FileMode.Open, FileAccess.Read, share);
            hash.AppendData(Digest(stream, cancellation));
        }
        return Convert.ToHexString(hash.GetHashAndReset());
    }

    private static byte[] Digest(Stream stream, CancellationToken cancellation)
    {
        if (!cancellation.CanBeCanceled) return SHA256.HashData(stream);
        using var digest = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        var buffer = ArrayPool<byte>.Shared.Rent(64 * 1024);
        try
        {
            while (true)
            {
                cancellation.ThrowIfCancellationRequested();
                int read = stream.Read(buffer);
                if (read == 0) return digest.GetHashAndReset();
                digest.AppendData(buffer, 0, read);
            }
        }
        finally { ArrayPool<byte>.Shared.Return(buffer, clearArray: true); }
    }

    internal static IReadOnlyList<string> GetNamedStreams(string path)
    {
        var names = new List<string>();
        using (var find = FindFirstStream(FileIdentity.NativePath(path), 0, out var data, 0))
        {
            if (find.IsInvalid)
            {
                var error = Marshal.GetLastWin32Error();
                // 87 はストリーム非対応のファイルシステム。FAT等は本体のみ比較する。
                // https://learn.microsoft.com/windows/win32/api/fileapi/nf-fileapi-findfirststreamw
                if (error != 38 && error != 87) throw new Win32Exception(error);
            }
            else
            {
                do
                {
                    if (!data.Name.Equals("::$DATA", StringComparison.OrdinalIgnoreCase)) names.Add(data.Name);
                } while (FindNextStream(find, out data));
                var error = Marshal.GetLastWin32Error();
                if (error != 38) throw new Win32Exception(error);
            }
        }
        return names;
    }

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    private struct StreamData
    {
        public long Size;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 296)] public string Name;
    }
    private sealed class FindHandle : SafeHandleZeroOrMinusOneIsInvalid
    {
        public FindHandle() : base(true) { }
        protected override bool ReleaseHandle() => FindClose(handle);
    }
    [DllImport("kernel32.dll", EntryPoint = "FindFirstStreamW", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern FindHandle FindFirstStream(string path, int level, out StreamData data, uint flags);
    [DllImport("kernel32.dll", EntryPoint = "FindNextStreamW", CharSet = CharSet.Unicode, SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool FindNextStream(FindHandle handle, out StreamData data);
    [DllImport("kernel32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool FindClose(IntPtr handle);
}

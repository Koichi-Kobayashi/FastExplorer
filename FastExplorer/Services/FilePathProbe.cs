using System.IO;
using System.Runtime.InteropServices;

namespace FastExplorer.Services;

// Missing files are routine during watcher/deletion reconciliation. Keep the
// native error code so access failures cannot be mistaken for successful deletion.
internal static class FilePathProbe
{
    internal static int ReadAttributes(string path, out FileAttributes attributes)
    {
        uint value = GetFileAttributes(FileIdentity.NativePath(path));
        int error = value == uint.MaxValue ? Marshal.GetLastWin32Error() : 0;
        attributes = (FileAttributes)value;
        return error;
    }

    [DllImport("kernel32.dll", EntryPoint = "GetFileAttributesW", CharSet = CharSet.Unicode, ExactSpelling = true, SetLastError = true)]
    private static extern uint GetFileAttributes(string path);
}

using System.Reflection;
using ContextMenuLibrary;
using FastExplorer.Helpers;
using FastExplorer.ShellContextMenu;
using NativeContextMenu = ContextMenuLibrary.ContextMenu;

internal static class BackgroundCreationPathRegression
{
    internal static void Run(Action<bool, string> assert)
    {
        var invoke = typeof(FilesContextMenuWrapper).GetMethod("InvokeBackgroundCommand", BindingFlags.Static | BindingFlags.NonPublic)!;
        var recording = new RecordingContextMenu();
        using var menu = new NativeContextMenu(recording);
        try
        {
            // Cover actual redirected Known Folder locations and a Unicode filesystem path.
            var paths = KnownFolderDisplayNames.Paths.Values.Where(path => !string.IsNullOrEmpty(path))
                .Concat(new[] { @"C:\Users\Example\Pictures", @"D:\移動先\写真", @"\\server\share\Pictures" });
            foreach (var path in paths)
            foreach (uint command in new uint[] { 0, 7 })
            {
                invoke.Invoke(null, [menu, new IntPtr(123), command, path]);
                assert(recording.Info.lpDirectory == path && recording.Info.lpDirectoryW == path,
                    "Shell background creation receives actual path in both directory members: " + path);
                assert(recording.Info.lpVerb == new IntPtr(command) && recording.Info.hwnd == new IntPtr(123),
                    "Background invocation preserves selected command and owner");
                assert((recording.Info.fMask & CMIC.CMIC_MASK_UNICODE) != 0,
                    "Background creation enables Unicode filesystem paths");
            }
        }
        finally
        {
            // This managed recording handler is not a COM RCW.
            typeof(NativeContextMenu).GetField("_contextMenu", BindingFlags.Instance | BindingFlags.NonPublic)!.SetValue(menu, null);
        }
    }

    private sealed class RecordingContextMenu : IContextMenu
    {
        internal CMINVOKECOMMANDINFOEX Info;
        public int QueryContextMenu(IntPtr menu, uint index, uint first, uint last, CMF flags) => 0;
        public int GetCommandString(IntPtr command, GCS flags, IntPtr reserved, IntPtr text, uint capacity) => 0;
        public int InvokeCommand(ref CMINVOKECOMMANDINFOEX info) { Info = info; return 0; }
    }
}

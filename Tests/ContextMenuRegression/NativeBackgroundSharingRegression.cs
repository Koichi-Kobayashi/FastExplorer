using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using ContextMenuLibrary;
using NativeContextMenu = ContextMenuLibrary.ContextMenu;

internal static class NativeBackgroundSharingRegression
{
    internal static void Run(string path, IntPtr hwnd, Action<bool, string> assert)
    {
        IntPtr pidl = IntPtr.Zero, folderPointer = IntPtr.Zero, menu = IntPtr.Zero;
        IShellFolder? desktop = null, folder = null;
        NativeContextMenu? background = null;
        IDisposable? supplement = null;
        try
        {
            Marshal.ThrowExceptionForHR(SHParseDisplayName(path, IntPtr.Zero, out pidl, 0, out _));
            Marshal.ThrowExceptionForHR(SHGetDesktopFolder(out desktop));
            desktop.BindToObject(pidl, IntPtr.Zero, typeof(IShellFolder).GUID, out folderPointer);
            folder = (IShellFolder)Marshal.GetObjectForIUnknown(folderPointer);
            background = NativeContextMenu.CreateFromFolderBackground(hwnd, folder)!;
            menu = CreatePopupMenu();
            assert(background.QueryContextMenu(menu, 0, 1, 0x3FFF, CMF.CMF_NORMAL | CMF.CMF_EXPLORE) >= 0, "Native background query must succeed");
            int count = GetMenuItemCount(menu);
            var originalLabels = Enumerable.Range(0, count).Select(i => Label(menu, i)).ToArray();
            int index = Array.FindIndex(originalLabels, label => label.Contains("アクセスを許可する"));
            assert(index >= 0, "Native background must expose sharing header");
            var initialSharing = GetSubMenu(menu, index);
            Console.WriteLine("Native initial children: " + string.Join(" | ", Enumerable.Range(0, GetMenuItemCount(initialSharing)).Select(i => Label(initialSharing, i))));
            var type = typeof(FastExplorer.ShellContextMenu.FilesContextMenuWrapper).Assembly.GetType("FastExplorer.ShellContextMenu.NativeBackgroundSharingMenu")!;
            const BindingFlags flags = BindingFlags.Static | BindingFlags.Instance | BindingFlags.NonPublic;
            supplement = (IDisposable?)type.GetMethod("TryCreate", flags)!.Invoke(null, [path, hwnd, background, menu]);
            assert(supplement != null, "Empty native sharing menu must be supplemented");
            var sharing = GetSubMenu(menu, index);
            assert(GetMenuItemCount(sharing) == 2, "Native sharing submenu must have two commands");
            var labels = Enumerable.Range(0, GetMenuItemCount(sharing)).Select(i => Label(sharing, i)).ToArray();
            assert(labels.Contains("アクセスを削除する") && labels.Any(label => label.Contains("特定のユーザー")), "Native sharing labels must match Windows");
            assert(originalLabels.SequenceEqual(Enumerable.Range(0, GetMenuItemCount(menu)).Select(i => Label(menu, i))), "Supplement must preserve all background entries");
            var ownsCommand = type.GetMethod("OwnsCommand", flags)!;
            foreach (int i in Enumerable.Range(0, GetMenuItemCount(sharing)))
                assert((bool)ownsCommand.Invoke(supplement, [GetMenuItemID(sharing, i)])!, "Sharing commands must route to supplemental session");
            assert(!(bool)ownsCommand.Invoke(supplement, [1u])!, "Background commands must retain original session");
            var ownsMessage = type.GetMethod("OwnsMessage", flags)!;
            assert((bool)ownsMessage.Invoke(supplement, [0x117, sharing, new IntPtr(index)])!, "Native sharing popup messages must route to folder handler");
            assert(!(bool)ownsMessage.Invoke(supplement, [0x117, menu, IntPtr.Zero])!, "Root popup messages must retain background handler");
            type.GetMethod("HandleMenuMsg", flags)!.Invoke(supplement, [0x117u, sharing, new IntPtr(index)]);
            assert(GetMenuItemCount(sharing) == 2, "Forwarding actual popup initialization must retain sharing commands");
            // Exercise invocation routing with a recording handler, never a real sharing command.
            using (var invocationFixture = (IDisposable)Activator.CreateInstance(type, nonPublic: true)!)
            {
                var recording = new RecordingContextMenu();
                var recordingSession = new NativeContextMenu(recording);
                type.GetField("_folder", flags)!.SetValue(invocationFixture, recordingSession);
                try
                {
                    uint command = GetMenuItemID(sharing, 1);
                    type.GetMethod("InvokeCommand", flags)!.Invoke(invocationFixture, [hwnd, command]);
                    assert(recording.Calls == 1, "Sharing selection must invoke its owning session once");
                    assert(recording.Verb == new IntPtr(command - 0x4000), "Sharing invocation must subtract supplemental command base");
                    assert((recording.Mask & CMIC.CMIC_MASK_UNICODE) == 0, "Numeric sharing command must use lpVerb rather than empty lpVerbW");
                }
                finally
                {
                    // The recording handler is managed; it must not be released as a COM RCW.
                    typeof(NativeContextMenu).GetField("_contextMenu", flags)!.SetValue(recordingSession, null);
                }
            }
            var repeated = (IDisposable?)type.GetMethod("TryCreate", flags)!.Invoke(null, [path, hwnd, background, menu]);
            repeated?.Dispose();
            assert(repeated == null && GetSubMenu(menu, index) == sharing, "Populated native sharing submenu must remain intact");
            supplement!.Dispose(); supplement = null;
            assert(GetMenuItemCount(sharing) == 2, "Background root must own transplanted submenu until it closes");
            Console.WriteLine("Native sharing: " + string.Join(", ", labels));
        }
        finally
        {
            supplement?.Dispose();
            if (menu != IntPtr.Zero) DestroyMenu(menu);
            background?.Dispose();
            if (folder != null) Marshal.ReleaseComObject(folder);
            if (folderPointer != IntPtr.Zero) Marshal.Release(folderPointer);
            if (desktop != null) Marshal.ReleaseComObject(desktop);
            if (pidl != IntPtr.Zero) Marshal.FreeCoTaskMem(pidl);
        }
    }

    private static string Label(IntPtr menu, int index)
    {
        var text = new StringBuilder(512);
        GetMenuString(menu, (uint)index, text, text.Capacity, 0x400);
        return text.ToString();
    }

    private sealed class RecordingContextMenu : IContextMenu
    {
        internal int Calls;
        internal IntPtr Verb;
        internal CMIC Mask;
        public int QueryContextMenu(IntPtr menu, uint index, uint first, uint last, CMF flags) => 0;
        public int GetCommandString(IntPtr command, GCS flags, IntPtr reserved, IntPtr text, uint capacity) => 0;
        public int InvokeCommand(ref CMINVOKECOMMANDINFOEX info)
        {
            Calls++; Verb = info.lpVerb; Mask = info.fMask;
            return 0;
        }
    }

    [DllImport("shell32.dll", CharSet = CharSet.Unicode)] private static extern int SHParseDisplayName(string name, IntPtr context, out IntPtr pidl, uint attributes, out uint result);
    [DllImport("shell32.dll")] private static extern int SHGetDesktopFolder(out IShellFolder folder);
    [DllImport("user32.dll")] private static extern IntPtr CreatePopupMenu();
    [DllImport("user32.dll")] private static extern bool DestroyMenu(IntPtr menu);
    [DllImport("user32.dll")] private static extern int GetMenuItemCount(IntPtr menu);
    [DllImport("user32.dll")] private static extern IntPtr GetSubMenu(IntPtr menu, int index);
    [DllImport("user32.dll")] private static extern uint GetMenuItemID(IntPtr menu, int index);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern int GetMenuString(IntPtr menu, uint item, StringBuilder text, int capacity, uint flags);
}

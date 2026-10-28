using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Interop;
using System.Windows.Threading;
using FastExplorer.ShellContextMenu;
using Vanara.PInvoke;
using static Vanara.PInvoke.Shell32;

internal static class PropertiesRegression
{
    const BindingFlags Hidden = BindingFlags.Static | BindingFlags.NonPublic;
    internal static void Run(Window owner, string root, Action<bool, string> assert)
    {
        var recording = new PropertiesCommandMenu();
        using (var commandMenu = new ContextMenuLibrary.ContextMenu(recording))
        {
            try
            {
                assert(commandMenu.GetCommandString(7, ContextMenuLibrary.GCS.GCS_VERBW) == "properties",
                    "Native properties recognition must use the canonical verb");
                assert(recording.Offset == 7 && recording.Capacity == 260,
                    "Native command offset is relative to idCmdFirst; Unicode capacity is characters, not bytes");
            }
            finally
            {
                typeof(ContextMenuLibrary.ContextMenu).GetField("_contextMenu", BindingFlags.Instance | BindingFlags.NonPublic)!.SetValue(commandMenu, null);
            }
        }
        var invoker = typeof(FilesContextMenuWrapper).GetProperty("PropertiesInvoker", Hidden)!;
        var error = typeof(FilesContextMenuWrapper).GetProperty("PropertiesErrorOverride", Hidden)!;
        var native = typeof(FilesContextMenu).GetProperty("PropertiesInvocationOverride", Hidden)!;
        var oldInvoker = invoker.GetValue(null);
        var oldError = error.GetValue(null);
        var oldNative = native.GetValue(null);
        var hwnd = new WindowInteropHelper(owner).Handle;
        void Wait(Task task)
        {
            var watch = Stopwatch.StartNew();
            while (!task.IsCompleted && watch.Elapsed < TimeSpan.FromSeconds(30))
            { Dispatcher.CurrentDispatcher.Invoke(() => { }, DispatcherPriority.ApplicationIdle); Thread.Sleep(5); }
            assert(task.IsCompleted, "Properties task must finish without blocking WPF");
            task.GetAwaiter().GetResult();
        }
        var files = Enumerable.Range(1, 10).Select(n => Path.Combine(root, $"日本語 file {n}.txt")).ToArray();
        foreach (var file in files) File.WriteAllText(file, "properties fixture");
        var folder = Path.Combine(root, "folder one"); Directory.CreateDirectory(folder);
        var folder2 = Path.Combine(root, "folder two"); Directory.CreateDirectory(folder2);
        var png = Path.Combine(root, "image.png"); File.WriteAllBytes(png, Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/l9sAAAAASUVORK5CYII="));
        var exe = Path.Combine(root, "application.exe"); File.Copy(Environment.ProcessPath!, exe, true);
        var longFolder = Path.Combine(root, new string('a', 100), new string('b', 100)); Directory.CreateDirectory(longFolder);
        var longPath = Path.Combine(longFolder, "日本語 long file name.txt"); File.WriteAllText(longPath, "fixture");
        try
        {
            int calls = 0;
            string[]? received = null;
            var pending = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
            invoker.SetValue(null, (Func<string[], IntPtr, Task>)((paths, window) =>
            {
                calls++; received = paths;
                assert(window == hwnd, "Properties must receive the real owner HWND");
                return pending.Task;
            }));
            foreach (var selection in new[] { new[] { files[0] }, new[] { folder }, files[..2], files,
                new[] { folder, folder2 }, new[] { files[0], folder }, new[] { files[0], png } }.Select(paths => paths.ToArray()))
            {
                var snapshot = selection.ToArray();
                FilesContextMenuWrapper.ShowContextMenu(selection, owner, 0, 0, placementTarget: owner);
                var menu = (ContextMenu)typeof(FilesContextMenuWrapper).GetField("_currentContextMenu", Hidden)!.GetValue(null)!;
                var item = menu.Items.OfType<MenuItem>().Single(i => i.Uid == "BuiltIn.Properties");
                int before = calls;
                item.RaiseEvent(new RoutedEventArgs(MenuItem.ClickEvent, item));
                assert(calls == before + 1 && received!.SequenceEqual(snapshot), "One click must invoke the whole exact selection once");
                assert(!menu.IsOpen, "Menu closure must not cancel queued properties");
                selection[0] = "changed after click";
                assert(received!.SequenceEqual(snapshot), "Selection passed to Shell must be a snapshot");
            }
            pending.SetResult();
            Dispatcher.CurrentDispatcher.Invoke(() => { }, DispatcherPriority.ApplicationIdle);

            Exception? reported = null;
            error.SetValue(null, (Func<Exception, Task>)(ex => { reported = ex; return Task.CompletedTask; }));
            var show = typeof(FilesContextMenuWrapper).GetMethod("ShowSelectionPropertiesAsync", Hidden)!;
            var denied = new COMException("access denied fixture", unchecked((int)0x80070005));
            invoker.SetValue(null, (Func<string[], IntPtr, Task>)((_, _) => Task.FromException(denied)));
            Wait((Task)show.Invoke(null, [new[] { files[0] }, owner])!);
            assert(ReferenceEquals(reported, denied), "Shell error and HRESULT must reach the error presenter");
            foreach (Exception cancellation in new Exception[] { new OperationCanceledException(), new COMException("cancel", unchecked((int)0x800704C7)) })
            {
                reported = null;
                invoker.SetValue(null, (Func<string[], IntPtr, Task>)((_, _) => Task.FromException(cancellation)));
                Wait((Task)show.Invoke(null, [new[] { files[0] }, owner])!);
                assert(reported == null, "Normal Shell cancellation must not display an error");
            }

            Console.WriteLine("Properties UI dispatch/error checks passed; starting native binding checks.");
            int? workerId = null;
            int nativeCalls = 0;
            native.SetValue(null, (Func<IContextMenu, CMINVOKECOMMANDINFOEX, HRESULT>)((menu, info) =>
            {
                nativeCalls++;
                assert(Thread.CurrentThread.GetApartmentState() == ApartmentState.STA, "Shell must run on STA");
                assert(Dispatcher.CurrentDispatcher != owner.Dispatcher, "Shell must not run on the WPF UI thread");
                workerId ??= Environment.CurrentManagedThreadId;
                assert(workerId == Environment.CurrentManagedThreadId, "Properties must retain the same living STA across calls");
                assert(info.hwnd == hwnd && info.cbSize == Marshal.SizeOf<CMINVOKECOMMANDINFOEX>(), "Native invocation must contain owner and EX size");
                assert((info.fMask & CMIC.CMIC_MASK_UNICODE) != 0 && Marshal.PtrToStringAnsi(info.lpVerb) == "properties" && info.lpVerbW?.ToString() == "properties", "Canonical properties verb must be valid in ANSI and Unicode");
                return HRESULT.S_OK;
            }));
            // Real Shell binding / QueryContextMenu; only final dialog invocation is intercepted.
            foreach (var selection in new[] { new[] { files[0] }, new[] { folder }, files[..2], files,
                new[] { folder, folder2 }, new[] { files[0], folder }, new[] { files[0], png }, new[] { exe }, new[] { longPath } })
            { Console.WriteLine("Shell properties binding: " + string.Join("; ", selection)); Wait(FilesContextMenu.ShowPropertiesAsync(selection, hwnd)); }
            assert(nativeCalls == 9, "Shell must receive one invocation per selection, never one per file");
            var other = Path.Combine(folder, "different parent.txt"); File.WriteAllText(other, "fixture");
            try { Wait(FilesContextMenu.ShowPropertiesAsync([files[0], other], hwnd)); assert(false, "Cross-parent PIDLs must be rejected"); }
            catch (NotSupportedException) { assert(true, "Cross-parent restriction must be explicit"); }
            native.SetValue(null, (Func<IContextMenu, CMINVOKECOMMANDINFOEX, HRESULT>)((_, _) => (HRESULT)denied.HResult));
            try { Wait(FilesContextMenu.ShowPropertiesAsync([files[0]], hwnd)); assert(false, "Native HRESULT must propagate"); }
            catch (Exception ex) when (ex.HResult == denied.HResult) { assert(true, "Original HRESULT must be preserved"); }
            try { Wait(FilesContextMenu.ShowPropertiesAsync([Path.Combine(root, "missing.txt")], hwnd)); assert(false, "Missing file must fail"); }
            catch (Exception ex) when (ex is FileNotFoundException or COMException) { assert(true, "Missing target reports a failure"); }
            try { FilesContextMenu.ShowPropertiesAsync([files[0]], IntPtr.Zero).GetAwaiter().GetResult(); assert(false, "Null owner must be rejected"); }
            catch (ArgumentException) { assert(true, "Invalid owner is diagnosed"); }
        }
        finally
        {
            invoker.SetValue(null, oldInvoker); error.SetValue(null, oldError); native.SetValue(null, oldNative);
        }
    }
    private sealed class PropertiesCommandMenu : ContextMenuLibrary.IContextMenu
    {
        internal int Offset;
        internal uint Capacity;
        public int QueryContextMenu(IntPtr menu, uint index, uint first, uint last, ContextMenuLibrary.CMF flags) => 0;
        public int InvokeCommand(ref ContextMenuLibrary.CMINVOKECOMMANDINFOEX info) => 0;
        public int GetCommandString(IntPtr offset, ContextMenuLibrary.GCS flags, IntPtr reserved, IntPtr buffer, uint capacity)
        {
            Offset = (int)offset; Capacity = capacity;
            var verb = "properties\0".ToCharArray();
            Marshal.Copy(verb, 0, buffer, verb.Length);
            return 0;
        }
    }
}
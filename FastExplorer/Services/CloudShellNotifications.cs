using System.Runtime.InteropServices;
using System.Windows.Interop;

namespace FastExplorer.Services;

/// <summary>One ref-counted message-only window. Only invalidates metadata, never queries rows here.</summary>
internal sealed class CloudShellNotifications : IDisposable
{
    private static CloudShellNotifications? _shared;
    private int _users;
    private readonly HwndSource _window;
    private readonly uint _registration;
    private const int Message = 0x8000 + 173;
    [StructLayout(LayoutKind.Sequential)] private struct Entry { internal IntPtr Pidl; [MarshalAs(UnmanagedType.Bool)] internal bool Recursive; }
    [DllImport("shell32.dll")] private static extern uint SHChangeNotifyRegister(IntPtr window, int sources, uint events, uint message, int count, ref Entry entry);
    [DllImport("shell32.dll")] private static extern bool SHChangeNotifyDeregister(uint registration);
    [DllImport("shell32.dll")] private static extern IntPtr SHChangeNotification_Lock(IntPtr change, uint process, out IntPtr pidls, out uint events);
    [DllImport("shell32.dll")] private static extern bool SHChangeNotification_Unlock(IntPtr handle);
    [DllImport("shell32.dll", CharSet = CharSet.Unicode)] private static extern bool SHGetPathFromIDListEx(IntPtr pidl, System.Text.StringBuilder path, uint length, uint flags);
    private CloudShellNotifications()
    {
        _window = new(new HwndSourceParameters("FastExplorer cloud status changes") { ParentWindow = new IntPtr(-3), WindowStyle = 0, Width = 0, Height = 0 });
        _window.AddHook(Hook);
        var entry = new Entry { Pidl = IntPtr.Zero, Recursive = true };
        _registration = SHChangeNotifyRegister(_window.Handle, 0x8003, 0x00023FFF, Message, 1, ref entry);
        if (_registration == 0)
        {
            _window.RemoveHook(Hook); _window.Dispose();
            throw new InvalidOperationException("SHChangeNotifyRegister failed; FileSystemWatcher and F5 remain available.");
        }
    }
    internal static IDisposable? Acquire()
    {
        try { var shared = _shared ??= new(); shared._users++; return new Lease(shared); }
        catch (Exception ex) { System.Diagnostics.Trace.WriteLine("Cloud status notifications: " + ex.Message); return null; }
    }
    private sealed class Lease(CloudShellNotifications owner) : IDisposable
    {
        private CloudShellNotifications? _owner = owner;
        public void Dispose() { if (_owner is not { } current) return; _owner = null; if (--current._users == 0) current.Dispose(); }
    }
    private IntPtr Hook(IntPtr window, int message, IntPtr wParam, IntPtr lParam, ref bool handled)
    {
        if (message != Message) return IntPtr.Zero;
        var locked = SHChangeNotification_Lock(wParam, unchecked((uint)lParam.ToInt64()), out var pidls, out uint events);
        if (locked == IntPtr.Zero) return IntPtr.Zero;
        try
        {
            for (int i = 0; i < 2; i++)
            {
                var pidl = Marshal.ReadIntPtr(pidls, i * IntPtr.Size); if (pidl == IntPtr.Zero) continue;
                var path = new System.Text.StringBuilder(32768);
                if (SHGetPathFromIDListEx(pidl, path, 32768, 0))
                    CloudStatusCache.Shared.Invalidate(path.ToString(), folder: (events & (0x1000 | 0x20000 | 0x10)) != 0);
            }
        }
        catch (Exception ex) { System.Diagnostics.Trace.WriteLine("Cloud status notification: " + ex.Message); }
        finally { SHChangeNotification_Unlock(locked); }
        handled = true; return IntPtr.Zero;
    }
    public void Dispose()
    {
        if (_registration != 0) SHChangeNotifyDeregister(_registration);
        _window.RemoveHook(Hook); _window.Dispose();
        if (ReferenceEquals(_shared, this)) _shared = null;
    }
}

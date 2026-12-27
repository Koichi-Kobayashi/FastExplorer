using System.IO;
using System.Security.Principal;

namespace FastExplorer.Services;

// この Mutex は通常起動には使わない。非表示で待機している間だけ UI スレッドが所有する。
internal sealed class StandbyLease : IDisposable
{
    private readonly Mutex _gate;
    private readonly EventWaitHandle _event;
    private readonly RegisteredWaitHandle _wait;
    private static string Scope()
    {
        using var identity = WindowsIdentity.GetCurrent();
        var sid = identity.User ?? throw new UnauthorizedAccessException();
        var bytes = new byte[sid.BinaryLength];
        sid.GetBinaryForm(bytes, 0);
        var path = Path.Combine(SharedPersistence.DirectoryPath, "window_settings.json");
        return @"Local\FastExplorer.Standby.v1." + Convert.ToHexString(bytes) + "." + SharedPersistence.Identity(path);
    }
    private StandbyLease(Mutex gate, string scope, Action<StandbyLease> retire)
    {
        _gate = gate;
        _event = new EventWaitHandle(false, EventResetMode.AutoReset, scope + ".Retire.WPF");
        _wait = ThreadPool.RegisterWaitForSingleObject(_event, (_, _) => retire(this), null, Timeout.Infinite, false);
    }
    internal static StandbyLease? Claim(Action<StandbyLease> retire)
    {
        string scope = Scope();
        var gate = new Mutex(false, scope);
        bool entered;
        try { entered = gate.WaitOne(0); }
        catch (AbandonedMutexException) { entered = true; }
        if (!entered) { gate.Dispose(); return null; }
        try { return new StandbyLease(gate, scope, retire); }
        catch { gate.ReleaseMutex(); gate.Dispose(); throw; }
    }
    internal static void Ready()
    {
        try
        {
            if (EventWaitHandle.TryOpenExisting(Scope() + ".Retire.Rust", out var peer))
                using (peer) peer.Set();
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or WaitHandleCannotBeOpenedException)
        { System.Diagnostics.Trace.WriteLine(ex.Message); }
    }
    public void Dispose()
    {
        _wait.Unregister(null);
        _event.Dispose();
        _gate.ReleaseMutex();
        _gate.Dispose();
    }
}

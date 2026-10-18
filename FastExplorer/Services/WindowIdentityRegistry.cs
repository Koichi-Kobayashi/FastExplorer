using System.Diagnostics;
using System.IO.MemoryMappedFiles;
using System.Security.Principal;
using System.Runtime.InteropServices;

namespace FastExplorer.Services;

/// <summary>同じユーザー・セッションのウィンドウ数と色の割り当てをプロセス間で共有する。</summary>
internal sealed class WindowIdentityRegistry : IDisposable
{
    private const int Capacity = 256;
    private const int RecordSize = 32;
    private readonly Mutex _gate;
    private readonly MemoryMappedFile _memory;
    private readonly MemoryMappedViewAccessor _view;
    private readonly long _started = Process.GetCurrentProcess().StartTime.ToUniversalTime().Ticks;
    internal uint ChangeMessage { get; }

    internal WindowIdentityRegistry(string? scope = null)
    {
        scope ??= $"{WindowsIdentity.GetCurrent().User?.Value}.{Process.GetCurrentProcess().SessionId}";
        string name = @"Local\FastExplorer.WindowIdentity.v2." + scope;
        ChangeMessage = RegisterWindowMessage(name + ".Changed");
        if (ChangeMessage == 0) throw new System.ComponentModel.Win32Exception(Marshal.GetLastWin32Error());
        _gate = new Mutex(false, name + ".Lock");
        try
        {
            _memory = MemoryMappedFile.CreateOrOpen(name, Capacity * RecordSize);
            try { _view = _memory.CreateViewAccessor(); }
            catch { _memory.Dispose(); throw; }
        }
        catch { _gate.Dispose(); throw; }
    }

    internal sealed class Lease(WindowIdentityRegistry owner, int slot, long token) : IDisposable
    {
        internal int Slot => slot;
        internal void BindWindow(IntPtr handle) => owner.BindWindow(slot, token, handle);
        public void Dispose() => owner.Release(slot, token);
    }

    internal Lease? Register()
    {
        if (!Enter(250)) return null;
        bool changed = false;
        try
        {
            CountAndPrune(out changed);
            for (int slot = 0; slot < Capacity; slot++)
            {
                long offset = slot * RecordSize;
                if (_view.ReadInt32(offset) != 0) continue;
                long token = Random.Shared.NextInt64(1, long.MaxValue);
                _view.Write(offset + 8, _started);
                _view.Write(offset + 16, token);
                _view.Write(offset + 24, 0L);
                _view.Write(offset, Environment.ProcessId);
                changed = true;
                return new Lease(this, slot, token);
            }
            return null;
        }
        finally { Exit(changed); }
    }

    internal bool TryGetCount(out int count)
    {
        count = 0;
        // 他のプロセスが更新中なら呼び出し側で再試行し、UIを待たせない。
        if (!Enter(0)) return false;
        bool changed = false;
        try { count = CountAndPrune(out changed); return true; }
        finally { Exit(changed); }
    }

    private int CountAndPrune(out bool changed)
    {
        changed = false;
        int count = 0;
        var live = new Dictionary<(int, long), bool>();
        for (int slot = 0; slot < Capacity; slot++)
        {
            long offset = slot * RecordSize;
            int pid = _view.ReadInt32(offset);
            if (pid == 0) continue;
            long started = _view.ReadInt64(offset + 8);
            var key = (pid, started);
            if (!live.TryGetValue(key, out bool alive))
            {
                if (pid == Environment.ProcessId) alive = started == _started;
                else
                {
                    try
                    {
                        using var process = Process.GetProcessById(pid);
                        alive = !process.HasExited && process.StartTime.ToUniversalTime().Ticks == started;
                    }
                    catch (Exception ex) when (ex is ArgumentException or InvalidOperationException) { alive = false; }
                    // アクセス制限時は稼働中として扱い、使用中の色を奪わない。
                    catch (System.ComponentModel.Win32Exception) { alive = true; }
                }
                live[key] = alive;
            }
            if (alive) count++;
            else { _view.Write(offset, 0); changed = true; }
        }
        return count;
    }

    private bool Enter(int milliseconds)
    {
        try { return _gate.WaitOne(milliseconds); }
        catch (AbandonedMutexException) { return true; }
    }

    private void Release(int slot, long token)
    {
        // 登録処理は短いが、終了時にも上限を設ける。残った記録は終了検知で回収される。
        if (!Enter(250)) return;
        bool changed = false;
        try
        {
            long offset = slot * RecordSize;
            if (_view.ReadInt32(offset) == Environment.ProcessId && _view.ReadInt64(offset + 16) == token)
            {
                _view.Write(offset, 0);
                changed = true;
            }
        }
        finally { Exit(changed); }
    }

    private void BindWindow(int slot, long token, IntPtr handle)
    {
        if (!Enter(250)) return;
        try
        {
            long offset = slot * RecordSize;
            if (_view.ReadInt32(offset) == Environment.ProcessId && _view.ReadInt64(offset + 16) == token)
                _view.Write(offset + 24, handle.ToInt64());
        }
        finally { _gate.ReleaseMutex(); }
    }

    private void Exit(bool changed)
    {
        List<(IntPtr Handle, int Pid)>? targets = null;
        try
        {
            if (changed)
            {
                targets = new();
                for (int slot = 0; slot < Capacity; slot++)
                {
                    long offset = slot * RecordSize;
                    int pid = _view.ReadInt32(offset);
                    long handle = _view.ReadInt64(offset + 24);
                    if (pid != 0 && handle != 0) targets.Add((new IntPtr(handle), pid));
                }
            }
        }
        finally { _gate.ReleaseMutex(); }
        // ブロードキャストではなく登録されたHWNDへ送る。非表示の所有ウィンドウにも届く。
        // ロック解放後の非同期通知なので相手のUIを待たず、受信側が最新の一覧を読む。
        if (targets == null) return;
        foreach (var target in targets)
        {
            GetWindowThreadProcessId(target.Handle, out uint pid);
            if (pid == (uint)target.Pid) PostMessage(target.Handle, ChangeMessage, IntPtr.Zero, IntPtr.Zero);
        }
    }

    [DllImport("user32.dll")]
    private static extern uint GetWindowThreadProcessId(IntPtr window, out uint processId);

    [DllImport("user32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern uint RegisterWindowMessage(string message);

    [DllImport("user32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool PostMessage(IntPtr window, uint message, IntPtr wParam, IntPtr lParam);

    public void Dispose()
    {
        _view.Dispose();
        _memory.Dispose();
        _gate.Dispose();
    }
}

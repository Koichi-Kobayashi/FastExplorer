using System.Diagnostics;
using System.IO;
using System.IO.Pipes;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Security.Principal;
using System.Text;

namespace FastExplorer.Services;

// WPFを参照しない起動入口。別ユーザー・セッション・別の配置先とは共有しない。
internal sealed class ResidentActivation : IDisposable
{
    private const int MaximumMessageBytes = 32768;
    private static readonly string Scope = CreateScope();
    private readonly CancellationTokenSource _stop = new();
    private readonly EventWaitHandle _available;
    private readonly Func<string?, CancellationToken, Task<bool>> _activate;
    private readonly Task _listener;
    internal Task Completion => _listener;

    internal ResidentActivation(Func<string?, CancellationToken, Task<bool>> activate)
    {
        _activate = activate;
        _available = new EventWaitHandle(false, EventResetMode.ManualReset, EventName(Environment.ProcessId));
        _available.Reset();
        _listener = ListenAsync();
    }

    internal void SetAvailable(bool available)
    {
        if (available) _available.Set(); else _available.Reset();
    }

    internal static async Task<bool> TryForwardAsync(string[] args, IEnumerable<int>? candidates = null)
    {
        // タブ移動用--single-tab、位置指定などは独立した新しいウィンドウを維持する。
        if (args.Length > 1 || args.Length == 1 && args[0].StartsWith("--", StringComparison.Ordinal)) return false;
        if (args.Length == 1)
        {
            var path = args[0].Trim().Trim('"');
            // 相対パスは呼び出し元の作業フォルダーで解釈するため、通常起動へ渡す。
            if (!Path.IsPathFullyQualified(path) && !path.StartsWith("shell:", StringComparison.OrdinalIgnoreCase) &&
                !path.StartsWith("tag:", StringComparison.OrdinalIgnoreCase)) return false;
        }
        // 起動入口でJSONのリフレクション初期化を行わず、版・パス有無・UTF-8だけを送る。
        var pathBytes = Encoding.UTF8.GetBytes(args.Length == 0 ? string.Empty : args[0]);
        byte[] payload = new byte[pathBytes.Length + 2];
        payload[0] = 1; payload[1] = args.Length == 0 ? (byte)0 : (byte)1;
        pathBytes.CopyTo(payload, 2);
        if (payload.Length > MaximumMessageBytes) return false;
        foreach (int pid in candidates ?? CandidateProcesses())
        {
            try
            {
                using var available = EventWaitHandle.OpenExisting(EventName(pid));
                if (!available.WaitOne(0)) continue;
                using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(2));
                using var pipe = new NamedPipeClientStream(".", PipeName(pid), PipeDirection.InOut, PipeOptions.Asynchronous | PipeOptions.CurrentUserOnly);
                await pipe.ConnectAsync(150, timeout.Token).ConfigureAwait(false);
                _ = AllowSetForegroundWindow((uint)pid);
                await WriteMessageAsync(pipe, payload, timeout.Token).ConfigureAwait(false);
                byte[] response = new byte[1];
                await pipe.ReadExactlyAsync(response, timeout.Token).ConfigureAwait(false);
                if (response[0] == 1) return true;
            }
            catch (Exception ex) when (ex is IOException or TimeoutException or OperationCanceledException or UnauthorizedAccessException or WaitHandleCannotBeOpenedException)
            {
                // 終了済み・応答不能・再表示の競合時は通常起動へ進む。
            }
        }
        return false;
    }

    private async Task ListenAsync()
    {
        while (!_stop.IsCancellationRequested)
        {
            try
            {
                using var pipe = new NamedPipeServerStream(PipeName(Environment.ProcessId), PipeDirection.InOut, 1,
                    PipeTransmissionMode.Byte, PipeOptions.Asynchronous | PipeOptions.CurrentUserOnly);
                await pipe.WaitForConnectionAsync(_stop.Token).ConfigureAwait(false);
                using var timeout = CancellationTokenSource.CreateLinkedTokenSource(_stop.Token);
                timeout.CancelAfter(TimeSpan.FromMilliseconds(1500));
                byte[] length = new byte[4];
                await pipe.ReadExactlyAsync(length, timeout.Token).ConfigureAwait(false);
                int count = System.Buffers.Binary.BinaryPrimitives.ReadInt32LittleEndian(length);
                if (count is <= 0 or > MaximumMessageBytes) continue;
                byte[] payload = new byte[count];
                await pipe.ReadExactlyAsync(payload, timeout.Token).ConfigureAwait(false);
                bool valid = count >= 2 && payload[0] == 1 && (payload[1] == 1 || payload[1] == 0 && count == 2);
                string? path = valid && payload[1] == 1 ? new UTF8Encoding(false, true).GetString(payload, 2, count - 2) : null;
                bool accepted = false;
                if (valid)
                {
                    try { accepted = await _activate(path, timeout.Token).WaitAsync(timeout.Token).ConfigureAwait(false); }
                    catch (Exception ex) { Trace.WriteLine($"Resident activation failed: {ex}"); }
                }
                await pipe.WriteAsync(new byte[] { accepted ? (byte)1 : (byte)0 }, timeout.Token).ConfigureAwait(false);
            }
            catch (Exception ex) when (ex is IOException or OperationCanceledException or DecoderFallbackException)
            {
                // 切断や不完全な要求があっても次の接続を受け付ける。
                if (!_stop.IsCancellationRequested)
                    try { await Task.Delay(30, _stop.Token).ConfigureAwait(false); } catch (OperationCanceledException) { }
            }
            catch (UnauthorizedAccessException) { return; }
        }
    }

    private static async Task WriteMessageAsync(Stream pipe, byte[] payload, CancellationToken ct)
    {
        byte[] length = new byte[4];
        System.Buffers.Binary.BinaryPrimitives.WriteInt32LittleEndian(length, payload.Length);
        await pipe.WriteAsync(length, ct).ConfigureAwait(false);
        await pipe.WriteAsync(payload, ct).ConfigureAwait(false);
    }

    private static IEnumerable<int> CandidateProcesses()
    {
        using var current = Process.GetCurrentProcess();
        var ids = new List<int>();
        foreach (var process in Process.GetProcessesByName(current.ProcessName))
        {
            using (process)
            {
                try { if (process.Id != current.Id && process.SessionId == current.SessionId) ids.Add(process.Id); }
                catch (Exception ex) when (ex is InvalidOperationException or System.ComponentModel.Win32Exception) { }
            }
        }
        return ids;
    }

    private static string CreateScope()
    {
        using var identity = WindowsIdentity.GetCurrent();
        using var process = Process.GetCurrentProcess();
        string key = identity.User?.Value + "|" + process.SessionId + "|" + Environment.ProcessPath?.ToUpperInvariant();
        if (Environment.GetEnvironmentVariable("FAST_EXPLORER_SETTINGS_DIR") is { } profile)
            key += "|" + Path.GetFullPath(profile).ToUpperInvariant();
        return Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(key)))[..24];
    }
    internal static IDisposable? ReservePrewarm()
    {
        var marker = new Mutex(false, $"Local\\FastExplorer.Prewarm.{Scope}", out bool created);
        if (created)
        {
            foreach (int pid in CandidateProcesses())
            {
                if (!EventWaitHandle.TryOpenExisting(EventName(pid), out var available)) continue;
                using (available)
                    if (available.WaitOne(0)) { marker.Dispose(); return null; }
            }
            return marker;
        }
        marker.Dispose();
        return null;
    }

    private static string PipeName(int pid) => $"FastExplorer.Resident.{Scope}.{pid}";
    private static string EventName(int pid) => $"Local\\FastExplorer.Resident.{Scope}.{pid}";
    [DllImport("user32.dll")] private static extern bool AllowSetForegroundWindow(uint processId);

    private bool _disposed;
    public void Dispose()
    {
        if (_disposed) return;
        _disposed = true;
        _available.Reset();
        _stop.Cancel();
        _available.Dispose();
        // ListenAsyncがTokenを参照し終わってから解放する。
        _ = _listener.ContinueWith(_ => _stop.Dispose(), TaskScheduler.Default);
    }
}

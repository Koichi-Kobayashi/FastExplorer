using System.Diagnostics;
using System.IO;
using System.IO.Pipes;
using System.Text;
using System.Text.Json;
using System.Windows.Media.Imaging;

namespace FastExplorer.Services;

/// <summary>Serialized private IPC. No third-party overlay RCW is ever created in the UI process.</summary>
internal static class IsolatedShellOverlay
{
    private sealed record Request(string Path, string[] Excluded, int Pixels = 0, int BaseIndex = 0, int Slot = 0, bool Shutdown = false);
    private sealed record Packet(string Kind, string? Active = null, bool Success = false, int BaseIndex = 0,
        int Slot = 0, string? Composite = null, string? Key = null, string? Badge = null);
    private static readonly Client Shared = new();
    internal static ShellOverlayNative.Descriptor Query(string path) => Shared.Query(path);
    internal static BitmapSource? Render(ShellOverlayNative.Descriptor descriptor, int pixels) => Shared.Render(descriptor, pixels);
    internal static void Shutdown() => Shared.Dispose();

    internal sealed class Client : IDisposable
    {
        private readonly object Gate = new();
        private readonly CancellationTokenSource _stop = new();
        private int _stopping;
        private readonly HashSet<string> Excluded = new(StringComparer.OrdinalIgnoreCase);
        private NamedPipeServerStream? _pipe;
        private StreamReader? _reader;
        private StreamWriter? _writer;
        private Process? _process;
        private int _failures;
        private string? _active;
        private long _retryAfter;
        private readonly Dictionary<string, BitmapSource> _badges = new(StringComparer.Ordinal);
        private readonly Func<ProcessStartInfo, Process?> _start;
        private readonly TimeSpan _timeout;
        private readonly Func<long> _clock;
        internal Client(Func<ProcessStartInfo, Process?>? start = null, TimeSpan? timeout = null, Func<long>? clock = null)
        { _start = start ?? Process.Start; _timeout = timeout ?? TimeSpan.FromSeconds(2); _clock = clock ?? (() => Environment.TickCount64); }

        internal ShellOverlayNative.Descriptor Query(string path)
        {
            if (Volatile.Read(ref _stopping) != 0) return default;
            // Emergency rollback without changing the persisted settings schema. Restart to apply.
            if (Environment.GetEnvironmentVariable("FASTEXPLORER_SHELL_OVERLAYS")?.Equals("legacy", StringComparison.OrdinalIgnoreCase) == true)
                return ShellOverlayNative.Query(path);
            lock (Gate) return Exchange(new Request(path, Excluded.ToArray()), false);
        }

        internal BitmapSource? Render(ShellOverlayNative.Descriptor descriptor, int pixels)
        {
            lock (Gate)
            {
                if (Volatile.Read(ref _stopping) != 0) return null;
                // Image-list indices belong to the child that obtained them, never to the UI process.
                if (_process is not { HasExited: false } || descriptor.ProviderKey?.StartsWith(_process.Id + ":", StringComparison.Ordinal) != true) return null;
                return Exchange(new Request("", [], pixels, descriptor.BaseIndex, descriptor.Badge == null ? descriptor.OverlaySlot : 0), true).Composite;
            }
        }

        private ShellOverlayNative.Descriptor Exchange(Request request, bool render)
        {
            lock (Gate)
            {
                if (Volatile.Read(ref _stopping) != 0) return default;
                if (_failures >= 3 || _clock() < _retryAfter) return default;
                try
                {
                    if (!render) EnsureWorker();
                    _writer!.WriteLine(JsonSerializer.Serialize(request));
                    var deadline = Stopwatch.StartNew();
                    while (deadline.Elapsed < TimeSpan.FromSeconds(15))
                    {
                        // A blocked initialization, IsMemberOf, resource extraction, or Shell call
                        // is interrupted by killing only our dedicated child, never by aborting a STA.
                        // Cancel the actual read, not just a WaitAsync proxy. On return there
                        // is no abandoned read left to fault against the pipe during teardown.
                        using var readStop = CancellationTokenSource.CreateLinkedTokenSource(_stop.Token);
                        readStop.CancelAfter(_timeout);
                        string? line = _reader!.ReadLineAsync(readStop.Token).AsTask().GetAwaiter().GetResult();
                        if (line == null || line.Length > 1024 * 1024) throw new IOException("Overlay worker disconnected");
                        var packet = JsonSerializer.Deserialize<Packet>(line) ?? throw new IOException("Invalid overlay reply");
                        if (packet.Kind == "active") { _active = packet.Active; continue; }
                        if (packet.Kind != "result") throw new IOException("Unexpected overlay reply");
                        _active = null;
                        BitmapSource? badge = null;
                        if (packet.Key != null && packet.Badge != null && !_badges.TryGetValue(packet.Key, out badge))
                        {
                            badge = Decode(packet.Badge);
                            if (_badges.Count >= 256) _badges.Clear();
                            if (badge != null) _badges[packet.Key] = badge;
                        }
                        return new(packet.Success, packet.BaseIndex, packet.Slot, Decode(packet.Composite), packet.Key, badge, true);
                    }
                    throw new TimeoutException("Overlay request exceeded total time budget");
                }
                catch (Exception ex)
                {
                    if (_active != null) Excluded.Add(_active);
                    _failures++;
                    _retryAfter = _clock() + 2000;
                    Trace.WriteLine($"Isolated shell overlay stopped ({_active ?? "Shell/startup"}): {ex.Message}");
                    StopWorker();
                    return default; // The existing ordinary icon remains available.
                }
            }
        }

        private void EnsureWorker()
        {
            if (_process is { HasExited: false } && _pipe?.IsConnected == true) return;
            StopWorker();
            // LOCAL also supports packaged desktop applications' named-object scope.
            string name = @"LOCAL\FastExplorer-overlay-" + Guid.NewGuid().ToString("N");
            _pipe = new NamedPipeServerStream(name, PipeDirection.InOut, 1, PipeTransmissionMode.Byte,
                PipeOptions.Asynchronous | PipeOptions.CurrentUserOnly);
            string executable = Path.ChangeExtension(typeof(IsolatedShellOverlay).Assembly.Location, ".exe");
            var start = new ProcessStartInfo(executable) { UseShellExecute = false, CreateNoWindow = true, WindowStyle = ProcessWindowStyle.Hidden };
            start.ArgumentList.Add("--shell-overlay-worker"); start.ArgumentList.Add(name); start.ArgumentList.Add(Environment.ProcessId.ToString());
            _process = _start(start) ?? throw new IOException("Cannot start overlay worker");
            using var connectStop = CancellationTokenSource.CreateLinkedTokenSource(_stop.Token);
            connectStop.CancelAfter(TimeSpan.FromSeconds(3));
            _pipe.WaitForConnectionAsync(connectStop.Token).GetAwaiter().GetResult();
            _reader = new StreamReader(_pipe, Encoding.UTF8, false, 4096, true);
            _writer = new StreamWriter(_pipe, new UTF8Encoding(false), 4096, true) { AutoFlush = true };
            AppDomain.CurrentDomain.ProcessExit -= OnExit;
            AppDomain.CurrentDomain.ProcessExit += OnExit;
        }
        private void OnExit(object? sender, EventArgs e) => Dispose();
        public void Dispose()
        {
            if (Interlocked.Exchange(ref _stopping, 1) != 0) return;
            // Wake in-flight connect/read operations before waiting for their serialization lock.
            _stop.Cancel();
            lock (Gate)
            {
                AppDomain.CurrentDomain.ProcessExit -= OnExit;
                try { StopWorker(graceful: true); _badges.Clear(); }
                finally { _stop.Dispose(); }
            }
        }
        private void StopWorker(bool graceful = false)
        {
            if (graceful && _process is { HasExited: false } && _writer != null)
            {
                try
                {
                    _writer.WriteLine(JsonSerializer.Serialize(new Request("", [], Shutdown: true)));
                    _process.WaitForExit(250); // RCWs are released on their owning STA; never hold shutdown indefinitely.
                }
                catch (Exception ex) when (ex is IOException or InvalidOperationException)
                { Trace.WriteLine($"Overlay shutdown request failed: {ex.Message}"); }
            }
            // Kill first: disposing a writer must never wait for a wedged child to drain a pipe.
            try { if (_process is { HasExited: false }) _process.Kill(); }
            catch (Exception ex) when (ex is InvalidOperationException or System.ComponentModel.Win32Exception)
            { Trace.WriteLine($"Overlay worker termination failed: {ex.Message}"); }
            // The wrappers leave the pipe open. In particular StreamWriter.Dispose flushes
            // its encoder even with AutoFlush, so the pipe must remain valid until then.
            try
            {
                _reader?.Dispose();
                try { _writer?.Dispose(); }
                catch (IOException ex) { Trace.WriteLine($"Disconnected overlay writer closed: {ex.Message}"); }
            }
            finally
            {
                _reader = null; _writer = null;
                _pipe?.Dispose(); _pipe = null;
                _process?.Dispose(); _process = null; _active = null;
            }
        }
    }

    private static BitmapSource? Decode(string? encoded)
    {
        if (encoded == null) return null;
        using var stream = new MemoryStream(Convert.FromBase64String(encoded));
        var image = new BitmapImage(); image.BeginInit(); image.CacheOption = BitmapCacheOption.OnLoad;
        image.StreamSource = stream; image.EndInit(); image.Freeze(); return image;
    }
    private static string? Encode(BitmapSource? image)
    {
        if (image == null) return null;
        var encoder = new PngBitmapEncoder(); encoder.Frames.Add(BitmapFrame.Create(image));
        using var stream = new MemoryStream(); encoder.Save(stream); return Convert.ToBase64String(stream.ToArray());
    }

    internal static void RunWorker(string pipeName, string parentId)
    {
        if (!pipeName.StartsWith(@"LOCAL\FastExplorer-overlay-", StringComparison.Ordinal) || !int.TryParse(parentId, out int pid)) return;
        using var parent = Process.GetProcessById(pid);
        // Parent crash/termination must not leave a hung native extension process behind.
        using var watchdog = new Timer(_ =>
        {
            try { if (!parent.HasExited) return; } catch { }
            Process.GetCurrentProcess().Kill();
        }, null, 5000, 5000);
        try
        {
            using var pipe = new NamedPipeClientStream(".", pipeName, PipeDirection.InOut, PipeOptions.Asynchronous);
            pipe.Connect(3000);
            using var reader = new StreamReader(pipe, Encoding.UTF8, false, 4096, true);
            using var writer = new StreamWriter(pipe, new UTF8Encoding(false), 4096, true) { AutoFlush = true };
            void Send(Packet packet) => writer.WriteLine(JsonSerializer.Serialize(packet));
            var sta = new StaDispatcherWorker();
            RegisteredShellOverlays? overlays = null;
            try
            {
                while (reader.ReadLine() is { } line)
                {
                    if (line.Length > 131072) break;
                    var request = JsonSerializer.Deserialize<Request>(line);
                    if (request == null) break;
                    if (request.Shutdown) break;
                    var reply = sta.RunAsync(() =>
                    {
                        if (request.Pixels != 0)
                        {
                            int pixels = Math.Clamp(request.Pixels, 16, 512);
                            int list = pixels <= 16 ? 1 : pixels <= 32 ? 0 : pixels <= 48 ? 2 : 4;
                            var image = Helpers.ShellImageList.GetIcon(list, request.BaseIndex, pixels, request.Slot);
                            return new Packet("result", Success: image != null, Composite: Encode(image));
                        }
                        // Registry access and provider activation also stay out of the UI process.
                        RegisteredShellOverlays.Match? match = null;
                        // Let Shell retain its built-in shortcut arrow. Namespace items are not filesystem paths.
                        if (Path.IsPathFullyQualified(request.Path) && !Path.GetExtension(request.Path).Equals(".lnk", StringComparison.OrdinalIgnoreCase)
                            && !Path.GetExtension(request.Path).Equals(".url", StringComparison.OrdinalIgnoreCase))
                        {
                            try
                            {
                                uint attributes = (uint)File.GetAttributes(request.Path);
                                overlays ??= new RegisteredShellOverlays(RegisteredShellOverlays.Enumerate(),
                                    request.Excluded.ToHashSet(StringComparer.OrdinalIgnoreCase), id => Send(new("active", id)));
                                match = overlays.Find(request.Path, attributes);
                            }
                            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or ArgumentException) { }
                        }
                        var shell = ShellOverlayNative.Query(request.Path, overlays: match == null);
                        // Custom slot is an internal presence flag, never a system overlay slot.
                        return new Packet("result", Success: shell.Success, BaseIndex: shell.BaseIndex,
                            Slot: match == null ? shell.OverlaySlot : 1, Composite: Encode(shell.Composite),
                            Key: Environment.ProcessId + ":" + (match?.Key ?? "shell"), Badge: match?.Image);
                    }).GetAwaiter().GetResult();
                    Send(reply);
                }
            }
            finally
            {
                try { sta.RunAsync(() => { overlays?.Dispose(); return true; }).GetAwaiter().GetResult(); }
                finally { sta.ShutdownAsync().GetAwaiter().GetResult(); }
            }
        }
        catch (Exception ex) { Trace.WriteLine($"Overlay worker exiting: {ex.Message}"); }
    }
}

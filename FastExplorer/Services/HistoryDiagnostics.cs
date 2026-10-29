#if DEBUG
using System.Diagnostics;
using System.Diagnostics.Tracing;
using System.IO;
using System.Text.Json;

namespace FastExplorer.Services;

// Disabled without an EventListener or the explicit diagnostic environment switch.
// Never reads file contents. File output is bounded and enabled only on request.
[EventSource(Name = "FastExplorer-History")]
internal sealed class HistoryDiagnostics : EventSource
{
    internal static readonly HistoryDiagnostics Log = new();
    private static readonly AsyncLocal<string?> Request = new();
    private static readonly EventListener? FileLog = Environment.GetEnvironmentVariable("FASTEXPLORER_HISTORY_DIAGNOSTICS") == "1"
        ? new FileListener() : null;

    [NonEvent]
    internal static IDisposable? Begin(bool redo)
        => Log.IsEnabled() ? new RequestScope(redo ? "redo" : "undo") : null;

    [NonEvent]
    internal static void Record(Guid history, string stage, string source = "", string target = "", string detail = "", Exception? error = null)
    {
        if (!Log.IsEnabled()) return;
        Log.Observation(Request.Value ?? "", history.ToString("N"), stage, source, target, detail,
            error?.HResult ?? 0, error?.ToString() ?? "", Environment.CurrentManagedThreadId);
    }

    [Event(1, Level = EventLevel.Informational)]
    public void Observation(string request, string history, string stage, string source, string target,
        string detail, int hresult, string error, int thread)
        => WriteEvent(1, request, history, stage, source, target, detail, hresult, error, thread);

    private sealed class RequestScope : IDisposable
    {
        private readonly string? _previous = Request.Value;
        internal RequestScope(string direction)
        {
            Request.Value = Guid.NewGuid().ToString("N");
            Record(Guid.Empty, direction + ".request");
        }
        public void Dispose() { Record(Guid.Empty, "request.end"); Request.Value = _previous; }
    }

    private sealed class FileListener : EventListener
    {
        private readonly object _gate = new();
        private readonly string _path = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "FastExplorer", "logs", $"History-diagnostics-{DateTime.Now:yyyyMMdd-HHmmss}-{Environment.ProcessId}.jsonl");
        private int _written;
        internal FileListener() => EnableEvents(Log, EventLevel.Informational);
        protected override void OnEventWritten(EventWrittenEventArgs args)
        {
            if (args.EventSource.Name != "FastExplorer-History" || args.EventId != 1) return;
            lock (_gate)
            {
                if (_written++ >= 2000) return;
                try
                {
                    Directory.CreateDirectory(Path.GetDirectoryName(_path)!);
                    File.AppendAllText(_path, JsonSerializer.Serialize(new { time = DateTimeOffset.Now, args.EventName, args.Payload }) + Environment.NewLine);
                }
                catch (Exception error) when (error is IOException or UnauthorizedAccessException)
                { Trace.TraceError("History diagnostic output failed: " + error); }
            }
        }
    }
}
#endif

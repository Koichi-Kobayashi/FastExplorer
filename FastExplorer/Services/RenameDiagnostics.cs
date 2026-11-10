#if DEBUG
using System.Diagnostics;
using System.Diagnostics.Tracing;

namespace FastExplorer.Services;

// Opt-in EventPipe/ETW diagnostics. No file contents are read and no UI disk writes are needed.
[EventSource(Name = "FastExplorer-Rename")]
internal sealed class RenameDiagnostics : EventSource
{
    internal static readonly RenameDiagnostics Log = new();
    private static readonly AsyncLocal<string?> Operation = new();

    [NonEvent]
    internal static IDisposable BeginOperation()
    {
        var previous = Operation.Value;
        Operation.Value = Guid.NewGuid().ToString("N");
        return new Scope("operation", () => Operation.Value = previous);
    }

    [NonEvent]
    internal static IDisposable Measure(string stage) => new Scope(stage);

    [Event(1, Level = EventLevel.Informational)]
    public void Stage(string operation, string stage, string phase, long elapsedMilliseconds, int thread, string apartment) =>
        WriteEvent(1, operation, stage, phase, elapsedMilliseconds, thread, apartment);

    [Event(2, Level = EventLevel.Error)]
    public void Failure(string stage, string exceptionType, int hresult, int win32Code) =>
        WriteEvent(2, stage, exceptionType, hresult, win32Code);

    private sealed class Scope : IDisposable
    {
        private readonly string _stage, _operation;
        private readonly Stopwatch _watch = Stopwatch.StartNew();
        private readonly Action? _complete;
        internal Scope(string stage, Action? complete = null)
        {
            _stage = stage; _operation = Operation.Value ?? "ui"; _complete = complete;
            Emit("begin");
        }
        private void Emit(string phase)
        {
            if (Log.IsEnabled()) Log.Stage(_operation, _stage, phase, _watch.ElapsedMilliseconds,
                Environment.CurrentManagedThreadId, Thread.CurrentThread.GetApartmentState().ToString());
        }
        public void Dispose() { Emit("end"); _complete?.Invoke(); }
    }
}
#endif

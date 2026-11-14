using System.Collections.Concurrent;
using System.Diagnostics;
using System.IO;
using System.Runtime.ExceptionServices;
using System.Text.Json;

internal static partial class Program
{
    // Opt-in first-chance diagnostics in the isolated regression host, never in the shipped app.
    private sealed class StartupExceptionTrace : IDisposable
    {
        private readonly ConcurrentDictionary<string, (string Type, string Message, string Stack)> _samples = new();
        private readonly ConcurrentDictionary<string, int> _counts = new();
        private readonly StringWriter _animation = new();
        private readonly TextWriterTraceListener _animationListener;
        private readonly SourceLevels _oldAnimationLevel;
        internal StartupExceptionTrace()
        {
            System.Diagnostics.PresentationTraceSources.Refresh();
            _animationListener = new TextWriterTraceListener(_animation);
            _oldAnimationLevel = System.Diagnostics.PresentationTraceSources.AnimationSource.Switch.Level;
            System.Diagnostics.PresentationTraceSources.AnimationSource.Switch.Level = SourceLevels.Warning;
            System.Diagnostics.PresentationTraceSources.AnimationSource.Listeners.Add(_animationListener);
            AppDomain.CurrentDomain.FirstChanceException += Capture;
        }
        private void Capture(object? sender, FirstChanceExceptionEventArgs args)
        {
            if (args.Exception is not (OperationCanceledException or InvalidOperationException or System.Reflection.TargetInvocationException
                or System.Runtime.InteropServices.COMException { HResult: unchecked((int)0x80040206) })) return;
            string type = args.Exception.GetType().FullName!;
            _counts.AddOrUpdate(type, 1, (_, count) => count + 1);
            string stack = args.Exception.StackTrace ?? "";
            string key = type + stack;
            if (_samples.Count < 80 && !_samples.ContainsKey(key))
                _samples.TryAdd(key, (type, args.Exception.Message, new StackTrace(1, true).ToString()));
        }
        public void Dispose()
        {
            AppDomain.CurrentDomain.FirstChanceException -= Capture;
            _animationListener.Flush();
            System.Diagnostics.PresentationTraceSources.AnimationSource.Listeners.Remove(_animationListener);
            System.Diagnostics.PresentationTraceSources.AnimationSource.Switch.Level = _oldAnimationLevel;
            _animationListener.Dispose();
            Directory.CreateDirectory("logs");
            string path = Path.GetFullPath("logs/startup-exceptions-" + DateTime.Now.ToString("yyyyMMdd-HHmmss-fff") + ".json");
            File.WriteAllText(path, JsonSerializer.Serialize(new { counts = _counts, animationWarnings = _animation.ToString(), samples = _samples.Values.Select(s => new { s.Type, s.Message, s.Stack }) }, new JsonSerializerOptions { WriteIndented = true }));
            Console.WriteLine("First-chance trace: " + path + " " + JsonSerializer.Serialize(_counts));
        }
    }
}

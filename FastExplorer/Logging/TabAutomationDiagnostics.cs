#if DEBUG
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Runtime.ExceptionServices;
using System.Windows;
using System.Windows.Automation;
using FastExplorer.ViewModels.Pages;
using Microsoft.Extensions.Logging;

namespace FastExplorer.Logging;

// Opt-in diagnostics only: preserve the original exception and UIA behavior.
internal static class TabAutomationDiagnostics
{
    private static readonly object Gate = new();
    private static readonly Queue<string> Recent = new();
    private static RollingFileLoggerProvider? _provider;
    private static ILogger? _logger;
    private static int _exceptions;
    [ThreadStatic] private static bool _recording;

    internal static void Start(string? logDirectory = null)
    {
        if (_provider != null || (!Debugger.IsAttached && Environment.GetEnvironmentVariable("FASTEXPLORER_TRACE_UI_AUTOMATION") != "1")) return;
        _provider = new RollingFileLoggerProvider(new RollingFileLoggerOptions
        {
            LogDirectoryPath = logDirectory ?? Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "FastExplorer", "logs"),
            FilePrefix = "FastExplorer-UIAutomation", MinimumLevel = LogLevel.Error
        });
        _logger = _provider.CreateLogger("FastExplorer.TabAutomation.FirstChance");
        AppDomain.CurrentDomain.FirstChanceException += Capture;
        // Keep listening through dispatcher shutdown, after Application.Exit.
        AppDomain.CurrentDomain.ProcessExit += (_, _) => Stop();
    }

    internal static void Stop()
    {
        AppDomain.CurrentDomain.FirstChanceException -= Capture;
        _provider?.Dispose();
    }

    internal static void Record(string stage, ExplorerPageViewModel vm)
    {
        if (_provider == null) return;
        string Tabs(IEnumerable<Models.ExplorerTab> tabs) => string.Join(";", tabs.Select(t => $"{t.Id}:{t.Title}:group={t.GroupId}:locked={t.IsLocked}"));
        string state = $"{DateTimeOffset.Now:O} {stage} active={vm.ActivePane} selected={vm.SelectedTab?.Id}/{vm.SelectedLeftPaneTab?.Id}/{vm.SelectedRightPaneTab?.Id}\n" +
            $"single=[{Tabs(vm.Tabs)}]\nleft=[{Tabs(vm.LeftPaneTabs)}]\nright=[{Tabs(vm.RightPaneTabs)}]";
        lock (Gate)
        {
            Recent.Enqueue(state);
            while (Recent.Count > 12) Recent.Dequeue();
        }
    }

    private static void Capture(object? sender, FirstChanceExceptionEventArgs args)
    {
        if (_recording) return;
        var error = args.Exception;
        if (error is not (ElementNotAvailableException or Win32Exception) &&
            !(error is InvalidOperationException && error.StackTrace?.Contains("MS.Internal.Automation", StringComparison.Ordinal) == true)) return;
        _recording = true;
        try
        {
            int number = Interlocked.Increment(ref _exceptions);
            if (number > 256) return;
            string recent;
            lock (Gate) recent = string.Join("\n", Recent);
            var dispatcher = Application.Current?.Dispatcher;
            _logger!.LogError(error,
                "FIRST-CHANCE #{Number}; pid={Pid}; thread={Thread}; dispatcherShutdown={Started}/{Finished}. This notification does not imply an unhandled exception.\n{Recent}\nThrow-time stack:\n{Stack}",
                number, Environment.ProcessId, Environment.CurrentManagedThreadId,
                dispatcher?.HasShutdownStarted, dispatcher?.HasShutdownFinished, recent, new StackTrace(1, true).ToString());
        }
        finally { _recording = false; }
    }
}
#endif

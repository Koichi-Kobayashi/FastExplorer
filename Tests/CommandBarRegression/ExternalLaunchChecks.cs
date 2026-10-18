using System.Diagnostics;
using System.Reflection;
using System.Windows;
using System.Windows.Threading;
using FastExplorer.Services;

internal static partial class Program
{
    private static void CheckExternalLaunchResponsiveness()
    {
        int ui = Environment.CurrentManagedThreadId;
        foreach (var command in new[] { "cmd", "powershell", "terminal", "code", "explorer" })
        {
            var service = new CommandBarService(new FileSystemService((_, _) => { }));
            bool inputReplied = false;
            int launchThread = ui, completionThread = 0, launches = 0;
            ProcessStartInfo? launched = null;
            ApartmentState apartment = ApartmentState.Unknown;
            typeof(CommandBarService).GetProperty("ProcessLauncherOverride", BindingFlags.Instance | BindingFlags.NonPublic)!
                .SetValue(service, (Action<ProcessStartInfo>)(info =>
                {
                    launches++;
                    launched = info;
                    launchThread = Environment.CurrentManagedThreadId;
                    apartment = Thread.CurrentThread.GetApartmentState();
                    using var input = new ManualResetEventSlim();
                    var operation = Application.Current.Dispatcher.InvokeAsync(() => input.Set(), DispatcherPriority.Input);
                    inputReplied = input.Wait(TimeSpan.FromSeconds(2));
                    if (!inputReplied) operation.Abort();
                }));
            service.CommandExecuted += (_, _) => completionThread = Environment.CurrentManagedThreadId;
            var context = service.ParseInput(command, 0, root, false);
            var task = service.ExecuteCommandAsync(context);
            context.CurrentPath = "shell:NetworkPlacesFolder";
            context.Arguments.Add("changed-after-launch");
            var timer = Stopwatch.StartNew();
            while (!task.IsCompleted && timer.Elapsed < TimeSpan.FromSeconds(10))
            {
                var frame = new DispatcherFrame();
                Application.Current.Dispatcher.BeginInvoke(DispatcherPriority.Background, new Action(() => frame.Continue = false));
                Dispatcher.PushFrame(frame);
                Thread.Sleep(1);
            }
            Assert(task.IsCompleted && task.GetAwaiter().GetResult().Success, command + ": launch failed.");
            Assert(launchThread != ui && inputReplied, command + ": slow process launch blocked UI input.");
            Assert(apartment == ApartmentState.STA, command + ": Shell execution must retain STA compatibility.");
            Assert(launches == 1 && launched!.UseShellExecute == (command != "cmd"), command + ": process launch mode changed.");
            Assert(completionThread == ui, command + ": completion must return to the UI thread.");
            if (command is "cmd" or "powershell")
                Assert(launched!.WorkingDirectory == root, command + ": working directory changed.");
            if (command == "terminal")
                Assert(launched!.ArgumentList.SequenceEqual(new[] { "-d", root }), "Terminal directory must remain one argument.");
            if (command is "code" or "explorer")
                Assert(launched!.ArgumentList.SequenceEqual(new[] { root }), command + ": target path changed.");

            typeof(CommandBarService).GetProperty("ProcessLauncherOverride", BindingFlags.Instance | BindingFlags.NonPublic)!
                .SetValue(service, (Action<ProcessStartInfo>)(_ => throw new System.IO.IOException("launch failed")));
            completionThread = 0;
            var failed = service.ExecuteCommandAsync(service.ParseInput(command, 0, root, false));
            Wait(() => failed.IsCompleted);
            Assert(!failed.GetAwaiter().GetResult().Success && completionThread == ui,
                command + ": startup errors must report failure on the UI thread.");
        }
        CheckTerminalLauncher();
    }

    private static void CheckTerminalLauncher()
    {
        var open = typeof(CommandBarService).Assembly.GetType("FastExplorer.Services.TerminalLauncher")!
            .GetMethod("OpenAsync", BindingFlags.Static | BindingFlags.NonPublic)!;
        Task<bool> Launch(string path, Func<string, bool> exists, Func<string?> resolve, Action<ProcessStartInfo> start)
            => (Task<bool>)open.Invoke(null, [path, exists, resolve, start])!;
        int ui = Environment.CurrentManagedThreadId;
        int stages = 0;
        bool responsive = true;
        void Delay()
        {
            stages++;
            using var gate = new ManualResetEventSlim();
            var input = Application.Current.Dispatcher.InvokeAsync(() => gate.Set(), DispatcherPriority.Input);
            bool replied = gate.Wait(TimeSpan.FromSeconds(2));
            responsive &= replied && Environment.CurrentManagedThreadId != ui && Thread.CurrentThread.GetApartmentState() == ApartmentState.STA;
            if (!replied) input.Abort();
        }
        foreach (bool powerShell in new[] { true, false })
        {
            ProcessStartInfo? launched = null;
            string path = @"\\offline-server\share\日本語 フォルダー";
            var task = Launch(path, requested => { Delay(); return requested == path; },
                () => { Delay(); return powerShell ? "test-pwsh.exe" : null; },
                info => { Delay(); launched = info; });
            Wait(() => task.IsCompleted);
            Assert(task.GetAwaiter().GetResult() && responsive, "Terminal validation, PATH lookup and process launch must all release UI input.");
            Assert(powerShell ? launched!.WorkingDirectory == path && launched.UseShellExecute
                : !launched!.UseShellExecute && launched.Environment.Values.Contains(path),
                "PowerShell retains its working directory; cmd receives the literal UNC path for pushd.");
            Assert(powerShell ? launched.FileName == "test-pwsh.exe" && launched.Arguments.Length == 0
                : launched.FileName == (Environment.GetEnvironmentVariable("COMSPEC") ?? "cmd.exe") && launched.Arguments.Contains("pushd"),
                "PowerShell preference and UNC-capable cmd fallback must be retained.");
        }
        Assert(stages == 6, "Both terminal launch routes must exercise all three blocking stages.");
        var missing = Launch("missing", _ => false, () => throw new Exception("must not resolve"), _ => throw new Exception("must not launch"));
        Wait(() => missing.IsCompleted);
        Assert(!missing.GetAwaiter().GetResult(), "Unavailable folders must not launch a process.");
        var failure = Launch(root, _ => true, () => "test.exe", _ => throw new System.IO.IOException("launch failed"));
        Wait(() => failure.IsCompleted);
        Assert(failure.IsFaulted && failure.Exception!.GetBaseException().Message == "launch failed", "Launch failure must reach the caller's existing error UI.");
    }
}

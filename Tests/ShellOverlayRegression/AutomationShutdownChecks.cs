using System.Reflection;
using System.Windows.Automation.Peers;
using System.Windows.Controls;
using System.Windows.Threading;

internal static class AutomationShutdownChecks
{
    // A controlled UIA bridge request against a stopped dispatcher. This identifies
    // WPF's message/throw site, not the identity of the user's external UIA client.
    internal static void Run(Action<bool, string> check)
    {
        var ready = new TaskCompletionSource<(AutomationPeer Peer, Dispatcher Dispatcher, int Thread)>();
        var thread = new Thread(() =>
        {
            try
            {
                ready.SetResult((new ButtonAutomationPeer(new Button()), Dispatcher.CurrentDispatcher, Environment.CurrentManagedThreadId));
                Dispatcher.Run();
            }
            catch (Exception error) { ready.TrySetException(error); }
        }) { IsBackground = true, Name = "shutdown UIA regression dispatcher" };
        thread.SetApartmentState(ApartmentState.STA); thread.Start();
        var target = ready.Task.WaitAsync(TimeSpan.FromSeconds(5)).GetAwaiter().GetResult();
        var invoke = typeof(AutomationPeer).Assembly.GetType("MS.Internal.Automation.ElementUtil")!
            .GetMethod("Invoke", BindingFlags.Static | BindingFlags.NonPublic)!;
        var callback = new DispatcherOperationCallback(_ => "accessible");
        try
        {
            check((string)invoke.Invoke(null, [target.Peer, callback, null])! == "accessible", "a live UIA dispatcher must accept the bridge request");
            target.Dispatcher.BeginInvokeShutdown(DispatcherPriority.Send);
            check(thread.Join(5000) && target.Dispatcher.HasShutdownStarted && target.Dispatcher.HasShutdownFinished,
                "the UI dispatcher must finish before issuing stale client queries");
            int rejected = 0;
            for (int i = 0; i < 5; i++)
            {
                try { invoke.Invoke(null, [target.Peer, callback, null]); }
                catch (TargetInvocationException error) when (error.InnerException is InvalidOperationException invalid &&
                    invalid.StackTrace?.Contains("MS.Internal.Automation.ElementUtil.Invoke", StringComparison.Ordinal) == true)
                {
                    rejected++;
                    if (i == 0) Console.WriteLine($"UIA SHUTDOWN callerThread={Environment.CurrentManagedThreadId}; uiThread={target.Thread}; " +
                        $"started={target.Dispatcher.HasShutdownStarted}; finished={target.Dispatcher.HasShutdownFinished}\n{invalid}");
                }
            }
            check(rejected == 5, "WPF must reject each post-shutdown client request with its own shutdown exception");
        }
        finally
        {
            if (!target.Dispatcher.HasShutdownStarted) target.Dispatcher.BeginInvokeShutdown(DispatcherPriority.Send);
            thread.Join(5000);
        }
    }
}

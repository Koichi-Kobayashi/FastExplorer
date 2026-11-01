using System.Windows;
using System.Windows.Automation.Peers;
using System.Windows.Automation.Provider;
using System.Windows.Controls;
using System.Windows.Interop;
using System.Runtime.InteropServices;
using FastExplorer.Helpers;

internal static class Program
{
    [DllImport("user32.dll")]
    private static extern bool IsWindowEnabled(IntPtr window);

    [STAThread]
    private static int Main()
    {
        var app = new Application { ShutdownMode = ShutdownMode.OnExplicitShutdown };
        var owner = new Window { Title = "Update test owner", Width = 320, Height = 180 };
        var disabled = new Window { IsEnabled = false, Width = 200, Height = 100 };
        owner.Show();
        disabled.Show();
        try
        {
            foreach (var mode in new[] { "success", "failure", "cancel", "close", "timeout" })
            {
                var dialog = new StoreUpdateProgressDialog(owner, "Update test", "Cancel");
                var task = dialog.RunAsync(async (report, cancellation) =>
                {
                    report("Downloading…");
                    dialog.ReportProgress(.5);
                    await Task.Delay(20, cancellation);
                    Assert(dialog.IsVisible && dialog.IsEnabled, "Update dialog must remain usable.");
                    Assert(owner.IsEnabled, "Owner WPF buttons must remain enabled to avoid TitleBarButton automation crashes.");
                    Assert(!IsWindowEnabled(new WindowInteropHelper(owner).Handle), "Native modality must block file commands.");
                    Assert(!disabled.IsEnabled, "Existing disabled state must be preserved.");
                    if (mode == "failure") throw new InvalidOperationException("Simulated Store failure");
                    if (mode == "timeout") await new TaskCompletionSource().Task.WaitAsync(TimeSpan.FromMilliseconds(20), cancellation);
                    if (mode == "close") dialog.Close();
                    if (mode == "cancel")
                    {
                        var panel = (StackPanel)dialog.Content;
                        var button = (Button)panel.Children.OfType<Border>().Single().Child;
                        var peer = new ButtonAutomationPeer(button);
                        ((IInvokeProvider)peer.GetPattern(PatternInterface.Invoke)).Invoke();
                    }
                    if (mode is "cancel" or "close") await Task.Delay(Timeout.InfiniteTimeSpan, cancellation);
                    return 42;
                });
                try
                {
                    Assert(task.GetAwaiter().GetResult() == 42 && mode == "success", "Unexpected update completion.");
                }
                catch (OperationCanceledException) when (mode is "cancel" or "close") { }
                catch (InvalidOperationException ex) when (mode == "failure" && ex.Message == "Simulated Store failure") { }
                catch (TimeoutException) when (mode == "timeout") { }
                Assert(!dialog.IsVisible, "Progress window must close on every completion path.");
                Assert(owner.IsEnabled && IsWindowEnabled(new WindowInteropHelper(owner).Handle), "Owner must accept input after update ends.");
                Assert(!disabled.IsEnabled, "Previously disabled window must stay disabled.");
                Console.WriteLine("PASS: update " + mode + ", native modality, title-bar enabled state and restoration.");
            }
            return 0;
        }
        finally { disabled.Close(); owner.Close(); app.Shutdown(); }
    }

    private static void Assert(bool condition, string message)
    {
        if (!condition) throw new Exception(message);
    }
}

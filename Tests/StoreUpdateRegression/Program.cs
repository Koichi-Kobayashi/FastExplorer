using System.Windows;
using System.Windows.Automation.Peers;
using System.Windows.Automation.Provider;
using System.Windows.Controls;
using System.Windows.Interop;
using System.Windows.Media;
using System.Runtime.InteropServices;
using FastExplorer.Helpers;
using Wpf.Ui.Markup;
using TitleBar = Wpf.Ui.Controls.TitleBar;

internal static class Program
{
    [DllImport("user32.dll")]
    private static extern bool IsWindowEnabled(IntPtr window);

    [STAThread]
    private static int Main()
    {
        var app = new Application { ShutdownMode = ShutdownMode.OnExplicitShutdown };
        app.Resources.MergedDictionaries.Add(new ThemesDictionary());
        app.Resources.MergedDictionaries.Add(new ControlsDictionary());
        app.Resources.MergedDictionaries.Add(new ResourceDictionary { Source = new Uri("Resources/DialogStyles.xaml", UriKind.Relative) });
        app.Resources["FileDetailsBackgroundBrush"] = Brushes.LightCyan;
        app.Resources["TabAndNavigationBackgroundBrush"] = Brushes.LightBlue;
        app.Resources["FileDetailsHeaderBackgroundBrush"] = Brushes.AliceBlue;
        var owner = new Window { Style = null, Title = "Update test owner", Width = 320, Height = 180 };
        var disabled = new Window { Style = null, IsEnabled = false, Width = 200, Height = 100 };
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
                    var layout = (DockPanel)dialog.Content;
                    Assert(ReferenceEquals(layout.Background, app.Resources["FileDetailsBackgroundBrush"]),
                        "The visible progress dialog body must use the settings content background.");
                    var titleBar = (TitleBar)layout.Children[0];
                    var footer = ((StackPanel)layout.Children[1]).Children.OfType<Border>().Single();
                    Assert(dialog.ExtendsContentIntoTitleBar && ReferenceEquals(titleBar.Background, app.Resources["TabAndNavigationBackgroundBrush"]),
                        "Progress caption must use the settings title bar color.");
                    Assert(ReferenceEquals(footer.Background, app.Resources["FileDetailsHeaderBackgroundBrush"]),
                        "Progress footer must use the shared footer color.");
                    if (mode == "success")
                    {
                        app.Resources["FileDetailsBackgroundBrush"] = Brushes.MidnightBlue;
                        Assert(ReferenceEquals(layout.Background, Brushes.MidnightBlue), "Progress dialog body must follow live color changes.");
                        app.Resources["TabAndNavigationBackgroundBrush"] = Brushes.SteelBlue;
                        Assert(ReferenceEquals(titleBar.Background, Brushes.SteelBlue), "Progress caption must follow live color changes.");
                        app.Resources["FileDetailsHeaderBackgroundBrush"] = Brushes.SlateBlue;
                        Assert(ReferenceEquals(footer.Background, Brushes.SlateBlue), "Progress footer must follow live color changes.");
                    }
                    if (mode == "failure") throw new InvalidOperationException("Simulated Store failure");
                    if (mode == "timeout") await new TaskCompletionSource().Task.WaitAsync(TimeSpan.FromMilliseconds(20), cancellation);
                    if (mode == "close")
                        titleBar.TemplateButtonCommand.Execute(Wpf.Ui.Controls.TitleBarButtonType.Close);
                    if (mode == "cancel")
                    {
                        var button = (Button)footer.Child;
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
